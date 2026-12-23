/**
 * Incremental image loading: each decoded image is surfaced in small batches
 * instead of waiting for the whole deck (385 pictures used to render nothing
 * until the last one settled). Loaded/in-flight urls are tracked across calls
 * so re-collecting urls after an edit never reloads or discards progress.
 */
import { metafileToDataUrl } from '@genoffice/docx-engine/metafile'

/** Slide media is cross-origin: without CORS a canvas that draws it is tainted (cutout, export). */
export function setImageSource(img: HTMLImageElement, url: string): void {
  if (url.startsWith('genoffice-slide-media:')) img.crossOrigin = 'anonymous'
  img.src = url
}

export type ApplyImages = (entries: ReadonlyArray<readonly [string, HTMLImageElement]>) => void

/** EMF/WMF data URLs: browsers cannot decode metafiles — rasterize to PNG first (keyed by the original url). */
const METAFILE_RE = /^data:(image\/x-(?:emf|wmf)|image\/(?:emf|wmf));base64,/
const LAZY_METAFILE_RE = /^genoffice-slide-media:.*[?&]mime=image%2F(?:x-)?(emf|wmf)(?:&|$)/i

/**
 * EMF headers size the raster from their device bounds, up to the converter's 8192px cap:
 * a 409-slide deck with 67 metafiles held 2.7 GB of 268 MB canvases. A slide picture never
 * shows above ~2x slide width, so cap the longest side.
 */
export const MAX_METAFILE_RASTER_PX = 2048
/** Base64 budget for metafile raster input (~40MB of bytes). */
export const MAX_METAFILE_BASE64_CHARS = 56 * 1024 * 1024

/**
 * Metafile text draws through canvas fonts, so the Office-private FontFaces (DFonts/cloud/
 * embedded, registered by doc-fonts.ts after the deck settles) must be in place first — an
 * EMF rasterized before that keeps its fallback face forever (Excel OLE previews in
 * Meiryo UI came out in the browser's default sans). `false` = a sync is in flight.
 */
function waitForDocFonts(timeoutMs = 4000): Promise<void> {
  if (typeof window === 'undefined' || window.__genofficeDocFontsSynced !== false)
    return Promise.resolve()
  return new Promise((resolve) => {
    const started = Date.now()
    const tick = () => {
      if (window.__genofficeDocFontsSynced !== false || Date.now() - started >= timeoutMs) resolve()
      else setTimeout(tick, 50)
    }
    setTimeout(tick, 50)
  })
}

async function rasterizeMetafile(url: string): Promise<string | null> {
  const m = METAFILE_RE.exec(url)
  const lazy = LAZY_METAFILE_RE.exec(url)
  if (!m && !lazy) return null
  await waitForDocFonts()
  if (lazy) {
    const response = await fetch(url)
    if (!response.ok) return null
    const maxBytes = Math.floor((MAX_METAFILE_BASE64_CHARS * 3) / 4)
    const size = Number(response.headers.get('Content-Length'))
    if (size > maxBytes) return null
    const bytes = new Uint8Array(await response.arrayBuffer())
    if (bytes.byteLength > maxBytes) return null
    return metafileToDataUrl(bytes, `image/x-${lazy[1]!.toLowerCase()}`, {
      maxSidePx: MAX_METAFILE_RASTER_PX,
    })
  }
  const b64 = url.slice(url.indexOf(',') + 1)
  // atob + Uint8Array double-allocate the payload on the main thread: refuse
  // huge metafiles before decoding (mirrors the 40MB PNG cap in element-clipboard).
  if (b64.length > MAX_METAFILE_BASE64_CHARS) return null
  const bin = atob(b64)
  const bytes = new Uint8Array(bin.length)
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i)
  const mime = m![1]!.includes('emf') ? 'image/x-emf' : 'image/x-wmf'
  return metafileToDataUrl(bytes, mime, { maxSidePx: MAX_METAFILE_RASTER_PX })
}

// Scrolling can change the requested window faster than image decoding.
// Limit editor work in flight, including EMF/WMF fetches and rasterization.
export const EDITOR_IMAGE_CONCURRENCY = 8

export function createImageLoader(apply: ApplyImages, batchSize = 16, delayMs = 100) {
  const loaded = new Map<string, HTMLImageElement>()
  const loading = new Set<string>()
  const failed = new Set<string>()
  const buf = new Map<string, HTMLImageElement>()
  let timer: ReturnType<typeof setTimeout> | null = null
  let disposed = false

  // Only the editor supplies a working set. Keep the current viewport pinned
  // and a bounded, least-recently-used history for reverse scrolling.
  let working: Set<string> | undefined
  let evict: ((urls: string[]) => void) | undefined
  const trim = () => {
    if (!working || !evict) return
    const stale: string[] = []
    let bytes = 0
    let count = 0
    for (const url of [...loaded.keys()].reverse()) {
      if (working.has(url)) continue
      const img = loaded.get(url)!
      bytes += img.naturalWidth * img.naturalHeight * 4
      if (++count <= 64 && bytes <= 64 * 1024 * 1024) continue
      loaded.delete(url)
      buf.delete(url)
      stale.push(url)
    }
    if (stale.length) evict(stale)
  }

  const flush = () => {
    if (timer) {
      clearTimeout(timer)
      timer = null
    }
    if (disposed || buf.size === 0) return
    trim()
    if (!buf.size) return
    const entries = [...buf]
    buf.clear()
    apply(entries)
  }

  const queued = new Set<string>()
  const needed = (url: string) => !loaded.has(url) && !loading.has(url) && !failed.has(url)
  function pump() {
    for (const url of queued) {
      if (loading.size >= EDITOR_IMAGE_CONCURRENCY) break
      queued.delete(url)
      start(url)
    }
  }

  function start(u: string) {
    loading.add(u)
    const img = new Image()
    const done = (ok: boolean) => {
      img.onload = img.onerror = null
      if (disposed) return
      loading.delete(u)
      if (ok) {
        loaded.set(u, img)
        buf.set(u, img)
      } else failed.add(u)
      pump()
      if (buf.size >= batchSize || loading.size === 0) flush()
      else if (!timer && buf.size > 0) timer = setTimeout(flush, delayMs)
    }
    img.onload = () => done(true)
    img.onerror = () => done(false)
    if (METAFILE_RE.test(u) || LAZY_METAFILE_RE.test(u)) {
      void rasterizeMetafile(u)
        .then((png) => {
          if (disposed) return
          if (png) img.src = png
          else done(false)
        })
        .catch(() => done(false))
    } else {
      setImageSource(img, u)
    }
  }

  return {
    /** urls queued or decoding — 0 means every image the deck asked for has settled */
    pending(): number {
      return loading.size + queued.size
    },
    loadWindow(urls: Set<string>, onEvict: (urls: string[]) => void, eager = false) {
      if (disposed) return
      working = urls
      evict = onEvict
      for (const url of urls) {
        const image = loaded.get(url)
        if (image) {
          loaded.delete(url)
          loaded.set(url, image)
        }
      }
      trim()
      // Replace only work that has not started. The new window puts the
      // active slide first, and shared in-flight images finish normally.
      queued.clear()
      if (eager) {
        this.load(urls)
      } else {
        for (const u of urls) if (needed(u)) queued.add(u)
        pump()
      }
    },
    load(urls: Iterable<string>) {
      if (disposed) return
      for (const u of urls) {
        queued.delete(u)
        if (needed(u)) start(u)
      }
    },

    dispose() {
      disposed = true
      evict = undefined
      working = undefined
      loaded.clear()
      loading.clear()
      queued.clear()
      buf.clear()
      if (timer) clearTimeout(timer)
    },
  }
}
