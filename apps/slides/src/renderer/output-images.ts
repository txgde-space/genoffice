import type { RenderSlide } from '@genoffice/pptx-render'
import { createImageLoader } from './image-loader'
import { collectSlideImageUrls } from './slide-image-urls'

/** Print, export, copy and Zoom tiles may cover pages never visited in the
 * editor. Complete a private snapshot without pinning them in the UI cache. */
export async function imagesForOutput(
  slides: RenderSlide[],
  have: Map<string, HTMLImageElement>,
  signal?: AbortSignal,
): Promise<Map<string, HTMLImageElement>> {
  const missing = [...collectSlideImageUrls(slides)].filter((url) => !have.has(url))
  if (!missing.length || signal?.aborted) return have
  const images = new Map(have)
  const loader = createImageLoader((entries) => {
    for (const [url, image] of entries) images.set(url, image)
  })
  try {
    loader.load(missing)
    const deadline = performance.now() + 30000
    while (loader.pending() && !signal?.aborted) {
      if (performance.now() >= deadline) throw new Error('Timed out loading slide images')
      await new Promise((resolve) => setTimeout(resolve, 20))
    }
    return images
  } finally {
    loader.dispose()
  }
}
