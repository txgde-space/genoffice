/** Render rows for the page list: one page per row in single mode; pairs
    1+2, 3+4, … in two-page mode (mainstream default — WPS/Acrobat/Word pair
    from the first page; a separate-cover option can layer on later) */
export function spreadRows(visList: number[], spread: 1 | 2): number[][] {
  if (spread === 1) return visList.map((i) => [i])
  const out: number[][] = []
  for (let i = 0; i < visList.length; i += 2) out.push(visList.slice(i, i + 2))
  return out
}

/** Visible position → row index */
export function rowOfVisIdx(visIdx: number, spread: 1 | 2): number {
  return spread === 1 ? visIdx : Math.floor(visIdx / 2)
}

/** Arrow/thumbnail page stepping moves one whole row (a pair in two-page mode —
    stepping a single page inside a pair would not scroll and reads as a dead key).
    `page` is the 1-based visible page number; returns the row-first page to land on. */
export function stepPage(visList: number[], spread: 1 | 2, page: number, dir: 1 | -1): number {
  const rows = spreadRows(visList, spread)
  if (rows.length === 0) return page
  const cur = rowOfVisIdx(page - 1, spread)
  const target = Math.min(Math.max(0, cur + dir), rows.length - 1)
  return visList.indexOf(rows[target]![0]!) + 1
}

/** A row begins after the leading gap. Keep the same accumulation order as
 * scroll-to-page, including fractional sizes at non-integral zoom. */
export function buildRowTops(heights: readonly number[], scale: number, gap: number): number[] {
  let y = gap
  return heights.map((height) => {
    const top = y
    y += height * scale + gap
    return top
  })
}

/** A point in the inter-page gap still belongs to the preceding row. */
export function pageAtOffset(tops: readonly number[], y: number, spread: 1 | 2): number | null {
  if (!tops.length) return null
  let lo = 0
  let hi = tops.length
  while (lo + 1 < hi) {
    const mid = (lo + hi) >>> 1
    if (tops[mid]! <= y) lo = mid
    else hi = mid
  }
  return lo * spread + 1
}
