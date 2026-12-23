import { afterEach, describe, expect, it, vi } from 'vitest'
import type { RenderSlide } from '@genoffice/pptx-render'
import { imagesForOutput } from '../src/renderer/output-images'
import { nearbySlides } from '../src/renderer/slide-image-urls'

const slides = Array.from({ length: 100 }, (_, i) => ({
  nodes: [{ type: 'picture', dataUrl: 'asset-' + i }],
})) as unknown as RenderSlide[]

afterEach(() => {
  vi.unstubAllGlobals()
  vi.useRealTimers()
})

describe('image demand', () => {
  it('prioritizes the slide, neighbors and only the requested thumbnails', () => {
    expect(nearbySlides(slides, 50, new Set([49, 9, 50, 101]))).toEqual([
      slides[50],
      slides[51],
      slides[49],
      slides[9],
    ])
    expect(nearbySlides(slides, 0)).toEqual(slides.slice(0, 2))
  })
  it('waits for unseen pages without publishing them into the editing cache', async () => {
    vi.useFakeTimers()
    const requested: string[] = []
    vi.stubGlobal(
      'Image',
      class {
        onload?: () => void
        set src(url: string) {
          requested.push(url)
          setTimeout(() => this.onload?.(), 35)
        }
      },
    )
    const have = new Map([['asset-0', {} as HTMLImageElement]])
    const result = imagesForOutput([slides[0]!, slides[99]!, slides[99]!], have)
    await vi.advanceTimersByTimeAsync(65)
    expect(requested).toEqual(['asset-99'])
    expect((await result).has('asset-99')).toBe(true)
    expect(have.size).toBe(1)
  })
})
