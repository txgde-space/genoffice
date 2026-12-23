/**
 * #4 Thumbnail content rendering — draws a RenderSlide scaled down into a thumbnail (read-only, no interaction).
 * Shares NodeBody/StaticNode static rendering with the main canvas, keeping thumbnails and the full view identical.
 */
import React, { useEffect, useRef } from 'react'
import { Stage, Layer, Rect } from 'react-konva'
import type Konva from 'konva'
import type { RenderSlide } from '@genoffice/pptx-render'
import { fillToKonva } from './konva-adapter'
import { collectSlideImageUrls } from './slide-image-urls'
import { StaticNode } from './NodeBody'

// Fallback width (px): matches the default 150px sidebar minus padding 20 and .thumb border 4;
// the sidebar itself is drag-resizable and always passes an explicit width
const THUMB_W = 126

interface ThumbProps {
  slide: RenderSlide
  images: Map<string, HTMLImageElement>
  /** Render width (px): sidebar thumbnails default to 116; slide sorter/reading view pass larger sizes */
  width?: number
  /** Get the underlying Konva Stage (for offscreen toDataURL when exporting PNG/PDF) */
  stageRef?: (stage: Konva.Stage | null) => void
}

// Only retain the images drawn by this thumbnail. Otherwise a memoized Stage
// can keep an entire older editor cache alive while the user scrolls.
export const SlideThumb = React.memo(function SlideThumb(props: ThumbProps) {
  const urls = React.useMemo(() => collectSlideImageUrls([props.slide]), [props.slide])
  const images = new Map<string, HTMLImageElement>()
  for (const url of urls) {
    const image = props.images.get(url)
    if (image) images.set(url, image)
  }
  return <ThumbnailStage {...props} images={images} />
})

function sameThumbnail(a: ThumbProps, b: ThumbProps): boolean {
  if (
    a.slide !== b.slide ||
    a.width !== b.width ||
    a.stageRef !== b.stageRef ||
    a.images.size !== b.images.size
  )
    return false
  for (const [url, image] of a.images) if (b.images.get(url) !== image) return false
  return true
}

const ThumbnailStage = React.memo(function ThumbnailStage({
  slide,
  images,
  width = THUMB_W,
  stageRef,
}: ThumbProps) {
  const scale = width / slide.widthPx
  const h = slide.heightPx * scale
  const innerRef = useRef<Konva.Stage | null>(null)
  // Late-loading fonts (bundled @font-face, Office-private FontFaces): thumbnails are memoized,
  // so redraw the layer when a font finishes loading or the first paint uses a fallback face.
  useEffect(() => {
    const redraw = () => {
      for (const l of innerRef.current?.getLayers() ?? []) l.batchDraw()
    }
    document.fonts?.addEventListener?.('loadingdone', redraw)
    return () => document.fonts?.removeEventListener?.('loadingdone', redraw)
  }, [])
  return (
    <Stage
      ref={(s) => {
        innerRef.current = s
        stageRef?.(s)
      }}
      width={width}
      height={h}
      listening={false}
      style={{ pointerEvents: 'none' }}
    >
      <Layer scaleX={scale} scaleY={scale} listening={false}>
        <Rect
          x={0}
          y={0}
          width={slide.widthPx}
          height={slide.heightPx}
          {...bgFill(slide, images)}
        />
        {slide.nodes.map((n) => (
          <StaticNode key={n.id} node={n} images={images} />
        ))}
      </Layer>
    </Stage>
  )
}, sameThumbnail)

function bgFill(slide: RenderSlide, images: Map<string, HTMLImageElement>) {
  const f = fillToKonva(slide.background, slide.widthPx, slide.heightPx, images)
  return Object.keys(f).length ? f : { fill: '#ffffff' }
}
