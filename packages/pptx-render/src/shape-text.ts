import type { TextElement } from '@genoffice/pptx-engine'
import { arrowHeadLength } from './preset-geometry'
import { layoutText, type TextLayoutInput } from './text-layout'

type Geometry = Pick<TextElement, 'presetGeometry' | 'adjust' | 'customGeometry'>
type Rect = { l: number; t: number; r: number; b: number }
const symmetric = (x: number, y: number): Rect => ({ l: x, t: y, r: 1 - x, b: 1 - y })

/** DrawingML presetShapeDefinitions a:rect, expressed as fractions of the local frame.
 * The text area is independent of the stroke and comes before bodyPr margins. */
function textRect(shape: Geometry, w: number, h: number): Rect | undefined {
  if (shape.customGeometry) return shape.customGeometry.textRect
  const { presetGeometry: preset, adjust } = shape
  const ss = Math.min(w, h)
  const adj = (key: string, fallback: number, max = 1) =>
    Math.min(max, Math.max(0, (adjust?.[key] ?? fallback) / 100000))
  const inset = (d: number) => symmetric(d / w, d / h)
  const arc = (1 - Math.SQRT1_2) / 2
  switch (preset) {
    case 'ellipse':
    case 'wedgeEllipseCallout':
    case 'flowChartConnector':
    case 'flowChartMagneticTape':
    case 'flowChartOr':
    case 'flowChartSummingJunction':
      return symmetric(arc, arc)
    case 'diamond':
    case 'flowChartCollate':
    case 'flowChartDecision':
    case 'flowChartSort':
      return symmetric(0.25, 0.25)
    case 'triangle':
    case 'flowChartExtract': {
      const l = preset === 'triangle' ? adj('adj', 50000) / 2 : 0.25
      return { l, t: 0.5, r: l + 0.5, b: 1 }
    }
    case 'rtTriangle':
      return { l: 1 / 12, t: 7 / 12, r: 7 / 12, b: 11 / 12 }
    case 'roundRect':
      return inset(ss * adj('adj', 16667, 0.5) * 0.29289)
    case 'flowChartAlternateProcess':
      return inset((ss * 0.29289) / 6)
    case 'octagon':
      return inset((ss * adj('adj', 29289, 0.5)) / 2)
    case 'plus': {
      const d = ss * adj('adj', 25000, 0.5)
      return w > h ? symmetric(0, d / h) : symmetric(d / w, 0)
    }
    case 'heart':
      return { l: 1 / 6, t: 0.25, r: 5 / 6, b: 2 / 3 }
    case 'can': {
      const d = (ss * adj('adj', 25000, h / (2 * ss))) / h
      return { l: 0, t: d, r: 1, b: 1 - d / 2 }
    }
    case 'cube': {
      const d = ss * adj('adj', 25000)
      return { l: 0, t: d / h, r: 1 - d / w, b: 1 }
    }
    case 'parallelogram': {
      const ratio = (1 + (5 * adj('adj', 25000, w / ss) * ss) / w) / 12
      return symmetric(ratio, ratio)
    }
    case 'trapezoid': {
      const d = (adj('adj', 25000, w / (2 * ss)) * 2 * ss) / (3 * w)
      return { l: d, t: d, r: 1 - d, b: 1 }
    }
    case 'chevron': {
      const d = (adj('adj', 50000, w / ss) * ss) / w
      return d < 0.5 ? symmetric(d, 0) : undefined
    }
    case 'homePlate':
      return { l: 0, t: 0, r: 1 - (adj('adj', 50000, w / ss) * ss) / (2 * w), b: 1 }
    case 'leftArrow':
    case 'rightArrow':
    case 'leftRightArrow':
    case 'notchedRightArrow':
    case 'upArrow':
    case 'downArrow':
    case 'upDownArrow': {
      const vertical = preset === 'upArrow' || preset === 'downArrow' || preset === 'upDownArrow'
      const both = preset === 'leftRightArrow' || preset === 'upDownArrow'
      const length = vertical ? h : w
      const shaft = adj('adj1', 50000)
      const head = arrowHeadLength(length, ss, adjust?.adj2, both)
      // The shaft edges continue into the head up to their intersections with its diagonals.
      const tip = (head * shaft) / length
      const side = (1 - shaft) / 2
      const start =
        both || preset === 'upArrow' || preset === 'leftArrow' || preset === 'notchedRightArrow'
          ? tip
          : 0
      const end = preset === 'upArrow' || preset === 'leftArrow' ? 1 : 1 - tip
      return vertical
        ? { l: side, t: start, r: 1 - side, b: end }
        : { l: start, t: side, r: end, b: 1 - side }
    }
    case 'flowChartTerminator':
      return symmetric(1018 / 21600, 3163 / 21600)
    case 'flowChartDisplay':
    case 'flowChartOnlineStorage':
      return symmetric(1 / 6, 0)
    case 'flowChartPredefinedProcess':
      return symmetric(1 / 8, 0)
    case 'flowChartManualOperation':
    case 'flowChartInputOutput':
    case 'flowChartPreparation':
      return symmetric(0.2, 0)
    case 'flowChartManualInput':
    case 'flowChartPunchedCard':
      return { l: 0, t: 0.2, r: 1, b: 1 }
    case 'flowChartPunchedTape':
      return symmetric(0, 0.2)
    case 'flowChartMerge':
    case 'flowChartOfflineStorage':
      return { l: 0.25, t: 0, r: 0.75, b: 0.5 }
    case 'flowChartDocument':
      return { l: 0, t: 0, r: 1, b: 17322 / 21600 }
    case 'flowChartMultidocument':
      return { l: 0, t: 3675 / 21600, r: 18595 / 21600, b: 20782 / 21600 }
    case 'flowChartOffpageConnector':
      return { l: 0, t: 0, r: 1, b: 0.8 }
    case 'flowChartInternalStorage':
      return { l: 0.125, t: 0.125, r: 1, b: 1 }
    case 'flowChartMagneticDisk':
      return { l: 0, t: 1 / 3, r: 1, b: 5 / 6 }
    case 'flowChartMagneticDrum':
      return { l: 1 / 6, t: 0, r: 2 / 3, b: 1 }
    default:
      return undefined
  }
}

/** Keep glyphs relative to the content origin. All painters, hit tests and the editor
 * consume the resulting shape-relative insets. Never write them to the file. */
export function layoutShapeText(shape: Geometry, input: TextLayoutInput, mirrorText = false) {
  const { boxWidthPx: w, boxHeightPx: h } = input
  const rect = w > 0 && h > 0 ? textRect(shape, w, h) : undefined
  if (!rect || !(rect.r > rect.l && rect.b > rect.t)) return layoutText(input)
  const result = layoutText({
    ...input,
    boxWidthPx: w * (rect.r - rect.l),
    boxHeightPx: h * (rect.b - rect.t),
  })
  const { l, t, r, b } = result.insets
  result.insets = {
    l: l + w * (mirrorText ? 1 - rect.r : rect.l),
    t: t + h * rect.t,
    r: r + w * (mirrorText ? rect.l : 1 - rect.r),
    b: b + h * (1 - rect.b),
  }
  return result
}
