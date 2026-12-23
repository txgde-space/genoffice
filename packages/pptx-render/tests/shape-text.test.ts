import { describe, expect, it } from 'vitest'
import { makeViewport } from '../src/coords'
import { HeuristicMetrics } from '../src/metrics'
import { presetPolygon } from '../src/preset-geometry'
import { layoutShapeText } from '../src/shape-text'
import { layoutText, type TextLayoutInput } from '../src/text-layout'

const input: TextLayoutInput = {
  boxWidthPx: 200,
  boxHeightPx: 100,
  metrics: new HeuristicMetrics(),
  vp: makeViewport({ cx: 9525000, cy: 9525000 }, 1000),
  body: {
    insets: { l: 0, t: 0, r: 0, b: 0 },
    anchor: 'middle',
    wrap: true,
    paragraphs: [{ runs: [{ text: '中文排版测试内容', fontSize: 15 }] }],
  },
}
describe('DrawingML text area before body margins', () => {
  it('wraps inside a diamond and preserves the rectangle default', () => {
    const full = layoutText(input)
    expect(layoutShapeText({ presetGeometry: 'rect' }, input)).toEqual(full)
    const diamond = layoutShapeText({ presetGeometry: 'diamond' }, input)
    expect(diamond.insets).toEqual({ l: 50, r: 50, t: 25, b: 25 })
    expect(full.lines.length).toBe(1)
    expect(diamond.lines.length).toBe(2)
  })
  it('applies ellipse margins after inscribing the text area', () => {
    const text = layoutShapeText(
      { presetGeometry: 'ellipse' },
      { ...input, body: { ...input.body, insets: { l: 95250, r: 0, t: 0, b: 0 } } },
    )
    expect(text.insets.l).toBeCloseTo(100 * (1 - Math.SQRT1_2) + 10)
    expect(text.insets.r).toBeCloseTo(100 * (1 - Math.SQRT1_2))
    expect(text.insets.t).toBeCloseTo(50 * (1 - Math.SQRT1_2))
  })
  it('follows the shaft thickness, head length and mirrored drawing layer', () => {
    const arrow = { presetGeometry: 'rightArrow', adjust: { adj1: 60000, adj2: 75000 } }
    const normal = layoutShapeText(arrow, input)
    const flipped = layoutShapeText(arrow, input, true)
    expect(normal.insets.r).toBeCloseTo(45)
    expect(normal.insets.t).toBeCloseTo(20)
    expect(flipped.insets.l).toBeCloseTo(45)
    expect(flipped.insets.r).toBe(0)
    expect(flipped.lines).toEqual(normal.lines)
  })
  it('allows long arrow heads to exceed the short side in both outline and text', () => {
    const adjust = { adj2: 150000 }
    expect(presetPolygon('rightArrow', 200, 100, adjust)?.[2]).toBe(50)
    const { insets } = layoutShapeText({ presetGeometry: 'rightArrow', adjust }, input)
    expect(insets.r).toBeCloseTo(75)
  })
  it('tracks the triangle apex and the lower half of the frame', () => {
    const { insets } = layoutShapeText(
      { presetGeometry: 'triangle', adjust: { adj: 20000 } },
      input,
    )
    expect(insets).toEqual({ l: 20, t: 50, r: 80, b: 0 })
  })
  it('uses the same custom frame for vertical text, wrapping and edit-time shrink', () => {
    const customGeometry = { textRect: { l: 0.25, t: 0.5, r: 0.75, b: 1 } }
    for (const vert of [undefined, 'vert', 'eaVert'] as const) {
      const options = {
        ...input,
        body: { ...input.body, vert, autofit: 'shrink' as const, fontScale: 1 },
        refitAutofit: true,
      }
      const actual = layoutShapeText({ customGeometry }, options)
      const expected = layoutText({ ...options, boxWidthPx: 100, boxHeightPx: 50 })
      expect(actual.insets).toEqual({ l: 50, r: 50, t: 50, b: 0 })
      expect(actual.lines).toEqual(expected.lines)
      expect(actual.fontScale).toBe(expected.fontScale)
    }
  })
  it('falls back safely when the shaft is collapsed', () => {
    expect(layoutShapeText({ presetGeometry: 'upArrow', adjust: { adj1: 0 } }, input)).toEqual(
      layoutText(input),
    )
  })
})
