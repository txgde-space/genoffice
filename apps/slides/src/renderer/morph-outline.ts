import type { RenderNode, ShapeRenderNode } from '@genoffice/pptx-render'

/** Local radii in fractions of the frame. The stage already interpolates the frame size. */
function corners(n: ShapeRenderNode): [number, number] | undefined {
  if (n.pathData || n.fillPathData || n.strokePathData || n.polygonPoints || n.line) return
  switch (n.presetGeometry) {
    case 'ellipse':
      return [0.5, 0.5]
    case 'rect':
      return [0, 0]
    case 'roundRect': {
      const { w, h } = n.box
      const r = n.cornerRadiusPx ?? Math.min(w, h) * 0.16667
      return [r / w, r / h]
    }
  }
}

/** The same four quarter curves cover a rectangle, a rounded rectangle and an ellipse.
 * Work in the target frame, so Posed can apply the normal size/turn/flip transform. */
export function morphOutline(from: RenderNode, to: RenderNode, q: number): RenderNode {
  if (
    q >= 1 ||
    (from.type !== 'shape' && from.type !== 'text') ||
    (to.type !== 'shape' && to.type !== 'text')
  )
    return to
  const { w, h } = to.box
  if (w <= 0 || h <= 0 || from.box.w <= 0 || from.box.h <= 0) return to
  const a = from.polygonPoints
  const b = to.polygonPoints
  if (
    a &&
    b &&
    a.length === b.length &&
    from.presetGeometry &&
    from.presetGeometry === to.presetGeometry
  ) {
    // Same preset, different adjustment handles: vertices correspond in drawing order.
    const sx = w / from.box.w
    const sy = h / from.box.h
    if (!b.some((v, i) => Math.abs(v - a[i]! * (i % 2 ? sy : sx)) > 1e-6)) return to
    return { ...to, polygonPoints: b.map((v, i) => v * q + a[i]! * (i % 2 ? sy : sx) * (1 - q)) }
  }
  const start = corners(from)
  const end = corners(to)
  if (!start || !end || (start[0] === end[0] && start[1] === end[1])) return to
  const x = w * (start[0] * (1 - q) + end[0] * q)
  const y = h * (start[1] * (1 - q) + end[1] * q)
  if (x === 0 || y === 0) return { ...to, presetGeometry: 'rect', cornerRadiusPx: 0 }
  const k = (4 * (Math.SQRT2 - 1)) / 3
  const dx = x * (1 - k)
  const dy = y * (1 - k)
  const pathData = [
    'M',
    x,
    0,
    'L',
    w - x,
    0,
    'C',
    w - dx,
    0,
    w,
    dy,
    w,
    y,
    'L',
    w,
    h - y,
    'C',
    w,
    h - dy,
    w - dx,
    h,
    w - x,
    h,
    'L',
    x,
    h,
    'C',
    dx,
    h,
    0,
    h - dy,
    0,
    h - y,
    'L',
    0,
    y,
    'C',
    0,
    dy,
    dx,
    0,
    x,
    0,
    'Z',
  ].join(' ')
  return { ...to, pathData }
}
