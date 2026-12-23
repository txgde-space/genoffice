/// Observe the cheap placeholders, not the SVG trees. Once revealed, a chart
/// stays mounted until sheet teardown: reverse scrolling cannot interrupt a
/// drag or reset the editor, text measurements or selection.
export class ChartViewport {
  private readonly pending = new Map<Element, () => void>()
  private readonly observer: IntersectionObserver
  private eager = false

  constructor() {
    // Include the nested grid scroller as well as the top-level viewport.
    const margin = { rootMargin: '600px', scrollMargin: '600px' }
    this.observer = new IntersectionObserver((entries) => {
      for (const entry of entries) {
        if (!entry.isIntersecting) continue
        this.pending.get(entry.target)?.()
      }
    }, margin)
  }

  observe(node: Element, reveal: () => void): () => void {
    if (this.eager) {
      reveal()
      return () => {}
    }
    this.pending.set(node, reveal)
    this.observer.observe(node)
    return () => {
      this.observer.unobserve(node)
      this.pending.delete(node)
    }
  }

  /// Print also needs charts whose float DOM has yet to attach.
  revealAll(): void {
    this.eager = true
    for (const reveal of this.pending.values()) reveal()
    this.dispose()
  }

  dispose(): void {
    this.observer.disconnect()
    this.pending.clear()
  }
}
