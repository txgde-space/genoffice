import type { WorkbookVisualObject } from '../shared/desktop-api'

type Snapshot = { chart: WorkbookVisualObject['chart'] }

/// One signal per chart part (or session-added visual), scoped to the current
/// sheet installation. A fresh snapshot also invalidates cache-less vectors
/// when there is no journal edit to observe.
export class ChartSignal {
  private listeners = new Set<() => void>()
  private snapshot: Snapshot | undefined

  read = (): Snapshot | undefined => this.snapshot

  subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  publish(chart: WorkbookVisualObject['chart']): void {
    this.snapshot = { chart }
    for (const listener of this.listeners) listener()
  }
}
