import type { CellBounds } from '@genoffice/xlsx-gateway/domain/chart-visual'
import { unionBounds } from './chart-sync-pending'

type Sync = (dirty: ReadonlyMap<string, CellBounds>) => Promise<void>

/// Keep consecutive writes in a single sync. Streamed range reads can take
/// longer than the debounce, so never let two batches commit out of order.
export class ChartSyncQueue {
  readonly pending = new Map<string, CellBounds>()
  private dirty = new Map<string, CellBounds>()
  private timer: ReturnType<typeof setTimeout> | undefined
  private running = false
  private next: Sync | undefined

  enqueue(sheetId: string, bounds: CellBounds, sync: Sync): void {
    const merged = unionBounds(this.dirty.get(sheetId), bounds)
    this.dirty.set(sheetId, merged)
    this.next = sync
    const single =
      this.dirty.size === 1 &&
      merged.startRow === merged.endRow &&
      merged.startColumn === merged.endColumn
    clearTimeout(this.timer)
    this.timer = setTimeout(
      () => {
        this.timer = undefined
        void this.drain()
      },
      single ? 32 : 120,
    )
  }

  private async drain(): Promise<void> {
    if (this.running) return
    this.running = true
    try {
      while (this.next && !this.timer) {
        const sync = this.next
        this.next = undefined
        const dirty = this.dirty
        this.dirty = new Map()
        await sync(dirty)
      }
    } finally {
      this.running = false
    }
  }

  dispose(): void {
    clearTimeout(this.timer)
    this.next = undefined
    this.dirty.clear()
    this.pending.clear()
  }
}
