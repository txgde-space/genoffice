import { afterEach, describe, it, expect, vi } from 'vitest'
import { ChartSyncQueue } from '../src/renderer/chart-sync-queue'

const cell = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }
describe('chart sync scheduling', () => {
  afterEach(() => {
    vi.useRealTimers()
  })
  it('refreshes single cells quickly but merges pasted ranges', async () => {
    vi.useFakeTimers()
    const q = new ChartSyncQueue()
    const sync = vi.fn(async () => {})
    q.enqueue('data', cell, sync)
    await vi.advanceTimersByTimeAsync(40)
    expect(sync).toHaveBeenCalledTimes(1)
    q.enqueue('data', cell, sync)
    q.enqueue('data', { ...cell, startRow: 1, endRow: 5 }, sync)
    await vi.advanceTimersByTimeAsync(45)
    expect(sync).toHaveBeenCalledTimes(1)
    await vi.advanceTimersByTimeAsync(90)
    expect(sync).toHaveBeenLastCalledWith(new Map([['data', { ...cell, endRow: 5 }]]))
  })
  it('serializes slow reads and drops pending work on replacement', async () => {
    vi.useFakeTimers()
    const q = new ChartSyncQueue()
    let finish!: () => void
    q.enqueue(
      'first',
      cell,
      () =>
        new Promise<void>((resolve) => {
          finish = resolve
        }),
    )
    await vi.advanceTimersByTimeAsync(50)
    const sync = vi.fn(async () => {})
    q.enqueue('second', cell, sync)
    await vi.advanceTimersByTimeAsync(50)
    expect(sync).not.toHaveBeenCalled()
    finish()
    await vi.advanceTimersByTimeAsync(0)
    expect(sync).toHaveBeenCalledTimes(1)
    q.enqueue('third', cell, sync)
    q.pending.set('third', cell)
    q.dispose()
    await vi.advanceTimersByTimeAsync(500)
    expect(sync).toHaveBeenCalledTimes(1)
    expect(q.pending.size).toBe(0)
  })
})
