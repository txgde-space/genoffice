import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import type { Transaction } from '@tiptap/pm/state'
import { ReplaceAroundStep, ReplaceStep, StepMap } from '@tiptap/pm/transform'
import type { DecorationSet } from '@tiptap/pm/view'

/**
 * Ranges a transaction touched, as [from, to] in its final document; null
 * when a step is of a kind this cannot place, so the caller must rescan.
 */
function collectRanges(tr: Transaction): Array<[number, number]> | null {
  const maps = tr.mapping.maps
  const ranges: Array<[number, number]> = []
  // Mark-only transactions have no positions to carry through later steps.
  const fixed = maps.every((map) => map === StepMap.empty)
  let unknown = false
  tr.steps.forEach((step, i) => {
    // positions after step i, carried through the later steps into the final doc
    const push = (start: number, end: number) => {
      let from = start
      let to = end
      if (!fixed) {
        for (let j = i + 1; j < maps.length; j++) {
          from = maps[j].map(from, -1)
          to = maps[j].map(to, 1)
        }
      }
      ranges.push([from, to])
    }
    let moved = false
    maps[i].forEach((_oldStart, _oldEnd, newStart, newEnd) => {
      moved = true
      push(newStart, newEnd)
    })
    if (moved) return
    // mark and attribute steps leave positions alone but change the nodes
    const s = step as { from?: unknown; to?: unknown; pos?: unknown }
    if (typeof s.from === 'number' && typeof s.to === 'number') push(s.from, s.to)
    else if (typeof s.pos === 'number') push(s.pos, s.pos + 1)
    else unknown = true
  })
  return unknown ? null : ranges
}

// Decoration, spelling and IME plugins inspect the same transaction. A
// transaction can still grow while it is being built, so cache one version.
interface EditSnapshot {
  doc: ProseMirrorNode
  steps: number
  ranges: Array<[number, number]> | null
  blocks?: Set<number> | null
}
const edits = new WeakMap<Transaction, EditSnapshot>()

function snapshot(tr: Transaction): EditSnapshot {
  const cached = edits.get(tr)
  if (cached && cached.doc === tr.doc && cached.steps === tr.steps.length) return cached
  const next = { doc: tr.doc, steps: tr.steps.length, ranges: collectRanges(tr) }
  edits.set(tr, next)
  return next
}

export function touchedRanges(tr: Transaction): Array<[number, number]> | null {
  return snapshot(tr).ranges?.map<[number, number]>(([from, to]) => [from, to]) ?? null
}

/**
 * Top-level blocks a transaction touched, as offsets in its final document;
 * null when a step replaces so much that recomputing everything is cheaper.
 */
export function touchedTopLevelBlocks(tr: Transaction): Set<number> | null {
  const edit = snapshot(tr)
  if (edit.blocks === undefined) edit.blocks = collectBlocks(edit)
  return edit.blocks && new Set(edit.blocks)
}

function collectBlocks({ doc, ranges }: EditSnapshot): Set<number> | null {
  if (!ranges) return null
  const touched = new Set<number>()
  if (!ranges.length) return touched
  // Typing in one paragraph (including a table cell) needs only its ancestor.
  if (ranges.length === 1) {
    const [from, to] = ranges[0]
    const pos = doc.resolve(from)
    if (pos.depth && to <= pos.after(1)) {
      return doc.childCount < 2 ? null : new Set([pos.before(1)])
    }
  }
  // Keep the original order for touchedText. Sweep the sorted copy once,
  // preserving strict overlap even for deletions at a block boundary.
  const sorted = ranges.slice().sort((a, b) => a[0] - b[0])
  let i = 0
  let offset = 0
  for (let j = 0; j < doc.childCount; j++) {
    while (i < sorted.length && sorted[i][1] <= offset) i++
    if (i === sorted.length) break
    const end = offset + doc.child(j).nodeSize
    if (sorted[i][0] < end) {
      touched.add(offset)
      if (touched.size * 2 > doc.childCount) return null
    }
    offset = end
  }
  return touched
}

/** whether any range the transaction touched intersects a node matching the
    predicate in its final document. Unknown step kinds answer "yes" — the
    safe direction, since callers use this to skip a whole-document walk. */
export function touchesNode(
  tr: Transaction,
  predicate: (node: ProseMirrorNode) => boolean,
): boolean {
  const { ranges } = snapshot(tr)
  if (!ranges) return true
  for (const range of ranges) {
    const from = Math.min(range[0], range[1])
    const to = Math.max(range[0], range[1])
    let hit = false
    tr.doc.nodesBetween(from, to, (node) => {
      if (predicate(node)) {
        hit = true
        return false
      }
      return true
    })
    if (hit) return true
  }
  return false
}

/** the text a transaction inserted or replaced, in its final document; null
    when a step is of a kind this cannot place */
export function touchedText(tr: Transaction): string | null {
  const { ranges } = snapshot(tr)
  if (!ranges) return null
  let out = ''
  for (const range of ranges) {
    const from = Math.min(range[0], range[1])
    const to = Math.max(range[0], range[1])
    if (to > from) out += tr.doc.textBetween(from, to, ' ')
  }
  return out
}

/** whether the transaction removed any content: deletions cannot introduce a
    new node, but they can remove the last instance of one that was there.
    A cross-block deletion lands as ReplaceAroundStep (its outer range minus
    the retained gap always removes the boundaries). */
export function deletedAnything(tr: Transaction): boolean {
  return tr.steps.some(
    (s) =>
      (s instanceof ReplaceStep && s.to > s.from) ||
      (s instanceof ReplaceAroundStep && s.from < s.to),
  )
}

/** a single insertion at the document end: every existing position survives unchanged */
export function appendsAtEnd(tr: Transaction): boolean {
  if (tr.steps.length !== 1) return false
  const step = tr.steps[0]
  if (!(step instanceof ReplaceStep)) return false
  return step.from === step.to && step.from === tr.before.content.size
}

/**
 * Top-level blocks whose decorations a plugin only mapped (an IME composition
 * was open), carried from each set to the next, so the refresh at
 * compositionend recomputes those blocks and not the whole document.
 */
export class HeldBlocks {
  private readonly bySet = new WeakMap<DecorationSet, readonly number[] | 'all'>()

  /** records on `next` what `old` still owed, plus this transaction's blocks when it was held back */
  carry(old: DecorationSet, next: DecorationSet, tr: Transaction, held: boolean): DecorationSet {
    const prev = this.bySet.get(old)
    if (prev === undefined && !held) return next
    let blocks: readonly number[] | 'all' = prev ?? []
    if (blocks !== 'all' && tr.docChanged) {
      const mapped = blocks.map((pos) => tr.mapping.map(pos))
      const touched = held ? touchedTopLevelBlocks(tr) : new Set<number>()
      blocks = touched ? [...new Set([...mapped, ...touched])] : 'all'
    }
    this.bySet.set(next, blocks)
    return next
  }

  /** offsets of the blocks `set` still owes in `doc`, cleared; null when only a full rebuild will do */
  take(set: DecorationSet, doc: ProseMirrorNode): Set<number> | null {
    const blocks = this.bySet.get(set)
    this.bySet.delete(set)
    if (blocks === 'all') return null
    const out = new Set<number>()
    for (const pos of blocks ?? []) {
      if (pos < 0 || pos >= doc.content.size) continue
      const $pos = doc.resolve(pos)
      out.add($pos.depth ? $pos.before(1) : pos)
    }
    return out
  }
}
