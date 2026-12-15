/**
 * A DOCX room's snapshot, as operations: what makes a copy opened on the uploaded file the room's document at a sequence
 * number. A DOCX operation names paragraphs and runs as the uploaded file has them (ids given in reading order, source
 * runs): a file saved from a snapshot would name them otherwise, and the history after it would land elsewhere. So a
 * DOCX snapshot keeps the upload as its file and brings the document there with `init`, which a copy that joins applies
 * first, then the batches after the snapshot. Every copy, joined before the snapshot or after it, has the same ids.
 *
 * `init` is worked out by a copy that applied the room's history to the upload (`compact`):
 *   - what the history did to the document as a whole and to its parts, in its order: document-level changes (styles,
 *     page, headers and footers), pictures and links, comments. These ops are not transformed by the ones before them
 *     (see `DocxCollab.transform`): as the log has them, they are as every copy applied them;
 *   - the body: the top-level blocks that are not as the upload has them, region by region, each a change of blocks
 *     from the upload's blocks there to the document's. A block is as the upload has it when it is the same object in
 *     the editor's model (an edit, a conversion, a look made again replaces it). A paragraph a page break cuts is one
 *     paragraph: all its parts are in one region.
 */
import type { Block, Paragraph } from '../core/docx/types'
import type { BKey, DocxOp } from './docx'

const keyOf = (b: Block): BKey | null => (b.t === 'p' ? (b.pid !== undefined ? { p: b.pid } : null) : b.t === 'tbl' ? { tid: b.tid, item: b.item } : null)

/**
 * `initial`: the top-level blocks of the model as the upload was read; `final`: as they are after `history`, the
 * operations applied since the upload, in order (those of the snapshot the copy started from, then the batches).
 */
export function docxInit(initial: readonly Block[], final: readonly Block[], history: readonly DocxOp[]): DocxOp[] {
  const ops: DocxOp[] = []
  for (const op of history) if (op && (op.t === 'call' || op.t === 'image' || op.t === 'link' || op.t === 'comment')) ops.push(op)
  // the blocks left as they were: in both, in the same order
  const had = new Set(initial)
  const kept = new Set<Block>()
  let last = -1
  const at = new Map(initial.map((b, i) => [b, i]))
  for (const b of final) {
    const i = at.get(b)
    if (!had.has(b) || i === undefined || i <= last) continue
    kept.add(b)
    last = i
  }
  // (a paragraph is kept whole or not at all: its parts are one paragraph)
  const pidOf = (b: Block) => (b.t === 'p' ? (b as Paragraph).pid : undefined)
  const cut = new Set<number>()
  for (const list of [initial, final])
    for (const b of list) {
      const pid = pidOf(b)
      if (pid !== undefined && !kept.has(b)) cut.add(pid)
    }
  for (const b of [...kept]) {
    const pid = pidOf(b)
    if (pid !== undefined && cut.has(pid)) kept.delete(b)
  }
  let i = 0
  let j = 0
  let prev: BKey | null = null
  const region = (ii: number, jj: number) => {
    const removed = initial.slice(i, ii)
    const added = final.slice(j, jj)
    if (!removed.length && !added.length) return
    // (the paragraphs of the region the upload has too come as the document has them: a change of blocks keeps those
    // as the copy that receives it has them, but for the ones it says it wrote, `set`)
    const was = new Set(removed.flatMap((b) => (b.t === 'p' && b.pid !== undefined ? [b.pid] : [])))
    const set = [...new Set(added.flatMap((b) => (b.t === 'p' && b.pid !== undefined && was.has(b.pid) ? [b.pid] : [])))]
    ops.push({ t: 'blocks', before: removed.map(keyOf).filter((k): k is BKey => !!k), prev, next: added.map((b) => structuredClone(b)), ...(set.length ? { set } : {}) })
  }
  for (const b of final) {
    if (!kept.has(b)) continue
    const ii = initial.indexOf(b, i)
    const jj = final.indexOf(b, j)
    region(ii, jj)
    prev = keyOf(b)
    i = ii + 1
    j = jj + 1
  }
  region(initial.length, final.length)
  return ops
}
