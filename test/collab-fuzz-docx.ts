/**
 * The DOCX driver of the seeded convergence fuzzer (test/collab-fuzz-lib.ts): the same schedule (manual wires, drops,
 * reconnects), log replay, `compact` and shrinking as XLSX and PPTX, with a document's actions. Every replica has an
 * editor with no view (`docxHost`): DOCX edits are made by the editor, then written to its worker.
 *
 * Actions name paragraphs by a number (`p`), taken modulo the paragraphs an action may touch when it runs, and places
 * by another (`o`), modulo the paragraph's length: plain data, so a trace replays and shrinks.
 *
 * Besides the saved files (invariant 1), `extra` checks what a copy holds beside its file: each copy's worker holds
 * what its editor's model writes, the copies show the document the same (looks, styles, list markers), and their
 * fingerprints agree. Sentinels (invariant 3): a paragraph "SENT<n>" a replica adds at the end of the document, which
 * no other action touches; it must be there once, unless its author undid since or someone rejected changes.
 */
import { DocumentClient } from '../src/core/worker/client'
import { decode, encode } from '../src/collab/codec'
import { compact } from '../src/collab/compact'
import type { Snapshot } from '../src/collab/protocol'
import { getHost } from '../src/collab/hosts'
import { docxHost } from '../src/collab/docx-host'
import type { DocxHost } from '../src/collab/docx'
import type { DocxDocument } from '../src/core/docx/parser'
import { paraSpec } from '../src/core/docx/spec'
import { bodyOrder, genParagraph } from '../src/core/docx/writer'
import type { Block, Paragraph } from '../src/core/docx/types'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { plen, runsText, type RRun } from '../src/react/edit/rich'
import { normalizeCommon, registerDriver, Rng, type Action, type Ctx, type Driver, type GenLog, type GenState, type Replica, type Sentinel } from './collab-fuzz-lib'

// (a picture's size is read by the browser's Image, which the tests do not have: every picture is 1 × 1)
if (!('Image' in globalThis)) {
  ;(globalThis as Record<string, unknown>).Image = class {
    naturalWidth = 1
    naturalHeight = 1
    onload?: () => void
    set src(_: string) {
      queueMicrotask(() => this.onload?.())
    }
  }
}

const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))
const WORDS = ['red', 'green', 'blue', 'x', 'y', 'z', 'q1', 'q2']

const host = (rep: Replica): DocxHost => getHost<DocxHost>(rep.client, 'docx')!

const isSent = (p: Paragraph) => runsText(p.runs as RRun[]).startsWith('SENT')

/** the top-level paragraphs an action may touch, as [paragraph, block index]: not a sentinel, nor (for `join`) the one after it */
function touchable(st: DocxHost['st'], join = false): [Paragraph, number][] {
  const out: [Paragraph, number][] = []
  st.blocks.forEach((b, i) => {
    if (b.t !== 'p' || b.pid === undefined || b.ro || isSent(b)) return
    const prev = st.blocks[i - 1]
    if (join && (i === 0 || prev?.t !== 'p' || isSent(prev))) return
    out.push([b, i])
  })
  return out
}

/** the paragraphs, those of tables' cells included */
const flat = (blocks: Block[]): Paragraph[] => blocks.flatMap((b) => (b.t === 'p' ? [b] : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => flat(c.blocks))) : []))

function docxGen(rng: Rng, g: GenState): Action | null {
  const fams: [string, number][] = [
    ['type', 16],
    ['del', 6],
    ['enter', 5],
    ['join', 3],
    ['fmt', 5],
    ['link', 2],
    ['table', 2],
    ['cell', 4],
    ['tableOp', 3],
    ['undo', 5],
    ['redo', 3],
    ['comment', 3],
    ['commentEdit', 2],
    ['track', 2],
    ['review', 1],
    ['list', 2],
    ['style', 2],
    ['page', 1],
    ['hf', 1],
    ['paste', 2],
    ['image', 1],
    ['sent', 3],
  ]
  const fam = fams[rng.weighted(fams.map(([, w]) => w))][0]
  const n = ++g.uid
  const p = rng.int(1000)
  const o = rng.int(1000)
  switch (fam) {
    case 'type':
      return { fam, p, o, text: rng.chance(0.3) ? ` ${rng.pick(WORDS)}${n}` : `t${n}` }
    case 'del':
      return { fam, p, o, len: rng.range(1, 6) }
    case 'enter':
    case 'join':
    case 'table':
    case 'image':
      return { fam, p, o }
    case 'fmt':
      return { fam, p, o, len: rng.range(1, 8), k: rng.pick(['b', 'i', 'u'] as const) }
    case 'link':
      return { fam, p, o, len: rng.range(1, 6), url: `example.com/${n}` }
    case 'cell':
      return { fam, t: rng.int(10), c: rng.int(10), text: `c${n}` }
    case 'tableOp':
      return { fam, t: rng.int(10), c: rng.int(10), op: rng.pick(['rowAbove', 'rowBelow', 'colLeft', 'colRight', 'delRow', 'delCol', 'delTable'] as const) }
    case 'undo':
    case 'redo':
      return { fam }
    case 'comment':
      return { fam, p, o, len: rng.range(1, 6), id: `${(g.who + 10).toString(16).toUpperCase()}${String(n).padStart(7, '0')}`, text: `note ${n}` }
    case 'commentEdit':
      return { fam, pick: rng.int(1000), what: rng.pick(['reply', 'done', 'delete', 'text'] as const), id: `${(g.who + 10).toString(16).toUpperCase()}${String(n).padStart(7, '0')}`, text: `re ${n}` }
    case 'track':
      return { fam }
    case 'review':
      return { fam, accept: rng.chance(0.6) }
    case 'list':
      return { fam, p, kind: rng.pick(['bullet', 'number'] as const) }
    case 'style':
      return { fam, p, canon: rng.pick(['h1', 'h2', 'title', 'normal'] as const) }
    case 'page':
      return { fam, ml: rng.range(40, 90), mr: rng.range(40, 90) }
    case 'hf':
      return { fam, kind: rng.pick(['header', 'footer'] as const), text: rng.chance(0.3) ? '{PAGE}' : `hf ${n}` }
    case 'paste':
      return { fam, p, o, n, table: rng.chance(0.2) }
    case 'sent':
      return { fam, sid: n }
  }
  return null
}

async function docxRun(ctx: Ctx, rep: Replica, a: Action): Promise<string> {
  const { editor: ed, st } = host(rep)
  const name = `u${rep.who}`
  ed.author = () => name
  const pick = (join = false) => {
    const ps = touchable(st, join)
    if (!ps.length) return null
    const [para, bi] = ps[(a.p as number) % ps.length]
    const n = plen(para.runs as RRun[])
    return { para, bi, pa: String(bi), n, o: (a.o as number) % (n + 1) }
  }
  const caret = (pa: string, o: number) => ({ a: { pa, o }, f: { pa, o } })
  const range = (x: { pa: string; n: number; o: number }, len: number) => {
    const s = Math.min(x.o, Math.max(0, x.n - 1))
    return { a: { pa: x.pa, o: s }, f: { pa: x.pa, o: Math.min(x.n, s + len) } }
  }
  /** the paragraph address of cell `c` of table `t`, among the tables there are */
  const cellAt = () => {
    const tables = st.blocks.map((b, i) => [b, i] as const).filter(([b]) => b.t === 'tbl' && b.tid !== undefined)
    if (!tables.length) return null
    const [t, ti] = tables[(a.t as number) % tables.length]
    if (t.t !== 'tbl') return null
    const cells = t.rows.flatMap((r, ri) => r.cells.map((c, ci) => ({ ri, ci, c }))).filter((x) => x.c.blocks[0]?.t === 'p')
    if (!cells.length) return null
    const { ri, ci } = cells[(a.c as number) % cells.length]
    return `${ti}.${ri}.${ci}.0`
  }
  switch (a.fam) {
    case 'type': {
      const x = pick()
      if (!x) return 'type: no paragraph'
      opInsert(ed, caret(x.pa, x.o), a.text as string)
      return `p${x.para.pid}@${x.o} type ${JSON.stringify(a.text)}`
    }
    case 'del': {
      const x = pick()
      if (!x || !x.n) return 'del: nothing'
      const r = range(x, a.len as number)
      opDelete(ed, r)
      return `p${x.para.pid} delete ${r.a.o}-${r.f.o}`
    }
    case 'enter': {
      const x = pick()
      if (!x) return 'enter: no paragraph'
      opEnter(ed, caret(x.pa, x.o))
      return `p${x.para.pid}@${x.o} enter`
    }
    case 'join': {
      const x = pick(true)
      if (!x) return 'join: no paragraph'
      opBackspace(ed, caret(x.pa, 0))
      return `p${x.para.pid} join to the one before`
    }
    case 'fmt': {
      const x = pick()
      if (!x || !x.n) return 'fmt: nothing'
      ed.input.lastSel = range(x, a.len as number)
      ed.toggle(a.k as 'b' | 'i' | 'u')
      return `p${x.para.pid} toggle ${a.k}`
    }
    case 'link': {
      const x = pick()
      if (!x || !x.n) return 'link: nothing'
      await ed.setLink(a.url as string, range(x, a.len as number))
      return `p${x.para.pid} link ${a.url}`
    }
    case 'table': {
      const x = pick()
      if (!x) return 'table: no paragraph'
      ed.input.lastSel = caret(x.pa, x.o)
      ed.insertTable(2, 2)
      return `p${x.para.pid} table`
    }
    case 'cell': {
      const pa = cellAt()
      if (!pa) return 'cell: no table'
      opInsert(ed, caret(pa, 0), a.text as string)
      return `cell ${pa} type ${a.text}`
    }
    case 'tableOp': {
      const pa = cellAt()
      if (!pa) return 'tableOp: no table'
      ed.input.lastSel = caret(pa, 0)
      ed.tableOp(a.op as Parameters<typeof ed.tableOp>[0])
      return `cell ${pa} ${a.op}`
    }
    case 'undo':
      ed.undo()
      return 'undo'
    case 'redo':
      ed.redo()
      return 'redo'
    case 'comment': {
      const x = pick()
      if (!x || !x.n) return 'comment: nothing'
      const range0 = ed.commentRange(range(x, a.len as number))
      if (!range0) return 'comment: no text'
      const id = a.id as string
      void rep.client.call('comments.set', id, { id, author: { name }, time: '2026-12-01T10:00:00Z', text: a.text as string })
      ed.markComment(id, range0)
      return `p${x.para.pid} comment ${id}`
    }
    case 'commentEdit': {
      const all = (await rep.client.call('comments.list')) as { id: string; parent?: string; text: string; done?: boolean; author: { name: string }; time: string }[]
      const roots = all.filter((c) => !c.parent)
      if (!roots.length) return 'commentEdit: no thread'
      const c = roots[(a.pick as number) % roots.length]
      if (a.what === 'reply') {
        const id = a.id as string
        await rep.client.call('comments.set', id, { id, parent: c.id, author: { name }, time: '2026-12-01T11:00:00Z', text: a.text as string })
      } else if (a.what === 'delete') await rep.client.call('comments.set', c.id, null)
      else await rep.client.call('comments.set', c.id, a.what === 'done' ? { ...c, done: !c.done } : { ...c, text: a.text as string })
      return `comment ${c.id} ${a.what}`
    }
    case 'track':
      ed.setTracking(!ed.tracking)
      return `tracking ${ed.tracking ? 'on' : 'off'}`
    case 'review': {
      const n = ed.review(a.accept as boolean, true)
      return `${a.accept ? 'accept' : 'reject'} all (${n})`
    }
    case 'list': {
      const x = pick()
      if (!x) return 'list: no paragraph'
      ed.input.lastSel = caret(x.pa, 0)
      ed.toggleList(a.kind as 'bullet' | 'number')
      return `p${x.para.pid} list ${a.kind}`
    }
    case 'style': {
      const x = pick()
      if (!x) return 'style: no paragraph'
      ed.input.lastSel = caret(x.pa, 0)
      await ed.applyCanon(a.canon as 'h1')
      return `p${x.para.pid} style ${a.canon}`
    }
    case 'page':
      await ed.setPage({ ml: a.ml as number, mr: a.mr as number })
      return `page ml ${a.ml} mr ${a.mr}`
    case 'hf':
      await ed.setHeaderFooter({ parts: { [a.kind as 'header' | 'footer']: [{ text: a.text as string, align: 'center' }] } })
      return `${a.kind} ${a.text}`
    case 'paste': {
      const x = pick()
      if (!x) return 'paste: no paragraph'
      const table = a.table ? `<table><tr><td>t${a.n}</td><td>u</td></tr></table>` : ''
      const html = `<p><b>p${a.n}</b> pasted</p>${table}<p>after ${a.n}</p>`
      ed.pasteRich(caret(x.pa, x.o), { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
      return `p${x.para.pid}@${x.o} paste`
    }
    case 'image': {
      const x = pick()
      if (!x) return 'image: no paragraph'
      await ed.insertImages([new File([PNG], 'p.png', { type: 'image/png' })], caret(x.pa, x.o))
      return `p${x.para.pid}@${x.o} image`
    }
    case 'sent': {
      // a paragraph of its own at the end, with a text nobody else writes
      let last = -1
      st.blocks.forEach((b, i) => {
        if (b.t === 'p' && b.pid !== undefined && !b.ro) last = i
      })
      if (last < 0) return 'sent: no paragraph'
      const p = st.blocks[last] as Paragraph
      opEnter(ed, caret(String(last), plen(p.runs as RRun[])))
      const text = `SENT${a.sid}`
      const at = st.blocks.findIndex((b, i) => i > last && b.t === 'p' && plen(b.runs as RRun[]) === 0)
      if (at < 0) return 'sent: no new paragraph'
      opInsert(ed, caret(String(at), 0), text)
      ;(ctx.data as { sent?: Sentinel[] }).sent!.push({ id: a.sid as number, who: rep.who, kind: 'para', undoneAfter: false, d: { text } })
      return `sentinel ${text}`
    }
  }
  return `? ${a.fam}`
}

/** the paragraphs whose XML a copy's worker holds is not what its editor's model writes */
async function outOfStep(rep: Replica): Promise<string[]> {
  const { editor, st } = host(rep)
  for (let i = 0; editor.busy && i < 1000; i++) await new Promise((r) => setTimeout(r, 1))
  const doc = (rep.client as unknown as { engine: { docx: DocxDocument } }).engine.docx
  const all = flat(st.blocks)
  const out: string[] = []
  for (const pid of new Set(all.map((p) => p.pid))) {
    const held = pid === undefined ? undefined : doc.genXml.get(pid)
    if (held === undefined) continue
    const now = (await genParagraph(doc, { ...paraSpec(all.filter((p) => p.pid === pid)), pristine: false })).xml
    if (now === held) continue
    let k = 0
    while (now[k] === held[k]) k++
    out.push(`replica ${rep.who} paragraph ${pid} is out of step with its worker\n      worker: ${JSON.stringify(held.slice(Math.max(0, k - 80), k + 120))}\n      model : ${JSON.stringify(now.slice(Math.max(0, k - 80), k + 120))}`)
  }
  // the order a save writes the paragraphs in (those of tables' cells included) is the model's: a table new to the
  // file put after the paragraph before a table it follows was saved before that table
  const order = bodyOrder(doc)
  const inWorker = new Set(order)
  const inModel = new Set(all.flatMap((p) => (p.pid !== undefined ? [p.pid] : [])))
  const saved = order.filter((pid) => inModel.has(pid))
  // (the parts of a paragraph a page break cuts are one paragraph)
  const shownOrder = all.flatMap((p) => (p.pid !== undefined && inWorker.has(p.pid) ? [p.pid] : [])).filter((pid, i, xs) => pid !== xs[i - 1])
  const at = saved.findIndex((pid, i) => pid !== shownOrder[i])
  if (at >= 0 || saved.length !== shownOrder.length) {
    const i = at >= 0 ? at : Math.min(saved.length, shownOrder.length)
    out.push(`replica ${rep.who} saves its paragraphs in another order than its model has them, from the ${i}th\n      worker: ${saved.slice(Math.max(0, i - 3), i + 4).join(' ')}\n      model : ${shownOrder.slice(Math.max(0, i - 3), i + 4).join(' ')}`)
  }
  return out
}

const canon = (v: unknown): string =>
  JSON.stringify(v, (_k, x) => (x && typeof x === 'object' && !Array.isArray(x) ? Object.fromEntries(Object.keys(x).sort().map((k) => [k, (x as Record<string, unknown>)[k]])) : x))

/** how a copy shows its paragraphs: each one's look, style, list marker, and the look of each character */
const shown = (st: DocxHost['st']): string[] =>
  flat(st.blocks).map((p) => canon({ pid: p.pid, ps: p.ps, sid: p.sid, marker: p.marker, lst: p.lst, ilvl: p.ilvl, chars: p.runs.flatMap((r) => (r.t === 'text' ? [...r.text].map(() => canon(r.s)) : [r.t])) }))

async function docxExtra(ctx: Ctx): Promise<string[]> {
  const out: string[] = []
  for (const r of ctx.reps) out.push(...(await outOfStep(r)))
  const views = ctx.reps.map((r) => shown(host(r).st))
  for (let i = 1; i < views.length; i++) {
    const k = views[0].findIndex((x, j) => x !== views[i][j])
    if (k >= 0 || views[0].length !== views[i].length) {
      const at = k >= 0 ? k : Math.min(views[0].length, views[i].length)
      const order = (r: Replica) => host(r).st.blocks.map((b) => (b.t === 'p' ? `p${b.pid}${b.pb ? '^' : ''}` : b.t === 'tbl' ? `T${b.tid ?? 'i' + b.item}` : b.t)).join(' ')
      out.push(`replica 0 and replica ${i} show paragraph ${at} differently\n      0: ${views[0][at]?.slice(0, 300)}\n      ${i}: ${views[i][at]?.slice(0, 300)}${process.env.FUZZ_ORDER ? `\n      blocks 0: ${order(ctx.reps[0])}\n      blocks ${i}: ${order(ctx.reps[i])}` : ''}`)
      break
    }
  }
  const digests = await Promise.all(ctx.reps.map((r) => r.client.direct('collab.digest')))
  if (new Set(digests).size > 1) out.push(`the fingerprints differ: ${digests.join(' ')}`)
  out.push(...(await snapshotCheck(ctx, digests[0], views[0])))
  return out
}

/**
 * The room's document as snapshots (`compact`: the upload and the operations that bring it there, `docxInit`), as a
 * server takes them: one halfway through the log, the next from it (its `init`, then the batches after it), and a copy
 * of the upload that joins from that one (`init` in the welcome, its file checked against `origin`). Each is the
 * replicas' document: fingerprint, what it shows, its worker in step with its model.
 */
async function snapshotCheck(ctx: Ctx, digest: string | null, view: string[]): Promise<string[]> {
  const log = ctx.hub.rooms.get('room')?.log ?? []
  const base = await docxDriver.base()
  const half = log[Math.floor(log.length / 2)]?.seq ?? 0
  const first = await DocumentClient.open(base, { worker: false })
  const next = await DocumentClient.open(base, { worker: false })
  const joined = await DocumentClient.open(base, { worker: false })
  const out: string[] = []
  const same = async (who: string, client: DocumentClient) => {
    const d = await client.direct('collab.digest')
    if (d !== digest) out.push(`${who} has another fingerprint: ${d} (the replicas ${digest})`)
    const shownThere = shown((await docxHost(client)).st)
    const k = view.findIndex((x, i) => x !== shownThere[i])
    if (k >= 0 || view.length !== shownThere.length) {
      const at = k >= 0 ? k : Math.min(view.length, shownThere.length)
      out.push(`${who} shows paragraph ${at} differently\n      replicas: ${view[at]?.slice(0, 300)}\n      ${who}: ${shownThere[at]?.slice(0, 300)}`)
    }
    out.push(...(await outOfStep({ who: 99, client } as Replica)).map((m) => `${who}: ${m}`))
  }
  try {
    const a = await compact(first, { batches: log.filter((b) => b.seq <= half) })
    const b = await compact(next, { from: a, batches: log })
    await same(`the copy that applied snapshot ${a.seq} (${a.init?.length} ops) and the batches after it`, next)
    // (as a store keeps it and the hub sends it)
    await compact(joined, { from: decode<Snapshot>(encode(b)), batches: [] })
    await same(`a copy that joined from snapshot ${b.seq} (${b.init?.length} ops)`, joined)
    return out
  } catch (e) {
    return [...out, `snapshot: ${(e as Error).message}`]
  } finally {
    first.destroy()
    next.destroy()
    joined.destroy()
  }
}

async function docxLoss(ctx: Ctx, rep: Replica, g: GenLog): Promise<string[]> {
  if (g.slideStructure) return []
  const texts = flat(host(rep).st.blocks).map((p) => runsText(p.runs as RRun[]))
  const out: string[] = []
  for (const s of g.sentinels.filter((x) => x.kind === 'para' && !x.undoneAfter)) {
    const hits = texts.filter((t) => t === s.d.text).length
    if (hits !== 1) out.push(`sentinel paragraph ${s.d.text} (replica ${s.who}) found ${hits} times, expected 1`)
  }
  void ctx
  return out
}

export const docxDriver: Driver = {
  base: async () => Bun.file(`${import.meta.dir}/../playground/public/samples/sample.docx`) as unknown as Blob,
  async prepare(client: DocumentClient) {
    await docxHost(client)
  },
  gen: docxGen,
  run: docxRun,
  normalize: (part, text) => normalizeCommon(part, text),
  loss: docxLoss,
  // (document-level changes wait for the hub's order)
  structural: (a) => ['style', 'page', 'hf'].includes(a.fam),
  describe: (a) => JSON.stringify(a),
  extra: docxExtra,
}

registerDriver('docx', docxDriver)
