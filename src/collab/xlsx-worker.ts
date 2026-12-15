/**
 * Worker side of XLSX collaboration: runs operations on the XlsxEditor without its undo
 * history, keeping one exact record per applied operation (for rebasing and shared undo).
 */
import type { Change, XfSpec, XlsxEditor, XRec } from '../core/xlsx/editor'
import type { MarkOwner } from '../core/xlsx/marks'
import type { BookOp, CellInput, ClipCell, Range, SheetProgress, XlsxEditResult } from '../core/xlsx/types'
import { canonCols, rowKey } from '../core/xlsx/layout'
import { expandShared } from '../core/xlsx/structure'
import { MAX_COL, T_EMPTY, T_SST, T_STR, type XlsxWorkbook } from '../core/xlsx/workbook'
import { crc32 } from '../core/zipwrite'
import { STRUCTURAL, type XOp } from './xlsx-ops'
import type { ApplyKind } from './session'

interface Rec {
  ch?: Change
  /** style table sizes before the op, when the op derived new styles (dropped again when it is undone) */
  styles?: Record<string, number>
  /**
   * The save marks the op set, while it may still be taken back (a local op the hub has not sequenced): they go with
   * it, and a replica that took it back saves what one that never had it saves (see `MarkTracker`).
   */
  marks?: MarkOwner
  op: string
  /** who made the op (the site its id names) */
  site: string
}

/**
 * Records kept per site (the ones a shared undo can still name). Undo and redo take the last 200 ops of the one who
 * made them, so 300 of a site are never short; records are not kept by the order they were made *here*: that order
 * differs between replicas (an op that commuted with a remote one was applied before it here and after it there), and
 * with it which record a global limit drops, so a shared revert was applied by one replica and skipped by another.
 * The ops of one site are applied in the order of their ids everywhere, so the last `MAX_RECS` of each are the same
 * on every replica.
 */
const MAX_RECS = 300

/** the site of an op id (`site.counter.nonce`, see `CollabSession.nextId`; any other id is a site of its own) */
const siteOf = (id: string) => {
  const i = id.indexOf('.')
  return i > 0 ? id.slice(0, i) : id
}

/** what `apply` hands back besides the result: what the op carries as content, for the main thread to put in the op it shares */
export interface Carried {
  /** the format a paint-format op points at, as content (a style index is this workbook's alone) */
  style?: XfSpec
  /** the formats of the cells a paste writes, as content, by their index in the op's cells (see `SheetOp` paste) */
  styles?: Record<number, XfSpec>
  /** the range a filter was put on, cut to the cells the sheet had here (null: taken off; see `SheetOp` filter `exact`) */
  filter?: Range | null
  /** the formats the formulas of a set op take from the cells they read, as resolved here, by input (see `CellInput.fmt`) */
  fmts?: (string | undefined)[]
  /** what the operation a revert takes back had changed, as content (see `XOp` revert) */
  rec?: XRec
}

export class XlsxCollabWorker {
  private recs = new Map<number, Rec>()
  /** site → its records, in the order its ops were applied */
  private bySite = new Map<string, number[]>()
  /** op id → record of its latest application */
  private byOp = new Map<string, number>()
  private seq = 0

  constructor(
    private ed: XlsxEditor,
    private wb: XlsxWorkbook,
    private emit: (p: SheetProgress) => void,
  ) {}

  private index(path: string): number {
    const i = this.wb.sheets.findIndex((s) => s.path === path)
    if (i < 0) throw new SkipOp()
    return i
  }

  private async sheet(path: string): Promise<number> {
    const i = this.index(path)
    await this.wb.loadSheet(i, this.emit)
    return i
  }

  /** forgets the records of a sheet (null: all), whose cell keys / indexes changed under them */
  private dropSheet(i: number | null) {
    for (const [id, r] of this.recs) {
      if (i === null || r.ch?.sheet === i) this.forget(id, r)
    }
  }

  private forget(id: number, r: Rec) {
    // (no longer to be taken back: what it marked stays)
    if (r.marks) this.ed.markKeep(r.marks)
    r.marks = undefined
    this.recs.delete(id)
    if (this.byOp.get(r.op) === id) this.byOp.delete(r.op)
    const list = this.bySite.get(r.site)
    const at = list ? list.lastIndexOf(id) : -1
    if (list && at >= 0) list.splice(at, 1)
  }

  /** `kind`: a local op (or one replayed) may be taken back, a remote one never is (see `ApplyKind`) */
  async apply(op: XOp, kind: ApplyKind = 'local'): Promise<{ res: XlsxEditResult | null; rec: number | null; carried?: Carried }> {
    const styles = await this.ed.styleMark()
    // (before the op is marked: resolving reads, it marks nothing)
    const inputs = op.t === 'set' && op.cells.some((c) => c.fmt === undefined) ? await this.ed.resolveInputs(await this.sheet(op.sheet), op.cells, op.locale ? { locale: op.locale } : {}) : undefined
    const marks: MarkOwner | null = kind === 'remote' ? null : { touched: [] }
    await this.ed.markFor(marks)
    try {
      return await this.applyMarked(op, styles, marks, inputs)
    } finally {
      this.ed.markEnd()
    }
  }

  private async applyMarked(op: XOp, styles: Record<string, number>, marks: MarkOwner | null, inputs?: CellInput[]): Promise<{ res: XlsxEditResult | null; rec: number | null; carried?: Carried }> {
    // an op without a record is never taken back: what it marked stays
    const keep = () => marks && this.ed.markKeep(marks)
    // (a style index means this workbook's table: what goes to the others is the format as content)
    let carried: Carried | undefined =
      op.t === 'fmt' && op.patch.xf !== undefined && !op.patch.style
        ? { style: await this.ed.xfSpec(op.patch.xf) }
        : op.t === 'sheet' && op.op.op === 'paste' && !op.op.styles
          ? { styles: await this.pasteStyles(op.op.cells) }
          : inputs && inputs.some((c, i) => c !== (op as { cells: CellInput[] }).cells[i])
            ? { fmts: inputs.map((c) => c.fmt) }
            : undefined
    // Applied here as the others apply it: with its formats as content, adopted into this table (the local copy too,
    // and a replay: one path everywhere, so a format the table holds twice is the same entry on every replica)
    // an operation taken back: what it changed, from this copy's record of it, when the operation does not say it
    if (op.t === 'revert' && op.rec === undefined) {
      const ch = this.own(op.target)
      const rec = ch && (await this.ed.portable(ch))
      if (rec) carried = { rec }
    }
    const run: XOp =
      carried?.style && op.t === 'fmt'
        ? { ...op, patch: { ...op.patch, style: carried.style } }
        : carried?.styles && op.t === 'sheet' && op.op.op === 'paste'
          ? { ...op, op: { ...op.op, styles: carried.styles } }
          : carried?.fmts && op.t === 'set'
            ? { ...op, cells: inputs! }
            : carried?.rec && op.t === 'revert'
              ? { ...op, rec: carried.rec }
              : op
    // What the editor recorded before is not this operation's (edits made before the room was joined; an operation
    // that changes nothing records nothing): reverting it would undo those instead.
    this.ed.takeRecord()
    let res: XlsxEditResult | null
    try {
      res = await this.run(run)
    } catch (e) {
      keep()
      if (e instanceof SkipOp) return { res: null, rec: null }
      throw e
    }
    // a filter goes to the others with the range it was put on here: their sheets may reach further or less far now
    if (op.t === 'sheet' && op.op.op === 'filter' && !op.op.exact) {
      const f = this.wb.sheetsData.get(this.index(op.sheet))?.filter
      carried = { ...carried, filter: f ? { r0: f.r0, c0: f.c0, r1: f.r1, c1: f.c1 } : null }
    }
    const ch = this.ed.takeRecord()
    const after = await this.ed.styleMark()
    // only an op that grew the style table may shrink it back: styles derived later by others must stay
    const grew = Object.keys(after).some((k) => after[k] !== styles[k])
    if (op.t === 'book') {
      keep()
      this.dropSheet(null)
      return { res, rec: null, carried }
    }
    if (op.t === 'sheet' && STRUCTURAL.has(op.op.op)) {
      // formulas of every sheet were rewritten: older records would restore stale ones
      keep()
      this.dropSheet(null)
      return { res, rec: null, carried }
    }
    // nothing changed: nothing to revert
    if (!ch && !grew) {
      keep()
      return { res, rec: null, carried }
    }
    const id = ++this.seq
    const site = siteOf(op.id)
    this.recs.set(id, { ch, styles: grew ? styles : undefined, marks: marks ?? undefined, op: op.id, site })
    this.byOp.set(op.id, id)
    let list = this.bySite.get(site)
    if (!list) this.bySite.set(site, (list = []))
    list.push(id)
    // (twice the window is kept: what is dropped is far past the last `MAX_RECS`, which `revert` of an op reads)
    if (list.length > MAX_RECS * 2) {
      const old = list[0]
      this.forget(old, this.recs.get(old)!)
    }
    return { res, rec: id, carried }
  }

  private async run(op: XOp): Promise<XlsxEditResult | null> {
    const ed = this.ed
    switch (op.t) {
      // comments are set through the engine (main-thread adapter)
      case 'comment':
        return null
      case 'set':
        return ed.setCells(await this.sheet(op.sheet), op.cells, op.locale ? { locale: op.locale } : {})
      case 'fmt':
        return ed.format(await this.sheet(op.sheet), op.range, op.patch)
      case 'sheet':
        return ed.sheetOp(await this.sheet(op.sheet), op.op)
      case 'replace':
        return ed.replace(await this.sheet(op.sheet), op.query, op.by, op.opts, op.at)
      case 'book': {
        const o = op.op
        let b: BookOp
        if (o.op === 'add') b = { op: 'add', name: o.name, after: o.after ? this.index(o.after) : undefined }
        else if (o.op === 'rename') b = { op: 'rename', index: this.index(o.path), name: o.name }
        else if (o.op === 'delete') b = { op: 'delete', index: this.index(o.path) }
        else if (o.op === 'duplicate') b = { op: 'duplicate', index: this.index(o.path) }
        else b = { op: 'move', from: this.index(o.path), to: Math.max(0, Math.min(o.to, this.wb.sheets.length - 1)) }
        try {
          return await ed.bookOp(b)
        } catch {
          // e.g. a concurrent rename to the same name: skipped everywhere alike
          throw new SkipOp()
        }
      }
      case 'revert': {
        // What the operation changed, as the operation that takes it back says it: one path for every copy, the one
        // that made it too (its formats are entries of this table, found or added alike everywhere).
        if (op.rec === null) throw new SkipOp()
        if (op.rec !== undefined) {
          await this.sheet(op.rec.sheet)
          const said = await ed.adopted(op.rec)
          if (!said) throw new SkipOp()
          const res = ed.restoreRecord(said.ch, op.which)
          if (said.styles) res.styles = [...(res.styles ?? []), ...said.styles]
          return res
        }
        // (an operation from before that was sent: each copy's own record of it)
        const ch = this.own(op.target)
        if (!ch) throw new SkipOp()
        return ed.restoreRecord(ch, op.which)
      }
    }
  }

  /**
   * This copy's record of what op `target` changed. Past the last `MAX_RECS` records of its site the op is out of
   * reach of a shared undo, whether this replica still holds its record or not: all replicas decide alike (see
   * `MAX_RECS`).
   */
  private own(target: string): Change | undefined {
    const id = this.byOp.get(target)
    const r = id !== undefined ? this.recs.get(id) : undefined
    if (!r?.ch) return undefined
    const list = this.bySite.get(r.site)!
    return list.length - list.lastIndexOf(id!) > MAX_RECS ? undefined : r.ch
  }

  /** the formats of pasted cells as content, by the index they have here */
  private async pasteStyles(cells: ClipCell[][]): Promise<Record<number, XfSpec>> {
    const out: Record<number, XfSpec> = {}
    for (const row of cells) for (const c of row) if (c && Number.isInteger(c[2]) && !(c[2] in out)) out[c[2]] = await this.ed.xfSpec(c[2])
    return out
  }

  /** the fingerprint of the workbook as it is (see `xlsxDigest`) */
  digest(): Promise<string> {
    return xlsxDigest(this.ed)
  }

  /**
   * Ops the hub sequenced (by record): they are never taken back, what they marked is the workbook's for good. Their
   * records stay, for a shared undo to name them.
   */
  sequenced(ids: number[]) {
    for (const id of ids) {
      const r = this.recs.get(id)
      if (r?.marks) this.ed.markKeep(r.marks)
      if (r) r.marks = undefined
    }
  }

  /** exactly undoes an applied operation (rebase) */
  async revert(id: number): Promise<XlsxEditResult | null> {
    const r = this.recs.get(id)
    if (!r) return null
    const marks = r.marks
    r.marks = undefined
    this.forget(id, r)
    const res = this.ed.revertRecord(r.ch, marks)
    if (r.styles) await this.ed.styleTruncate(r.styles)
    return res
  }
}

class SkipOp extends Error {}

// ---------------------------------------------------------------- digest

/**
 * A 64-bit fingerprint of what two replicas must agree on: two independent 32-bit hashes (the CRC-32 of ZIP, and FNV-1a
 * with a final mix) of the same bytes, fed in chunks so that a large sheet is never built as one string.
 */
class Hasher {
  private buf = new Uint8Array(1 << 16)
  private n = 0
  private crc = 0
  private fnv = 0x811c9dc5
  private enc = new TextEncoder()
  private view = new DataView(new ArrayBuffer(8))

  private flush() {
    const chunk = this.buf.subarray(0, this.n)
    this.crc = crc32(chunk, this.crc)
    let h = this.fnv
    for (let i = 0; i < chunk.length; i++) h = Math.imul(h ^ chunk[i], 0x01000193)
    this.fnv = h
    this.n = 0
  }

  private byte(b: number) {
    if (this.n === this.buf.length) this.flush()
    this.buf[this.n++] = b
  }

  /** a marker that tells one kind of item from the next */
  tag(c: string) {
    this.byte(c.charCodeAt(0))
  }

  num(x: number) {
    this.view.setFloat64(0, x === 0 ? 0 : x)
    this.byte(0x23)
    for (let i = 0; i < 8; i++) this.byte(this.view.getUint8(i))
  }

  str(s: string) {
    this.byte(0x22)
    this.num(s.length)
    let at = 0
    while (at < s.length) {
      if (this.buf.length - this.n < 8) this.flush()
      const { read, written } = this.enc.encodeInto(at ? s.slice(at) : s, this.buf.subarray(this.n))
      this.n += written
      at += read
    }
  }

  /** any plain value, its object keys in order, so that two replicas that built an object in another order agree */
  json(x: unknown) {
    if (x === null || x === undefined) return this.tag('n')
    if (typeof x === 'number') return this.num(x)
    if (typeof x === 'string') return this.str(x)
    if (typeof x === 'boolean') return this.tag(x ? 't' : 'f')
    if (Array.isArray(x)) {
      this.tag('[')
      for (const v of x) this.json(v)
      return this.tag(']')
    }
    this.tag('{')
    for (const k of Object.keys(x as object).sort()) {
      const v = (x as Record<string, unknown>)[k]
      if (v === undefined) continue
      this.str(k)
      this.json(v)
    }
    this.tag('}')
  }

  hex(): string {
    this.flush()
    let h = this.fnv ^ (this.fnv >>> 15)
    h = Math.imul(h, 0x2c1b3c6d)
    h ^= h >>> 12
    h = Math.imul(h, 0x297a2d39)
    h ^= h >>> 15
    return (this.crc >>> 0).toString(16).padStart(8, '0') + (h >>> 0).toString(16).padStart(8, '0')
  }
}

/** the rectangles a rule covers, in one canonical form whichever way they were cut (a rule split in two pieces is the rule) */
function canonRanges(ranges: Range[]): [number, number, number, number][] {
  const rows = [...new Set(ranges.flatMap((g) => [g.r0, g.r1 + 1]))].sort((a, b) => a - b)
  const slabs: { r0: number; r1: number; cols: string; spans: [number, number][] }[] = []
  for (let i = 0; i + 1 < rows.length; i++) {
    const spans = ranges
      .filter((g) => g.r0 <= rows[i] && g.r1 >= rows[i + 1] - 1)
      .map((g): [number, number] => [g.c0, g.c1])
      .sort((a, b) => a[0] - b[0] || a[1] - b[1])
    const merged: [number, number][] = []
    for (const s of spans) {
      const last = merged[merged.length - 1]
      if (last && s[0] <= last[1] + 1) last[1] = Math.max(last[1], s[1])
      else merged.push([s[0], s[1]])
    }
    if (!merged.length) continue
    const cols = JSON.stringify(merged)
    const prev = slabs[slabs.length - 1]
    if (prev && prev.cols === cols && prev.r1 + 1 === rows[i]) prev.r1 = rows[i + 1] - 1
    else slabs.push({ r0: rows[i], r1: rows[i + 1] - 1, cols, spans: merged })
  }
  return slabs.flatMap((s) => s.spans.map((c): [number, number, number, number] => [s.r0, c[0], s.r1, c[1]]))
}

/**
 * A fingerprint of the workbook as the collaboration shares it: sheet names and order, the value of every cell, its
 * formula (a formula's value is computed here, a clock or a random number differs between replicas, so it is left
 * out) and its format as content (a style index means another format in another table), comments, merges, column
 * widths, row heights and hidden rows, panes, filters and data validations. Not the view (selection, scroll, zoom, the
 * rows measured to fit) nor how the file spells it (merges and columns listed in another order or cut in other pieces,
 * shared strings). Two replicas that took the same operations in the same order give the same string, and so does a
 * headless `compact` of them; one cell that differs gives another. 16 hex digits (64 bits): to find a fork, not to
 * authenticate anything.
 */
export async function xlsxDigest(ed: XlsxEditor): Promise<string> {
  const wb = ed.workbook
  const h = new Hasher()
  await Promise.all(wb.sheets.map((s) => wb.loadSheet(s.index, () => {})))
  await wb.settled()
  // the formats as content, by index (cached: a sheet uses few)
  const styleKey = new Map<number, [number, number]>()
  const styleOf = (i: number): [number, number] => {
    let k = styleKey.get(i)
    if (!k) {
      const x = wb.styles.xfs[i]
      const g = new Hasher()
      g.json(x ? { numFmt: x.numFmt, fontPt: x.fontPt, css: x.css, hAlign: x.hAlign, wrap: x.wrap, locked: x.locked } : null)
      const hex = g.hex()
      styleKey.set(i, (k = [parseInt(hex.slice(0, 8), 16), parseInt(hex.slice(8), 16)]))
    }
    return k
  }
  const plain = styleOf(0)
  h.tag('B')
  h.num(wb.sheets.length)
  for (const s of wb.sheets) {
    const d = wb.sheetsData.get(s.index)!
    expandShared(d)
    h.tag('S')
    h.str(s.name)
    h.str(s.path)
    h.tag(s.hidden ? 'h' : 'v')
    // ---- cells
    const cells = (r: number, row: unknown[] | undefined) => {
      if (!row) return
      for (let k = 0; k < row.length; k += 4) {
        const c = row[k] as number
        const key = r * MAX_COL + c
        const f = d.formulas.get(key)
        const t = row[k + 1] as number
        const st = styleOf(row[k + 3] as number)
        const empty = t === T_EMPTY || row[k + 2] === ''
        // (a value a dynamic array formula spilled is not the cell's own)
        if (f === undefined && d.dynamic.size && wb.calc.spilledAt(s.index, key)) continue
        if (f === undefined && empty && st[0] === plain[0] && st[1] === plain[1]) continue
        h.tag('c')
        h.num(r)
        h.num(c)
        h.num(st[0])
        h.num(st[1])
        if (f !== undefined) {
          h.tag('=')
          h.str(f)
          h.tag(d.dynamic.has(key) ? 'd' : 's')
        } else if (empty) h.tag('e')
        else {
          const v = row[k + 2]
          // (a shared string by its text: its number means something in this workbook only)
          h.num(t === T_SST ? T_STR : t)
          if (t === T_SST) h.str(wb.sst[v as number] ?? '')
          else if (typeof v === 'number') h.num(v)
          else h.str(String(v))
        }
      }
    }
    if (d.pages) {
      const size = d.pages.size
      for (let r = 0; r <= d.maxRow; r += size) {
        await wb.ensure(d, r, Math.min(r + size - 1, d.maxRow))
        for (let i = r; i < Math.min(r + size, d.maxRow + 1); i++) cells(i, d.rows[i])
      }
    } else for (let r = 0; r < d.rows.length; r++) cells(r, d.rows[r])
    // ---- layout
    h.tag('M')
    for (const m of d.merges.map((x) => [x.r0, x.c0, x.r1, x.c1]).sort((a, b) => a[0] - b[0] || a[1] - b[1] || a[2] - b[2] || a[3] - b[3])) h.json(m)
    h.tag('C')
    for (const c of canonCols(d.colInfo)) h.json([c.min, c.max, c.p])
    h.tag('R')
    for (const r of [...d.rowAttrs.keys()].sort((a, b) => a - b)) {
      const a = d.rowAttrs.get(r)!
      // (a row that says nothing is no row)
      if (rowKey(a) === rowKey({})) continue
      h.num(r)
      h.json([a.ht, a.auto, a.hidden, a.x])
    }
    h.tag('P')
    h.json([d.frozen.rows, d.frozen.cols, d.gridLines])
    h.tag('F')
    // (a criterion kept as the file has it is named by its place in the file this copy opened: that it is there is
    // what the copies agree on)
    h.json(d.filter ? [d.filter, [...d.filterCols].sort((a, b) => a[0] - b[0]).map(([c, f]) => [c, 'kept' in f ? { kept: true, ...(f.bare ? { bare: true } : {}) } : f])] : null)
    h.tag('V')
    // a rule is its attributes and formulas, on the cells it covers (rules with the same, one rule)
    const rules = new Map<string, Range[]>()
    for (const v of d.validations) {
      const key = JSON.stringify([stableObj(v.a), v.f1, v.f2])
      rules.set(key, [...(rules.get(key) ?? []), ...v.ranges])
    }
    for (const [key, ranges] of [...rules].sort((a, b) => (a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0))) {
      h.str(key)
      h.json(canonRanges(ranges))
    }
  }
  h.tag('K')
  // the comments the file holds: threads on a cell of a sheet there is, and their replies (a reply whose thread is
  // gone, a thread on no cell are never written nor shown: a copy that opened a saved file has none)
  const all = wb.comments.list()
  const paths = new Set(wb.sheets.map((s) => s.path))
  const roots = new Set(all.filter((c) => !c.parent && c.at && 'sheet' in c.at && paths.has(c.at.sheet)).map((c) => c.id))
  for (const c of all.filter((c) => roots.has(c.parent ?? c.id)).sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0))) h.json(c)
  return h.hex()
}

const stableObj = (x: Record<string, string>) => Object.entries(x).sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
