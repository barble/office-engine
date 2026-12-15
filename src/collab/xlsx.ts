/**
 * XLSX collaboration (main thread): turns the view's worker calls into shared operations.
 * Cell edits, formatting, layout, fill / sort / replace are applied optimistically; inserting /
 * deleting rows or columns and sheet-list changes wait for the hub's order. Undo / redo only
 * touch the local user's own operations (shared as `revert` operations).
 */
import type { DocumentClient } from '../core/worker/client'
import type { Methods } from '../core/worker/protocol'
import type { BookOp, Range, SetOptions, SheetOp, WorkbookMeta } from '../core/xlsx/types'
import { inputLocale } from '../core/number-input'
import { onLocal, setLocalHistory } from './hosts'
import type { Adapter, ApplyResult } from './session'
import { conflictsX, isStructural, shiftInsert, shiftSpan, STRUCTURAL, transformX, type PBookOp, type XOp } from './xlsx-ops'
import { applyComment, revertComment, type CommentOp } from './comments'

// (`xlsx.import` is captured to be refused: see `intercept`)
const CAPTURED = new Set<keyof Methods>(['comments.set', 'xlsx.set', 'xlsx.format', 'xlsx.sheetOp', 'xlsx.replace', 'xlsx.bookOp', 'xlsx.undo', 'xlsx.redo', 'xlsx.import'])

/**
 * An undo step of rows / columns inserted: deleting them (`undo`), inserting them again (`redo`). It names rows by
 * their numbers, so later rows / columns inserted or deleted move them (see `shiftEntry`).
 */
interface Inverse {
  kind: 'inverse'
  sheet: string
  undo: SheetOp
  redo: SheetOp
  /** the ops that made, undid or redid it (applying one of them is not a later change to its rows) */
  ids: string[]
  /** the rows are in the sheet now (the insert was applied, and not undone since) */
  live: boolean
}

type UndoEntry = { kind: 'op'; id: string } | Inverse

/**
 * `e` after rows / columns were inserted (n > 0) or deleted (n < 0) at `at` on `axis` of `sheet`: where its rows are
 * now. False when it can no longer be undone: the rows it inserted were deleted, or others went in among them.
 */
function shiftEntry(e: Inverse, sheet: string, axis: 'row' | 'col', at: number, n: number): boolean {
  const u = e.undo as { op: string; at: number; n: number }
  if (e.sheet !== sheet || u.op.endsWith('Rows') !== (axis === 'row')) return true
  let to = u.at
  let count = u.n
  if (e.live) {
    // its rows [u.at, u.at + u.n): others inserted among them, they would be deleted with them; deleted, fewer are left
    if (n > 0 && at > u.at && at < u.at + u.n) return false
    const s = shiftSpan(u.at, u.at + u.n - 1, at, n)
    if (!s) return false
    ;[to, count] = [s[0], s[1] - s[0] + 1]
  } else to = shiftInsert(u.at, at, n)
  if (to === u.at && count === u.n) return true
  e.undo = { ...e.undo, at: to, n: count } as SheetOp
  e.redo = { ...e.redo, at: to, n: count } as SheetOp
  return true
}

export interface XlsxPresence {
  k: 'xlsx'
  /** sheet part path */
  sheet: string
  /** selected range and active cell */
  range: Range
  ar: number
  ac: number
}

/** what XlsxView publishes about the local selection */
export interface XlsxLocalSel {
  sheet: number
  range: Range
  ar: number
  ac: number
}

export class XlsxCollab implements Adapter<XOp> {
  submit?: (op: XOp) => Promise<unknown>
  nextId?: () => string
  onPresence?: (p: XlsxPresence) => void
  private undoStack: UndoEntry[] = []
  private redoStack: UndoEntry[] = []
  /** operations made here that changed nothing */
  private idle = new WeakSet<XOp>()
  private offLocal: () => void

  constructor(private client: DocumentClient) {
    this.publishHistory()
    this.offLocal = onLocal(client, (d) => {
      const s = d as XlsxLocalSel
      const sheet = this.path(s.sheet)
      if (sheet) this.onPresence?.({ k: 'xlsx', sheet, range: s.range, ar: s.ar, ac: s.ac })
    })
  }

  dispose() {
    this.offLocal()
    setLocalHistory(this.client)
  }

  private publishHistory() {
    setLocalHistory(this.client, { undo: this.undoStack.length, redo: this.redoStack.length })
  }

  private get meta() {
    return this.client.info.xlsx as WorkbookMeta
  }

  private path(i: number): string {
    return this.meta.sheets[i]?.path ?? ''
  }

  private id() {
    return this.nextId!()
  }

  captures(method: keyof Methods): boolean {
    return CAPTURED.has(method)
  }

  intercept(method: keyof Methods, args: unknown[]): Promise<unknown> | undefined {
    if (!this.submit) return undefined
    const a = args as never[]
    switch (method) {
      // Not shared as it is: the worker streams the text into a new sheet, and what the others would receive is no
      // list of cell edits. Added as it was (a sheet added, its cells set: what `XlsxView` does in a room) every replica
      // ends the same, where an import that ran here alone would fork the document without anyone noticing.
      case 'xlsx.import':
        return Promise.reject(new Error('xlsx.import is not available in a shared session: add a sheet (xlsx.bookOp) and set its cells (xlsx.set), which the others receive'))
      case 'comments.set':
        return this.submit({ t: 'comment', id: this.id(), cid: a[0], c: a[1] as CommentOp['c'] })
      case 'xlsx.set': {
        // (the locale goes with the op: each replica, and a server replaying the log, reads the numbers as typed)
        const locale = inputLocale((a[2] as SetOptions | undefined)?.locale)
        return this.local({ t: 'set', id: this.id(), sheet: this.path(a[0]), cells: a[1], ...(locale ? { locale } : {}), ...((a[2] as SetOptions | undefined)?.validate ? { validate: true } : {}) })
      }
      case 'xlsx.format':
        return this.local({ t: 'fmt', id: this.id(), sheet: this.path(a[0]), range: a[1], patch: a[2] })
      case 'xlsx.sheetOp': {
        const o = a[1] as SheetOp
        // (rows / columns moving: the name the sheet goes by here, for the formulas others type meanwhile)
        const name = STRUCTURAL.has(o.op) ? this.meta.sheets[a[0]]?.name : undefined
        return this.local({ t: 'sheet', id: this.id(), sheet: this.path(a[0]), op: o, ...(name !== undefined ? { name } : {}) })
      }
      case 'xlsx.replace':
        return this.local({ t: 'replace', id: this.id(), sheet: this.path(a[0]), query: a[1], by: a[2], opts: a[3], at: a[4] })
      case 'xlsx.bookOp':
        return this.local({ t: 'book', id: this.id(), op: this.pbook(a[0]) })
      case 'xlsx.undo':
        return this.history(this.undoStack, this.redoStack, 'prev')
      case 'xlsx.redo':
        return this.history(this.redoStack, this.undoStack, 'next')
    }
    return undefined
  }

  private pbook(b: BookOp): PBookOp {
    switch (b.op) {
      case 'add':
        return { op: 'add', name: b.name, after: b.after !== undefined ? this.path(b.after) : undefined }
      case 'rename':
        return { op: 'rename', path: this.path(b.index), name: b.name, was: this.meta.sheets[b.index]?.name }
      case 'delete':
        return { op: 'delete', path: this.path(b.index) }
      case 'move':
        return { op: 'move', path: this.path(b.from), to: b.to }
      case 'duplicate':
        return { op: 'duplicate', path: this.path(b.index) }
    }
  }

  private local(op: XOp): Promise<unknown> {
    let entry: UndoEntry | undefined
    if (op.t === 'sheet' && (op.op.op === 'insertRows' || op.op.op === 'insertCols')) {
      const del: SheetOp = { op: op.op.op === 'insertRows' ? 'deleteRows' : 'deleteCols', at: op.op.at, n: op.op.n }
      entry = { kind: 'inverse', sheet: op.sheet, undo: del, redo: op.op, ids: [op.id], live: false }
    } else if (!isStructural(op)) entry = { kind: 'op', id: op.id }
    if (entry) this.undoStack.push(entry)
    if (this.undoStack.length > 200) this.undoStack.shift()
    const redo = this.redoStack
    const cleared: UndoEntry[] = (this.redoStack = [])
    this.publishHistory()
    // refused here (a value its cell's list does not take, a sort over merged cells), or without effect (a list taken
    // away where there is none): nothing to undo, and what could be redone still can
    const nothing = () => {
      if (entry && this.undoStack.includes(entry)) this.undoStack.splice(this.undoStack.indexOf(entry), 1)
      if (this.redoStack === cleared && !cleared.length) this.redoStack = redo
      this.publishHistory()
    }
    return this.submit!(op).then(
      (r) => {
        if (this.idle.delete(op)) nothing()
        return r
      },
      (e) => {
        nothing()
        throw e
      },
    )
  }

  private history(from: UndoEntry[], to: UndoEntry[], which: 'prev' | 'next'): Promise<unknown> {
    const e = from.pop()
    if (!e) return Promise.resolve(null)
    to.push(e)
    this.publishHistory()
    if (e.kind === 'op') return this.submit!({ t: 'revert', id: this.id(), target: e.id, which })
    const id = this.id()
    e.ids.push(id)
    return this.submit!({ t: 'sheet', id, sheet: e.sheet, op: which === 'prev' ? e.undo : e.redo })
  }

  // ---------------------------------------------------------------- adapter

  transform(op: XOp, prior: XOp): XOp | null {
    return transformX(op, prior)
  }

  conflicts(pending: XOp[], remote: XOp[]): boolean {
    return conflictsX(pending, remote)
  }

  pessimistic(op: XOp): boolean {
    return isStructural(op)
  }

  async apply(op: XOp, kind: 'local' | 'replay' | 'remote'): Promise<ApplyResult> {
    if (op.t === 'comment') return applyComment(this.client, op)
    if (kind === 'local' && op.t === 'set' && op.validate) {
      delete op.validate
      // what is typed here where a list says which values a cell takes: refused before it is shared (what the room
      // sends was let through where it was typed)
      const sheet = this.meta.sheets.findIndex((s) => s.path === op.sheet)
      const no = sheet < 0 ? null : await this.client.direct('xlsx.refused', sheet, op.cells, op.locale ? { locale: op.locale } : undefined)
      if (no) throw new Error(no.title ? `${no.title}: ${no.message}` : no.message)
    }
    const { res, rec, carried } = await this.client.direct('collab.xlsx.apply', op, kind)
    if (kind === 'local' && rec === null && !isStructural(op)) this.idle.add(op)
    // a paint format goes to the room as the format itself (a style index is this workbook's table, which a collaborator's differs from)
    if (kind === 'local' && op.t === 'fmt' && carried?.style && !op.patch.style) op.patch = { ...op.patch, style: carried.style }
    // a filter with the range it was put on here (cut to the cells this sheet has: the others' may reach further now)
    if (kind === 'local' && op.t === 'sheet' && op.op.op === 'filter' && !op.op.exact && carried && 'filter' in carried) op.op = { op: 'filter', range: carried.filter ?? null, exact: true }
    // a formula typed with the format it took here from the cells it reads (they may have other formats elsewhere by then)
    if (kind === 'local' && op.t === 'set' && carried?.fmts) op.cells = op.cells.map((c, i) => (carried.fmts![i] === undefined || c.fmt !== undefined ? c : { ...c, fmt: carried.fmts![i] }))
    // and pasted cells with their formats as content
    if (kind === 'local' && op.t === 'sheet' && op.op.op === 'paste' && carried?.styles && !op.op.styles) op.op = { ...op.op, styles: carried.styles }
    // an operation taken back goes to the room with what it had changed: a copy that joined since holds no record of it
    // (null: this copy holds no record of it, nothing is taken back anywhere)
    if (kind === 'local' && op.t === 'revert' && op.rec === undefined) op.rec = carried?.rec ?? null
    // a sort goes to the room with the order it made here: the same rows move for everyone (see `transformX`)
    if (kind === 'local' && op.t === 'sheet' && op.op.op === 'sort' && !op.op.order && res?.sorted) op.op = { ...op.op, order: res.sorted }
    // the values of a filter column, with the rows they hid here: the same rows hide for everyone
    if (kind === 'local' && op.t === 'sheet' && op.op.op === 'filterBy' && !op.op.hidden && res?.filtered) op.op = { ...op.op, hidden: res.filtered }
    // the view follows a collaborator's rows / columns with its selection and the cell being typed in
    let seen = res
    if (kind === 'remote' && res && op.t === 'sheet' && STRUCTURAL.has(op.op.op)) {
      const o = op.op as { op: string; at: number; n: number }
      seen = { ...res, moved: { axis: o.op.endsWith('Rows') ? 'row' : 'col', at: o.at, n: o.op.startsWith('insert') ? o.n : -o.n } }
    } else if (kind !== 'remote' && res?.sorted) seen = { ...res, sorted: undefined }
    if (isStructural(op)) {
      // The worker dropped its records: older entries can't be reverted any more. The rows an insert made can be
      // deleted again, wherever later inserts and deletes (made here or by others) have put them.
      const s = op.t === 'sheet' ? (op.op as { op: string; at: number; n: number }) : undefined
      const [opSheet, opId, book] = [op.t === 'sheet' ? op.sheet : '', op.id, op.t === 'book' ? op.op : undefined]
      const keep = (e: UndoEntry): boolean => {
        if (e.kind !== 'inverse') return false
        if (book) return !(book.op === 'delete' && book.path === e.sheet)
        if (e.ids.includes(opId)) {
          e.live = s!.op.startsWith('insert')
          return true
        }
        // (an entry whose op is not applied yet moves with rows others insert or delete, as that op does: only when they are sequenced before it)
        if (!e.live && kind !== 'remote') return true
        return shiftEntry(e, opSheet, s!.op.endsWith('Rows') ? 'row' : 'col', s!.at, s!.op.startsWith('insert') ? s!.n : -s!.n)
      }
      this.undoStack = this.undoStack.filter(keep)
      this.redoStack = this.redoStack.filter(keep)
      this.publishHistory()
    }
    if (kind !== 'local' && seen) this.client.notify('collab:xlsx', seen)
    return { result: res, undo: rec }
  }

  /** the workbook's fingerprint, for the divergence check (see `Adapter.digest`) */
  async digest(): Promise<string | undefined> {
    return (await this.client.direct('collab.digest')) ?? undefined
  }

  async sequenced(undo: unknown[]) {
    const recs = undo.filter((u): u is number => typeof u === 'number')
    if (recs.length) await this.client.direct('collab.xlsx.sequenced', recs)
  }

  async revert(undo: unknown) {
    const cm = revertComment(this.client, undo)
    if (cm) return cm
    if (typeof undo !== 'number') return
    const res = await this.client.direct('collab.xlsx.revert', undo)
    if (res) this.client.notify('collab:xlsx', res)
  }
}

