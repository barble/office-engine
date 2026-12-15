/**
 * PPTX collaboration (main thread). Text and shape edits are applied optimistically (last writer
 * wins per shape); slide list changes wait for the hub's order. Undo / redo restore the slide
 * touched by the local user's own operation.
 */
import type { PresentationMeta, ShapeOp, SlideOp } from '../core/pptx/types'
import type { DocumentClient } from '../core/worker/client'
import type { Methods } from '../core/worker/protocol'
import { getHost, onLocal } from './hosts'
import { conflictsP, newShapeId, transformP, type POp, type PSlideOp } from './pptx-ops'
import type { PptxCollabResult } from './pptx-worker'
import type { Adapter, ApplyResult } from './session'
import { applyComment, revertComment, type CommentOp } from './comments'

const CAPTURED = new Set<keyof Methods>(['pptx.setText', 'pptx.shapes', 'pptx.slides', 'pptx.image', 'pptx.undo', 'pptx.history'])

export interface PptxPresence {
  k: 'pptx'
  /** slide part path */
  slide: string
  /** selected element id */
  top?: number
}

/** what PptxView publishes about the local selection */
export interface PptxLocalSel {
  slide: number
  top?: number
}

/** PptxView registers this so remote slide-list changes can close its text editing first */
export interface PptxHost {
  endEditing(): void
  /** writes the text being typed (with the slide indexes as they are now); the text stays in editing */
  flushText?(): Promise<void>
}

export class PptxCollab implements Adapter<POp> {
  submit?: (op: POp) => Promise<unknown>
  nextId?: () => string
  onPresence?: (p: PptxPresence) => void
  private undoStack: string[] = []
  private redoStack: string[] = []
  /** this client's image relationships (slide path + id: an id names a relationship of one slide) → image key and part */
  private ridKey = new Map<string, { key: string; media?: string }>()
  private offLocal: () => void

  constructor(private client: DocumentClient) {
    this.offLocal = onLocal(client, (d) => {
      const s = d as PptxLocalSel
      const slide = this.path(s.slide)
      if (slide) this.onPresence?.({ k: 'pptx', slide, top: s.top })
    })
  }

  dispose() {
    this.offLocal()
  }

  private get meta() {
    return this.client.info.pptx as PresentationMeta
  }

  private path(i: number): string {
    return this.meta.slides[i]?.path ?? ''
  }

  private id() {
    return this.nextId!()
  }

  captures(method: keyof Methods): boolean {
    return method === 'comments.set' || CAPTURED.has(method)
  }

  intercept(method: keyof Methods, args: unknown[]): Promise<unknown> | undefined {
    if (!this.submit) return undefined
    const a = args as never[]
    switch (method) {
      case 'comments.set':
        return this.submit({ t: 'comment', id: this.id(), cid: a[0], c: a[1] as CommentOp['c'] })
      case 'pptx.setText':
        return this.local({ t: 'text', id: this.id(), slide: this.path(a[0]), sid: a[1], paras: a[2], cell: a[3] }).then((r) => (r as PptxCollabResult).model)
      case 'pptx.shapes': {
        // a new shape's id is chosen here, once: later edits of it (same burst, before the hub's order is known) name it
        const slide = this.path(a[0])
        const ops = (a[1] as ShapeOp[]).map((o) => {
          const k = o.op === 'insert' && o.rid ? this.ridKey.get(`${slide}\n${o.rid}`) : undefined
          const x = o.op === 'insert' && k ? { ...o, rid: undefined, key: k.key, ...(k.media ? { media: k.media } : {}) } : o
          return x.op === 'insert' || x.op === 'duplicate' ? { ...x, id: newShapeId() } : x
        })
        return this.local({ t: 'shapes', id: this.id(), slide, ops }).then((r) => (r as PptxCollabResult).model)
      }
      case 'pptx.image': {
        const key = `${this.id()}`
        const bytes = new Uint8Array((a[1] as ArrayBuffer).slice(0))
        const slide = this.path(a[0])
        return this.submit({ t: 'image', id: key, key, slide, bytes, ext: a[2] }).then((r) => {
          const { rid, media } = r as PptxCollabResult
          if (rid) this.ridKey.set(`${slide}\n${rid}`, { key, media })
          return rid
        })
      }
      case 'pptx.slides':
        return this.submit({ t: 'slides', id: this.id(), op: this.pslide(a[0]) }).then((r) => (r as PptxCollabResult | null)?.meta ?? this.meta)
      case 'pptx.undo':
        return this.history(a[0] ? this.redoStack : this.undoStack, a[0] ? this.undoStack : this.redoStack, a[0] ? 'next' : 'prev')
      // (in a room the edits to take back are this participant's own, kept here)
      case 'pptx.history':
        return Promise.resolve({ undo: this.undoStack.length, redo: this.redoStack.length })
    }
    return undefined
  }

  private pslide(o: SlideOp): PSlideOp {
    switch (o.op) {
      case 'add':
        return { op: 'add', after: o.after >= 0 ? this.path(o.after) || null : null, layout: o.layout }
      case 'duplicate':
        return { op: 'duplicate', path: this.path(o.index) }
      case 'delete':
        return { op: 'delete', path: this.path(o.index) }
      case 'move':
        return { op: 'move', path: this.path(o.from), to: o.to }
      case 'hide':
        return { op: 'hide', path: this.path(o.index), hidden: o.hidden }
    }
  }

  private local(op: POp): Promise<unknown> {
    this.undoStack.push(op.id)
    if (this.undoStack.length > 200) this.undoStack.shift()
    this.redoStack = []
    return this.submit!(op)
  }

  private async history(from: string[], to: string[], which: 'prev' | 'next') {
    const target = from.pop()
    if (!target) return null
    to.push(target)
    const r = (await this.submit!({ t: 'revert', id: this.id(), target, which })) as PptxCollabResult
    return r.model && r.slide !== undefined ? { index: r.slide, model: r.model } : null
  }

  // ---------------------------------------------------------------- adapter

  transform(op: POp, prior: POp): POp | null {
    return transformP(op, prior)
  }

  conflicts(pending: POp[], remote: POp[]): boolean {
    return conflictsP(pending, remote)
  }

  pessimistic(op: POp): boolean {
    return op.t === 'slides'
  }

  async prepare(ops: POp[]) {
    // slide indexes are about to move: the text being typed is written with the current ones first, also what waits
    // behind an edit on its way. The text stays in editing: the view moves it with its slide (`collab:pptx`).
    if (!ops.some((o) => o.t === 'slides')) return
    const host = getHost<PptxHost>(this.client, 'pptx')
    if (host?.flushText) await host.flushText()
    else host?.endEditing()
  }

  async apply(op: POp, kind: 'local' | 'replay' | 'remote'): Promise<ApplyResult> {
    if (op.t === 'comment') {
      // a thread on a slide that is gone, a reply to a thread that is gone (a slide's deletion takes its comments): not
      // brought back, the same on every replica whichever of the two it applied first
      const c = op.c
      if (c?.at && 'slide' in c.at && !this.meta.slides.some((s) => s.path === (c.at as { slide: string }).slide)) return {}
      if (c?.parent && !(await this.client.direct('comments.list')).some((x) => x.id === c.parent)) return {}
      return applyComment(this.client, op)
    }
    const { res, rec, carried } = await this.client.direct('collab.pptx.apply', op)
    // What goes to the room is what the operation did here, as content: the paragraphs a text edit wrote (its
    // references mean something in this copy only), what an operation taken back had changed (the others may hold no
    // record of it)
    // An edit that did nothing here (its shape is gone, this copy holds no record of the operation to take back) says
    // so, and does nothing anywhere: applied by the others from what they hold, it would be applied by some of them.
    if (kind === 'local' && op.t === 'text' && !op.xml) {
      op.xml = carried?.xml ?? []
      delete op.paras
    }
    if (kind === 'local' && op.t === 'revert' && op.rec === undefined) op.rec = carried?.rec ?? null
    if (op.t === 'slides') {
      this.undoStack = []
      this.redoStack = []
      if (res.meta) Object.assign(this.meta, res.meta)
    }
    if (kind !== 'local') this.client.notify('collab:pptx', res)
    return { result: res, undo: rec }
  }

  /** the presentation's fingerprint, for the divergence check (see `Adapter.digest`) */
  async digest(): Promise<string | undefined> {
    return (await this.client.direct('collab.digest')) ?? undefined
  }

  async revert(undo: unknown) {
    const cm = revertComment(this.client, undo)
    if (cm) return cm
    if (typeof undo !== 'number') return
    this.client.notify('collab:pptx', await this.client.direct('collab.pptx.revert', undo))
  }
}
