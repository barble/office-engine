/**
 * Worker side of PPTX collaboration: each operation is recorded as what it changed on its slide (the shapes it touched,
 * their order, the background, the run maps of the texts), for an exact rollback (rebase) and for shared undo.
 */
import { addImagePart, idOf, shapeOps, slideImageRel, slideOp, spTreeOf } from '../core/pptx/edit'
import type { PptxPresentation } from '../core/pptx/parser'
import type { PresentationMeta, ShapeOp, SlideModel, SlideOp } from '../core/pptx/types'
import { relOfType } from '../core/opc'
import { COMMENT_EXT_RE, isCommentRel } from '../core/pptx/comments'
import { crc32 } from '../core/zipwrite'
import { isNode, kidOf, local, parseRaw, rootEl, serialize, type RChild, type RNode } from '../core/raw'
import type { POp } from './pptx-ops'

type Gen = [string, unknown][]

/** a slide taken apart into what operations change one by one */
interface Frame {
  /** the shapes of the shape tree by key (their id), as XML */
  shapes: Map<string, string>
  /** the keys in drawing order */
  order: string[]
  /** `p:bg` as XML (null: the slide has none) */
  bg: string | null
}

interface Capture {
  frame: Frame
  gen: Gen
}

interface Pair<T> {
  before: T
  after: T
}

/**
 * What one operation changed, and nothing else: so undoing it (or rolling it back during a rebase) touches only that,
 * and leaves what others changed in the same slide meanwhile as they left it.
 */
interface Rec {
  id: number
  path: string
  op: string
  /** shapes whose XML changed, appeared (before: null) or went (after: null) */
  shapes: Map<string, Pair<string | null>>
  /** the drawing order, when the operation changed it (an insert, a delete, a reorder) */
  order?: Pair<string[]>
  bg?: Pair<string | null>
  /** the run maps of the texts it edited; `top`: the shape they belong to (they follow what happens to its XML) */
  gen: Map<string, Pair<unknown> & { top?: string }>
}

export interface PptxCollabResult {
  /** slide index + its new model */
  slide?: number
  model?: SlideModel
  /** slide list changed */
  meta?: PresentationMeta
  /** image relationship id (image ops) */
  rid?: string
}

/**
 * Records kept per site (the author of an operation, from its id): what a participant can still take back is bounded
 * by their own undo history (200 steps), so only their last `MAX_RECS` operations are looked up (and twice as many are
 * kept, for a rollback during a rebase). The bound is on each site's own operations, counted by the counter in the
 * operation's id: the same set on every replica, whatever order the operations were applied in (the order
 * differs: a local operation is applied before the hub places it among the others). A bound on all of them in the order
 * they were applied let a replica forget an operation another still had, and undo it there alone.
 */
export const MAX_RECS = 300

/** the site and counter of an operation id (`site.counter.random`, see `Session.nextId`) */
function idParts(id: string): { site: string; n: number } | null {
  const m = /^([^.]+)\.(\d+)\./.exec(id)
  return m ? { site: m[1], n: Number(m[2]) } : null
}

/** the shapes of a slide shape tree: the top level of `p:spTree` that has an id; key = the id (a repeated one gets a suffix) */
function frameOf(xml: string): Frame {
  const nodes = parseRaw(xml)
  const shapes = new Map<string, string>()
  const order: string[] = []
  const tree = spTreeOf(nodes)
  for (const c of tree.c) {
    if (!isNode(c)) continue
    const id = idOf(c)
    if (id === undefined) continue
    let key = String(id)
    for (let k = 2; shapes.has(key); k++) key = `${id}~${k}`
    shapes.set(key, serialize(c))
    order.push(key)
  }
  const bg = kidOf(kidOf(rootEl(nodes), 'cSld'), 'bg')
  return { shapes, order, bg: bg ? serialize(bg) : null }
}

const sameList = (a: string[], b: string[]) => a.length === b.length && a.every((x, i) => x === b[i])

/** `Rec` of what changed from `a` to `b` (the slide) */
function diffFrames(a: Capture, b: Capture, base: Pick<Rec, 'id' | 'path' | 'op'>): Rec {
  const rec: Rec = { ...base, shapes: new Map(), gen: new Map() }
  for (const k of new Set([...a.frame.shapes.keys(), ...b.frame.shapes.keys()])) {
    const x = a.frame.shapes.get(k) ?? null
    const y = b.frame.shapes.get(k) ?? null
    if (x !== y) rec.shapes.set(k, { before: x, after: y })
  }
  if (!sameList(a.frame.order, b.frame.order)) rec.order = { before: a.frame.order, after: b.frame.order }
  if (a.frame.bg !== b.frame.bg) rec.bg = { before: a.frame.bg, after: b.frame.bg }
  const ga = new Map(a.gen)
  const gb = new Map(b.gen)
  const top = rec.shapes.size === 1 ? [...rec.shapes.keys()][0] : undefined
  for (const k of new Set([...ga.keys(), ...gb.keys()])) {
    if (JSON.stringify(ga.get(k)) !== JSON.stringify(gb.get(k))) rec.gen.set(k, { before: ga.get(k), after: gb.get(k), top })
  }
  return rec
}

export class PptxCollabWorker {
  /** by the id handed out for a rollback */
  private recs = new Map<number, Rec>()
  private byOp = new Map<string, Rec>()
  /** the records of each site, in the order of the counters in their operations' ids */
  private sites = new Map<string, { n: number; rec: Rec }[]>()
  private seq = 0
  /**
   * image key → its media part. Not a relationship id: that names a relationship of one slide, and a picture inserted
   * on a slide refers to its image through a relationship of that slide (looked up, or made, when it is inserted).
   */
  private images = new Map<string, string>()

  constructor(
    private pres: PptxPresentation,
    private maxRecs = MAX_RECS,
  ) {}

  /** text templates of every slide, taken in the shared state (before any op / right after slide-list changes) */
  private async originals() {
    for (const s of this.pres.meta.slides) await this.pres.keepOriginal(s.path)
  }

  private ready?: Promise<void>

  private index(path: string): number {
    return this.pres.meta.slides.findIndex((s) => s.path === path)
  }

  private get genMaps(): Map<string, unknown> {
    return (this.pres as unknown as { genMaps: Map<string, unknown> }).genMaps
  }

  private async capture(path: string): Promise<Capture> {
    return { frame: frameOf(await this.pres.pkg.text(path)), gen: [...this.genMaps].filter(([k]) => k.startsWith(path + '#')) }
  }

  /**
   * Puts the slide back to the `to` side of `rec` (`before`: undo / rollback, `after`: redo), what it changed and only
   * that. Something that is not as the operation left it (`from` side), because someone else changed it since, is left
   * as it is: a shape someone moved is not put back where it was, the rest of this operation still is. During a
   * rebase everything after the operation is rolled back first, so everything is as it left it.
   */
  private async restore(rec: Rec, to: 'before' | 'after') {
    const from = to === 'before' ? 'after' : 'before'
    const pres = this.pres
    const nodes = parseRaw(await pres.pkg.text(rec.path))
    const tree = spTreeOf(nodes)
    const keyed = () => {
      const m = new Map<string, number>()
      const seen = new Map<string, number>()
      tree.c.forEach((c, i) => {
        const id = isNode(c) ? idOf(c) : undefined
        if (id === undefined) return
        const n = (seen.get(String(id)) ?? 0) + 1
        seen.set(String(id), n)
        m.set(n === 1 ? String(id) : `${id}~${n}`, i)
      })
      return m
    }
    const at = keyed()
    const current = (k: string) => (at.has(k) ? serialize(tree.c[at.get(k)!]) : null)
    const curOrder = [...at.keys()]
    const done = new Set<string>()
    const added = new Map<string, RNode>()
    const gone = new Set<number>()
    for (const [k, s] of rec.shapes) {
      if (current(k) !== s[from]) continue
      done.add(k)
      const i = at.get(k)
      if (s[to] === null) {
        if (i !== undefined) gone.add(i)
      } else if (i !== undefined) tree.c[i] = parseRaw(s[to]!)[0] as RNode
      else added.set(k, parseRaw(s[to]!)[0] as RNode)
    }
    if (gone.size) tree.c = tree.c.filter((_, i) => !gone.has(i))
    // the shapes that are there now, in their order, then what comes back, then the order the operation had when it is
    // the one they have now (nobody has moved anything since): otherwise a shape that comes back goes after the one
    // that was before it
    const now = keyed()
    const base = [...now.keys()]
    let final = base
    const order = rec.order
    if (order) {
      const wanted = order[to]
      const exact = sameList(curOrder, order[from])
      const pos = (k: string) => wanted.indexOf(k)
      if (exact) {
        const present = new Set([...base, ...added.keys()])
        final = wanted.filter((k) => present.has(k))
        // shapes that stayed (their change was someone else's): after the one that was before them
        base.forEach((k, i) => {
          if (final.includes(k)) return
          const prev = [...base.slice(0, i)].reverse().find((x) => final.includes(x))
          final.splice(prev === undefined ? 0 : final.indexOf(prev) + 1, 0, k)
        })
      } else {
        final = [...base]
        for (const k of added.keys()) {
          let before: string | undefined
          for (let j = pos(k) - 1; j >= 0 && before === undefined; j--) if (final.includes(wanted[j])) before = wanted[j]
          final.splice(before === undefined ? 0 : final.indexOf(before) + 1, 0, k)
        }
      }
    } else final = [...base, ...added.keys()]
    // laid into the places the shapes took in the tree (the other children of the tree keep theirs)
    const nodeOf = (k: string) => added.get(k) ?? (tree.c[now.get(k)!] as RNode)
    const slots = [...now.values()].sort((a, b) => a - b)
    const placed = final.map(nodeOf)
    const out: RChild[] = []
    let n = 0
    tree.c.forEach((c, i) => {
      out.push(slots.includes(i) ? placed[n++] : c)
      // (more shapes than places: the rest go after the last one)
      if (i === slots[slots.length - 1]) while (n < placed.length) out.push(placed[n++])
    })
    if (!slots.length) {
      const ext = out.findIndex((c) => isNode(c) && local(c.q) === 'extLst')
      out.splice(ext < 0 ? out.length : ext, 0, ...placed)
    }
    tree.c = out
    if (rec.bg) {
      const cSld = kidOf(rootEl(nodes), 'cSld')
      const bg = kidOf(cSld, 'bg')
      if (cSld && (bg ? serialize(bg) : null) === rec.bg[from]) {
        cSld.c = cSld.c.filter((c) => c !== bg)
        if (rec.bg[to] !== null) cSld.c.unshift(parseRaw(rec.bg[to]!)[0])
        cSld.self = false
      }
    }
    pres.pkg.setPart(rec.path, serialize(nodes))
    for (const [k, g] of rec.gen) {
      const apply = g.top !== undefined ? done.has(g.top) : JSON.stringify(this.genMaps.get(k)) === JSON.stringify(g[from])
      if (!apply) continue
      if (g[to] === undefined) this.genMaps.delete(k)
      else this.genMaps.set(k, g[to])
    }
    pres.touched = true
  }

  private add(rec: Rec) {
    this.recs.set(rec.id, rec)
    this.byOp.set(rec.op, rec)
    const p = idParts(rec.op)
    const site = p?.site ?? ''
    const n = p?.n ?? rec.id
    const list = this.sites.get(site) ?? []
    this.sites.set(site, list)
    let i = list.length
    while (i > 0 && list[i - 1].n > n) i--
    list.splice(i, 0, { n, rec })
    // (kept twice as many as are looked up: a rollback during a rebase only ever needs the last ones)
    while (list.length > this.maxRecs * 2) this.drop(list.shift()!.rec)
  }

  private drop(rec: Rec) {
    this.recs.delete(rec.id)
    if (this.byOp.get(rec.op) === rec) this.byOp.delete(rec.op)
  }

  /** the record of the operation `op`, when it is among the last `maxRecs` of its site's (a rule on the records there are, not on when they were made) */
  private find(op: string): Rec | undefined {
    const rec = this.byOp.get(op)
    if (!rec) return undefined
    const list = this.sites.get(idParts(op)?.site ?? '')
    const i = list ? list.findIndex((x) => x.rec === rec) : -1
    return i >= 0 && list!.length - i <= this.maxRecs ? rec : undefined
  }

  private async model(path: string): Promise<PptxCollabResult> {
    const i = this.index(path)
    return i < 0 ? {} : { slide: i, model: await this.pres.slide(i) }
  }

  async apply(op: POp): Promise<{ res: PptxCollabResult; rec: number | null }> {
    const pres = this.pres
    await (this.ready ??= this.originals())
    if (op.t === 'image') {
      const i = this.index(op.slide)
      if (i < 0) return { res: {}, rec: null }
      let media = this.images.get(op.key)
      if (!media || !pres.pkg.has(media)) {
        media = await addImagePart(pres, op.bytes, op.ext)
        this.images.set(op.key, media)
      }
      return { res: { rid: await slideImageRel(pres, op.slide, media) }, rec: null }
    }
    if (op.t === 'slides') {
      const o = op.op
      const at = (p: string) => this.index(p)
      let s: SlideOp | null = null
      if (o.op === 'add') s = { op: 'add', after: o.after ? at(o.after) : -1, layout: o.layout }
      else if (at(o.path) >= 0) {
        if (o.op === 'duplicate') s = { op: 'duplicate', index: at(o.path) }
        else if (o.op === 'delete') s = pres.meta.slides.length > 1 ? { op: 'delete', index: at(o.path) } : null
        else if (o.op === 'move') s = { op: 'move', from: at(o.path), to: Math.max(0, Math.min(o.to, pres.meta.slides.length - 1)) }
        else s = { op: 'hide', index: at(o.path), hidden: o.hidden }
      }
      if (!s) return { res: {}, rec: null }
      const meta = await slideOp(pres, s)
      // shared undo covers slide edits through records, not the view's own history
      pres.undoStack = []
      pres.redoStack = []
      await this.originals()
      // slide parts and indexes changed: older records would restore stale slides
      this.recs.clear()
      this.byOp.clear()
      this.sites.clear()
      return { res: { meta: { ...meta, slides: meta.slides.map((x) => ({ ...x })) } }, rec: null }
    }
    // comments are set through the engine (main-thread adapter)
    if (op.t === 'comment') return { res: {}, rec: null }
    let path: string
    let target: Rec | undefined
    if (op.t === 'revert') {
      target = this.find(op.target)
      if (!target) return { res: {}, rec: null }
      path = target.path
    } else path = op.slide
    const i = this.index(path)
    if (i < 0) return { res: {}, rec: null }
    const before = await this.capture(path)
    if (op.t === 'text') {
      try {
        await pres.setText(i, op.sid, op.paras, op.cell)
      } catch {
        // shape deleted by a collaborator: skipped everywhere alike
        return { res: {}, rec: null }
      }
    } else if (op.t === 'shapes') {
      const ops: ShapeOp[] = []
      for (const o of op.ops) {
        if (o.op !== 'insert' || !o.key) {
          ops.push(o as ShapeOp)
          continue
        }
        const { key, ...rest } = o
        const media = this.images.get(key)
        ops.push({ ...rest, rid: media && pres.pkg.has(media) ? await slideImageRel(pres, path, media) : undefined } as ShapeOp)
      }
      await shapeOps(pres, i, ops)
    } else if (target) await this.restore(target, op.which === 'prev' ? 'before' : 'after')
    // shared undo replaces the view's own shape history
    pres.undoStack = []
    pres.redoStack = []
    const rec = diffFrames(before, await this.capture(path), { id: ++this.seq, path, op: op.id })
    this.add(rec)
    return { res: await this.model(path), rec: rec.id }
  }

  /** exactly undoes an applied operation (rebase) */
  async revert(id: number): Promise<PptxCollabResult> {
    const r = this.recs.get(id)
    if (!r) return {}
    const list = this.sites.get(idParts(r.op)?.site ?? '')
    const k = list ? list.findIndex((x) => x.rec === r) : -1
    if (k >= 0) list!.splice(k, 1)
    this.drop(r)
    await this.restore(r, 'before')
    return this.model(r.path)
  }
}

// ---------------------------------------------------------------- digest

/** two independent 32-bit hashes of a stream of text: CRC-32 and a multiplicative one (FNV-1a with a different prime) */
class Fingerprint {
  private crc = 0
  private fnv = 0x811c9dc5
  put(bytes: Uint8Array) {
    this.crc = crc32(bytes, this.crc)
    let h = this.fnv
    for (let i = 0; i < bytes.length; i++) h = Math.imul(h ^ bytes[i], 0x01000193)
    this.fnv = h >>> 0
  }
  /** a labelled field: its length goes first, so `ab` + `c` is not `a` + `bc` */
  field(tag: string, text: string) {
    this.put(new TextEncoder().encode(`${tag}:${text.length}:${text}\n`))
  }
  get hex(): string {
    return this.crc.toString(16).padStart(8, '0') + this.fnv.toString(16).padStart(8, '0')
  }
}

/** an attribute that names a relationship (`r:embed`, `r:id`, `r:link`…) */
const REL_ATTR = /(\s[\w-]+:(?:embed|link|id|pict|dm|lo|qs|cs))="([^"]*)"/g

/**
 * A fingerprint (16 hex digits) of the presentation as a replica holds it: the same on every replica and in a
 * headless `compact` that reached the same state, whatever order they got there in. For a divergence detector: replicas
 * compare digests where they should be equal.
 *
 * Covers the slide list (order, paths, hidden), each slide's XML, its notes, and the comments. What is legitimately
 * different between replicas is left out or normalized: relationship ids (an image added on each replica gets the next
 * free one there) are replaced by what they point to (a part: the CRC of its bytes; an external link: its address),
 * the comments' extension of a slide (written when the file is saved), threads on slides that are gone and replies
 * whose thread is gone (never written, never shown).
 */
export async function pptxDigest(pres: PptxPresentation): Promise<string> {
  const fp = new Fingerprint()
  const pkg = pres.pkg
  const bytes = async (path: string) => (pkg.has(path) ? new Uint8Array(await new Response(await pkg.stream(path)).arrayBuffer()) : null)
  fp.field('slides', JSON.stringify(pres.meta.slides.map((s) => [s.path, s.hidden])))
  for (const s of pres.meta.slides) {
    const rels = await pkg.rels(s.path)
    const what = new Map<string, string>()
    for (const r of rels.values()) {
      if (isCommentRel(r.type)) continue
      let to = r.target
      if (!r.external) {
        const b = await bytes(r.target)
        to = b ? `${b.length}.${crc32(b)}` : 'missing'
      }
      what.set(r.id, `${r.type.slice(r.type.lastIndexOf('/') + 1)}=${r.external ? 'ext:' : ''}${to}`)
    }
    const xml = (await pkg.text(s.path)).replace(COMMENT_EXT_RE, '').replace(REL_ATTR, (m, a, v) => (what.has(v) ? `${a}="@${what.get(v)}"` : m))
    fp.field(`slide ${s.path}`, xml)
    fp.field('rels', [...what.values()].sort().join('|'))
    const notes = relOfType(rels, 'notesSlide')
    if (notes && pkg.has(notes.target)) fp.field('notes', await pkg.text(notes.target))
  }
  const slides = new Set(pres.meta.slides.map((s) => s.path))
  const all = pres.comments.list()
  const roots = new Set(all.filter((c) => !c.parent).map((c) => c.id))
  const shown = all
    .filter((c) => (c.parent ? roots.has(c.parent) : !c.at || !('slide' in c.at) || slides.has(c.at.slide)))
    .sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0))
  fp.field(
    'comments',
    JSON.stringify(shown.map((c) => [c.id, c.parent ?? null, c.author.name, c.author.id ?? null, c.author.initials ?? null, c.time, c.text, c.done ?? false, c.at ?? null, (c.mentions ?? []).map((m) => [m.name, m.id ?? null])])),
  )
  return fp.hex
}
