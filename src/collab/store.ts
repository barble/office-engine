/**
 * Durable rooms on any key → bytes storage (S3, GCS, a directory, memory):
 *
 *   {room}/head.json                          latest snapshot: { epoch, seq, size, name, type, time }
 *   {room}/{epoch}/snap/{seq}.bin             the document at `seq` (seq 0: the uploaded file)
 *   {room}/{epoch}/snap/{seq}.json / .ctx     its metadata / merge context
 *   {room}/{epoch}/snap/{seq}.init            what brings the upload to it, for a snapshot joined by opening the upload
 *                                             (a DOCX room's: see `Snapshot.init`)
 *   {room}/{epoch}/ops/{first}-{last}.jsonl   sequenced batches, one segment per flush
 *
 * Saving an edit appends a small segment; the document itself is rewritten only when a snapshot
 * is taken (`compact`). Snapshots and segments together are the version history: any `seq` is
 * a snapshot plus the batches after it. Uploading a new file starts a new epoch. The upload is kept
 * while a snapshot is joined by opening it, `keep` or not.
 */
import { decode, encode } from './codec'
import type { RoomLog } from './hub'
import type { Batch, Entry, Snapshot } from './protocol'

/** Minimal object storage. Keys use `/` separators. */
export interface BlobStore {
  /** null when missing */
  get(key: string): Promise<Uint8Array | null>
  put(key: string, data: Uint8Array): Promise<void>
  /** every key starting with `prefix` (any order) */
  list(prefix: string): Promise<string[]>
  delete(key: string): Promise<void>
}

export class MemoryBlobStore implements BlobStore {
  readonly data = new Map<string, Uint8Array>()
  async get(key: string) {
    return this.data.get(key) ?? null
  }
  async put(key: string, data: Uint8Array) {
    this.data.set(key, data.slice())
  }
  async list(prefix: string) {
    return [...this.data.keys()].filter((k) => k.startsWith(prefix))
  }
  async delete(key: string) {
    this.data.delete(key)
  }
}

export interface RoomHead {
  /** changes with every upload: stale writes of an older upload are ignored */
  epoch: string
  /** latest snapshot */
  seq: number
  size: number
  name: string
  type: string
  time: number
}

/** a stored snapshot */
export interface Version {
  seq: number
  size: number
  time: number
}

export interface RoomStoreOptions {
  /** key prefix, e.g. `collab/` */
  prefix?: string
  /** batches are buffered and written as one segment at most this often (ms, default 250) */
  flushMs?: number
  /** snapshots kept per room (default: all — the version history); older ones and their batches are deleted */
  keep?: number
  /** batches below the latest snapshot loaded for clients reconnecting from older states (default 1000) */
  retain?: number
  /** a write failed (it is retried) */
  onError?: (error: Error, room: string) => void
}

/** `upload`: the snapshot has a `.init`, and is joined by opening the upload */
type SnapMeta = Version & { sites?: number; upload?: true }

const pad = (n: number) => String(n).padStart(12, '0')
const enc = new TextEncoder()
const dec = new TextDecoder()
const json = (v: unknown) => enc.encode(JSON.stringify(v))
const parse = <T>(b: Uint8Array | null): T | null => (b ? (JSON.parse(dec.decode(b)) as T) : null)

/** a buffered batch, and what its `append` waits for */
interface Pending {
  batch: Batch
  stored: () => void
  failed: (e: Error) => void
}

export class RoomStore {
  private heads = new Map<string, RoomHead | null>()
  private buffers = new Map<string, { batches: Pending[]; timer?: ReturnType<typeof setTimeout>; retry: number }>()
  private queues = new Map<string, Promise<unknown>>()

  constructor(
    readonly blobs: BlobStore,
    private opts: RoomStoreOptions = {},
  ) {}

  private dir(room: string) {
    // dots escaped too: no `..` segments in keys used as file paths
    return `${this.opts.prefix ?? ''}${encodeURIComponent(room).replace(/\./g, '%2E')}/`
  }

  private epochDir(room: string, epoch: string) {
    return `${this.dir(room)}${epoch}/`
  }

  /** runs `fn` after every earlier operation on `room` */
  private run<T>(room: string, fn: () => Promise<T>): Promise<T> {
    const p = (this.queues.get(room) ?? Promise.resolve()).then(fn, fn)
    const tail = p.catch(() => {})
    this.queues.set(room, tail)
    void tail.then(() => this.queues.get(room) === tail && this.queues.delete(room))
    return p
  }

  private async readHead(room: string): Promise<RoomHead | null> {
    if (this.heads.has(room)) return this.heads.get(room)!
    const h = parse<RoomHead>(await this.blobs.get(this.dir(room) + 'head.json'))
    this.heads.set(room, h)
    return h
  }

  /** sets a room's document (snapshot 0 of a new epoch) and forgets its history */
  create(room: string, file: Uint8Array, info: { name: string; type: string }): Promise<RoomHead> {
    const buf = this.buffers.get(room)
    if (buf) {
      clearTimeout(buf.timer)
      this.buffers.delete(room)
      // (batches of the history this upload ends: never to be stored)
      for (const p of buf.batches) p.failed(new Error('The room got a new file'))
    }
    return this.run(room, async () => {
      const old = await this.readHead(room)
      const head: RoomHead = { epoch: Date.now().toString(36) + Math.random().toString(36).slice(2, 6), seq: 0, size: file.length, time: Date.now(), ...info }
      const d = this.epochDir(room, head.epoch)
      await this.blobs.put(`${d}snap/${pad(0)}.bin`, file)
      await this.blobs.put(`${d}snap/${pad(0)}.json`, json({ seq: 0, size: file.length, time: head.time } satisfies SnapMeta))
      await this.blobs.put(this.dir(room) + 'head.json', json(head))
      this.heads.set(room, head)
      if (old) for (const k of await this.blobs.list(this.epochDir(room, old.epoch))) await this.blobs.delete(k)
      return head
    })
  }

  /** latest snapshot of the room (null: no such room) */
  head(room: string): Promise<RoomHead | null> {
    return this.run(room, () => this.readHead(room))
  }

  /** the document of snapshot `seq` */
  async file(room: string, seq: number, epoch?: string): Promise<Uint8Array | null> {
    epoch ??= (await this.head(room))?.epoch
    return epoch ? this.blobs.get(`${this.epochDir(room, epoch)}snap/${pad(seq)}.bin`) : null
  }

  /**
   * Snapshot `seq` with its merge context, and what brings the upload to it when it has that (`init`: the file to
   * open for it is then the upload's, `file(room, 0)`)
   */
  async snapshot(room: string, seq: number, epoch?: string): Promise<(Snapshot & SnapMeta) | null> {
    epoch ??= (await this.head(room))?.epoch
    if (!epoch) return null
    const d = `${this.epochDir(room, epoch)}snap/${pad(seq)}`
    const meta = parse<SnapMeta>(await this.blobs.get(d + '.json'))
    if (!meta) return null
    const [ctx, init] = await Promise.all([this.blobs.get(d + '.ctx'), meta.upload ? this.blobs.get(d + '.init') : null])
    // (one whose `init` is gone is not one to join from: it is missing)
    if (meta.upload && !init) return null
    return { ...meta, ctx: ctx ? decode<Entry[]>(dec.decode(ctx)) : [], ...(init ? decode<Pick<Snapshot, 'init' | 'origin'>>(dec.decode(init)) : {}) }
  }

  /**
   * The snapshot whose file is opened to join from snapshot `seq`: itself, or 0 (the upload) for one that has `init`.
   * Null when there is no such snapshot.
   */
  async opens(room: string, seq: number, epoch?: string): Promise<number | null> {
    epoch ??= (await this.head(room))?.epoch
    if (!epoch) return null
    const meta = parse<SnapMeta>(await this.blobs.get(`${this.epochDir(room, epoch)}snap/${pad(seq)}.json`))
    return meta ? (meta.upload ? 0 : seq) : null
  }

  /** stored snapshots, oldest first */
  async versions(room: string, epoch?: string): Promise<Version[]> {
    const head = await this.head(room)
    epoch ??= head?.epoch
    if (!epoch) return []
    const d = `${this.epochDir(room, epoch)}snap/`
    const keys = (await this.blobs.list(d)).filter((k) => k.endsWith('.json')).sort()
    const out: Version[] = []
    for (const k of keys) {
      const m = parse<SnapMeta>(await this.blobs.get(k))
      // past the head: a snapshot whose save stopped before the head moved (a crash), of batches that may not have
      // been stored — not a version of this history
      if (m && !(epoch === head?.epoch && m.seq > head.seq)) out.push({ seq: m.seq, size: m.size, time: m.time })
    }
    return out
  }

  /** stored batches with `after` < seq ≤ `upTo` (flushed ones only), in order */
  async batches(room: string, after: number, upTo = Infinity, epoch?: string): Promise<Batch[]> {
    epoch ??= (await this.head(room))?.epoch
    if (!epoch) return []
    const segs = (await this.blobs.list(`${this.epochDir(room, epoch)}ops/`))
      .map((k) => {
        const m = /(\d+)-(\d+)\.jsonl$/.exec(k)
        return m ? { k, first: Number(m[1]), last: Number(m[2]) } : null
      })
      .filter((s) => s !== null && s.last > after && s.first <= upTo)
      .sort((a, b) => a!.first - b!.first)
    const seen = new Set<number>()
    const out: Batch[] = []
    for (const s of segs) {
      const text = dec.decode((await this.blobs.get(s!.k)) ?? new Uint8Array())
      for (const line of text.split('\n')) {
        if (!line) continue
        const b = decode<Batch>(line)
        if (b.seq > after && b.seq <= upTo && !seen.has(b.seq)) {
          seen.add(b.seq)
          out.push(b)
        }
      }
    }
    return out.sort((a, b) => a.seq - b.seq)
  }

  // ---------------------------------------------------------------- hub hooks

  /**
   * hub `onBatch`: buffers the batch, written with the next segment. Resolves once it is stored (a write that fails is
   * tried again: it waits meanwhile), so that the hub sends it to the clients only then; rejects when it never will
   * be (a room with no file, a room given a new one).
   */
  append(room: string, batch: Batch): Promise<void> {
    let buf = this.buffers.get(room)
    if (!buf) this.buffers.set(room, (buf = { batches: [], retry: 0 }))
    const b = buf
    const stored = new Promise<void>((resolve, reject) => b.batches.push({ batch, stored: resolve, failed: reject }))
    if (!buf.timer) buf.timer = setTimeout(() => void this.flushRoom(room), this.opts.flushMs ?? 250)
    // (a caller that does not wait for it, as before it said anything, is not left with an unhandled rejection: on
    // Node that ends the process. One that waits still gets the error.)
    stored.catch(() => {})
    return stored
  }

  /** writes buffered batches now (all rooms when `room` is omitted) */
  async flush(room?: string): Promise<void> {
    const rooms = room !== undefined ? [room] : [...this.buffers.keys()]
    await Promise.all(rooms.map((r) => this.flushRoom(r)))
  }

  private flushRoom(room: string): Promise<void> {
    const buf = this.buffers.get(room)
    if (buf) {
      clearTimeout(buf.timer)
      buf.timer = undefined
    }
    return this.run(room, async () => {
      const b = this.buffers.get(room)
      if (!b?.batches.length) return
      const pending = b.batches
      b.batches = []
      const head = await this.readHead(room)
      if (!head) {
        // nowhere to store them (no file was set for the room): said, rather than dropped as if stored
        const e = new Error('The room has no file to store changes with')
        this.opts.onError?.(e, room)
        for (const p of pending) p.failed(e)
        return
      }
      const batches = pending.map((p) => p.batch)
      const key = `${this.epochDir(room, head.epoch)}ops/${pad(batches[0].seq)}-${pad(batches[batches.length - 1].seq)}.jsonl`
      try {
        await this.blobs.put(key, enc.encode(batches.map((x) => encode(x)).join('\n') + '\n'))
        b.retry = 0
        for (const p of pending) p.stored()
      } catch (e) {
        this.opts.onError?.(e as Error, room)
        if (this.buffers.get(room) !== b) return
        b.batches.unshift(...pending)
        if (!b.timer) b.timer = setTimeout(() => void this.flushRoom(room), Math.min(30_000, 500 * 2 ** b.retry++))
      }
    })
  }

  /** hub `loadLog`: the latest snapshot and the batches after it (plus `retain` before it) */
  load(room: string): Promise<RoomLog | undefined> {
    return this.flushRoom(room).then(() =>
      this.run(room, async () => {
        this.heads.delete(room)
        const head = await this.readHead(room)
        if (!head) return undefined
        const snapshot = await this.snapshot(room, head.seq, head.epoch)
        const log = await this.batches(room, Math.max(0, head.seq - (this.opts.retain ?? 1000)), Infinity, head.epoch)
        // (one joined by opening the upload whose `init` is gone: offered without it, it would be the upload taken for
        // the document at its seq; the room has no snapshot to join from then)
        if (!snapshot && head.seq > 0 && (await this.opens(room, head.seq, head.epoch)) === 0) return { log }
        return { log, snapshot: snapshot ?? { seq: head.seq, ctx: [] } }
      }),
    )
  }

  /**
   * Stores a snapshot taken from `base` (the head it was compacted from) and makes it the latest.
   * Returns the new head, or null when the room changed meanwhile (new upload, newer snapshot).
   */
  save(room: string, base: RoomHead, snap: Snapshot & { sites?: number }, file: Uint8Array): Promise<RoomHead | null> {
    return this.run(room, async () => {
      const head = await this.readHead(room)
      if (!head || head.epoch !== base.epoch || snap.seq <= head.seq) return null
      const d = this.epochDir(room, head.epoch)
      const time = Date.now()
      // In order, each only once what it names is stored: the file and its context, then its metadata (what lists it
      // as a version), then the head (what makes it the latest). A save that stops between two leaves nothing that
      // names what is missing.
      const at = `${d}snap/${pad(snap.seq)}`
      const init = snap.init ? [this.blobs.put(`${at}.init`, enc.encode(encode({ init: snap.init, ...(snap.origin !== undefined ? { origin: snap.origin } : {}) })))] : []
      await Promise.all([this.blobs.put(`${at}.bin`, file), this.blobs.put(`${at}.ctx`, enc.encode(encode(snap.ctx))), ...init])
      await this.blobs.put(`${at}.json`, json({ seq: snap.seq, size: file.length, time, sites: snap.sites, ...(snap.init ? { upload: true as const } : {}) } satisfies SnapMeta))
      const next: RoomHead = { ...head, seq: snap.seq, size: file.length, time }
      await this.blobs.put(this.dir(room) + 'head.json', json(next))
      this.heads.set(room, next)
      // (the snapshot is saved: old ones that could not be deleted are deleted with the next one)
      if (this.opts.keep) await this.prune(room, next).catch((e) => this.opts.onError?.(e as Error, room))
      return next
    })
  }

  /** drops snapshots beyond `keep` and the segments no remaining snapshot needs (and the upload, when none opens it) */
  private async prune(room: string, head: RoomHead) {
    const d = `${this.epochDir(room, head.epoch)}snap/`
    const keys = await this.blobs.list(d)
    const seqs = [...new Set(keys.map((k) => Number(/(\d+)\.\w+$/.exec(k)?.[1])).filter((n) => !Number.isNaN(n)))].sort((a, b) => a - b)
    const drop = seqs.slice(0, Math.max(0, seqs.length - this.opts.keep!))
    const kept = new Set(seqs.slice(drop.length))
    // (a snapshot that has `init` is joined by opening the upload)
    const upload = keys.some((k) => k.endsWith('.init') && kept.has(Number(/(\d+)\.init$/.exec(k)?.[1])))
    for (const s of drop) for (const ext of ['bin', 'json', 'ctx', 'init']) if (!(s === 0 && ext === 'bin' && upload)) await this.blobs.delete(`${d}${pad(s)}.${ext}`)
    const oldest = seqs[drop.length]
    const floor = Math.min(oldest, head.seq - (this.opts.retain ?? 1000))
    for (const k of await this.blobs.list(`${this.epochDir(room, head.epoch)}ops/`)) {
      const last = Number(/-(\d+)\.jsonl$/.exec(k)?.[1])
      if (last <= floor) await this.blobs.delete(k)
    }
  }
}
