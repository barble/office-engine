/**
 * Runtime-agnostic collaboration hub: one sequencer + op log per room.
 * Wire it to any socket server (see scripts/collab-server.ts for Bun):
 *
 *   const conn = hub.connect((msg) => socket.send(encode(msg)))
 *   socket.onmessage = (e) => conn.receive(decode(e.data))
 *   socket.onclose = () => conn.close()
 *
 * Snapshots (see `compact`) bound the history: register one with `hub.snapshot()` and new clients
 * open its file and only replay the batches after it, while the hub drops older batches.
 */
import { cssColor } from '../core/color'
import { checkClientMsg, PEER_COLORS, type Batch, type ClientMsg, type HubMsg, type PeerInfo, type Snapshot } from './protocol'

export interface RoomState {
  id: string
  /** last batch sequenced */
  seq: number
  /**
   * last batch sent to the clients. A batch is sequenced when it arrives, and sent (to every client, its author
   * included, for whom that is the acknowledgement) once `onBatch` stored it: see `HubOptions.onBatch`
   */
  published: number
  /** batches sequenced and not yet sent, in order, with whether each is stored */
  unstored: { b: Batch; stored: boolean }[]
  /** every batch with seq > `start`, in order */
  log: Batch[]
  /** batches older than this were dropped (after a snapshot) */
  start: number
  ids: Set<string>
  peers: Map<number, { info: PeerInfo; send: (m: HubMsg) => void }>
  nextSite: number
  /** the key given with each site: a client that reconnects with its site and that key has the site again */
  keys: Map<number, string>
  /** snapshots clients can join from, by seq (their context, and what brings the base file to them: see `Snapshot`) */
  snaps: Map<number, Snapshot>
  /**
   * batches based below this are refused: a client that joins from the latest snapshot holds the batches of its
   * context only, and could not merge one based further back (nor could anyone who replays the log later)
   */
  floor: number
  /** fingerprints the clients reported (`digest`), by seq */
  digests: Map<number, Tally>
}

/** the fingerprints reported for one seq, and what was decided of them */
interface Tally {
  /** fingerprint → the sites that reported it */
  groups: Map<string, Set<number>>
  /** the fingerprint the copies must have (a majority's, or the arbiter's): a site that reports another is told */
  agreed?: string
  /** asked the arbiter (once) */
  asked?: boolean
  /** sites told `diverged` (once each) */
  told: Set<number>
}

/** A persisted room: its latest snapshot and the batches after it (and possibly some before). */
export interface RoomLog {
  log: Batch[]
  snapshot?: Snapshot & { sites?: number }
}

type Loaded = Batch[] | RoomLog | undefined

export interface HubOptions {
  /**
   * Called for every sequenced batch, to store it (and rebuild the room after a restart). When it returns a promise,
   * the batch is sent to the clients, and acknowledged to its author, only once that promise resolved, in sequence
   * order: whatever a client holds as the room's was stored. A hub that stops then (a crash, a restart, storage that
   * fails for a while) loses nothing any client has: the author of a batch not stored still holds it and sends it
   * again. (Sent at once, a batch acknowledged and lost with the hub was gone, and a client that had it went on with
   * another history than the room's: the batches numbered in its place after the restart were skipped as applied.)
   * A promise that rejects means the batch cannot be stored: the room is reset. Returning anything else (nothing)
   * sends the batch at once.
   */
  onBatch?: (room: string, batch: Batch) => unknown
  /** rebuilds a room (e.g. from storage) the first time it is used */
  loadLog?: (room: string) => Loaded | Promise<Loaded>
  /** called when the last peer left a room */
  onIdle?: (room: string) => void
  /** batches kept below the latest snapshot for clients reconnecting from older states (default 1000) */
  retain?: number
  /** most recent snapshots clients can still join from (default 3) */
  keep?: number
  /**
   * How far behind the room a client's ops may be based (default 4000 batches). The other clients merge a batch
   * with what was sequenced since its base, which they keep for their last `logWindow` batches (5000): a batch
   * based further back stops every client that receives it, now and whenever the log is replayed.
   */
  maxBehind?: number
  /**
   * The fingerprint of the room's document after `seq` as the room's log builds it: a headless copy (`compact`, then
   * the engine's `collab.digest`), which no client's state can lead astray. Asked only when the copies that reported
   * at `seq` disagree and no fingerprint has a majority of the connected copies (two copies, one each): the copies that
   * differ from its answer are told `diverged`. Without one (or when it gives nothing), every copy of such a split is
   * told: none can be trusted over another, and each reopens from the room's log.
   */
  arbiter?: (room: string, seq: number) => Promise<string | undefined> | string | undefined
}

export interface ConnectOptions {
  /** this connection reads: its ops are refused (presence is relayed). Who may write is the server's to say */
  readOnly?: boolean
}

export interface HubConnection {
  receive(msg: ClientMsg): void
  close(): void
}

export class CollabHub {
  readonly rooms = new Map<string, RoomState>()
  private loading = new Map<string, Promise<RoomState>>()

  constructor(private opts: HubOptions = {}) {}

  /** the room, loaded through `loadLog` the first time */
  room(id: string): Promise<RoomState> {
    const r = this.rooms.get(id)
    if (r) return Promise.resolve(r)
    let p = this.loading.get(id)
    if (!p) {
      p = Promise.resolve(this.opts.loadLog?.(id)).then((loaded): RoomState | Promise<RoomState> => {
        // reset while loading: the loaded state is stale, load again
        if (this.loading.get(id) !== p) return this.room(id)
        const r = this.rooms.get(id) ?? createRoom(id, loaded)
        this.rooms.set(id, r)
        return r
      })
      p.finally(() => this.loading.get(id) === p && this.loading.delete(id)).catch(() => {})
      this.loading.set(id, p)
    }
    return p
  }

  /** forgets a room (its log and peers) — e.g. when a new base file is uploaded */
  reset(id: string, message = 'Room was reset') {
    const r = this.rooms.get(id)
    if (r) for (const p of r.peers.values()) p.send({ t: 'error', message })
    this.rooms.delete(id)
    this.loading.delete(id)
  }

  /** sends the stored batches at the front of the room's queue, in order */
  private publish(r: RoomState) {
    while (r.unstored.length && r.unstored[0].stored) {
      const { b } = r.unstored.shift()!
      r.published = b.seq
      for (const p of r.peers.values()) p.send({ t: 'batch', b })
    }
  }

  /** `b` was just sequenced in `r`: stored (through `onBatch`), then sent */
  private store(r: RoomState, b: Batch) {
    const entry = { b, stored: false }
    r.unstored.push(entry)
    let res: unknown
    try {
      res = this.opts.onBatch?.(r.id, b)
    } catch (e) {
      res = Promise.reject(e)
    }
    if (!res || typeof (res as { then?: unknown }).then !== 'function') {
      entry.stored = true
      return this.publish(r)
    }
    ;(res as Promise<unknown>).then(
      () => {
        entry.stored = true
        this.publish(r)
      },
      (e) => {
        if (this.rooms.get(r.id) === r) this.reset(r.id, `The room's changes cannot be stored (${(e as Error)?.message ?? e}); reopen the document`)
      },
    )
  }

  /**
   * A fingerprint `site` reported for the document after `seq`. Where the fingerprints of one `seq` differ, the
   * clients of the smaller groups are told their copy went its own way (all of them, when no group is the largest:
   * two copies that differ say nothing of which one is the room's — each opens the room's again).
   */
  /**
   * A client's fingerprint of the document after `seq`. Copies that applied the same batches must have the same one;
   * a copy that differs went out of step and is told so (`diverged`), to stop before what it saves or sends spreads
   * it. Which one differs is decided on what is known, never on a first pair of reports: a fingerprint that a strict
   * majority of the connected copies reported is the room's; short of that, once every connected copy reported, the
   * arbiter's answer is (see `HubOptions.arbiter`), or else no copy's is and all of them are told. (A copy that is
   * busy reports a later state when it is quiet: a seq some never report stays undecided, and a copy out of step
   * shows at the next one.)
   */
  private compare(r: RoomState, site: number, seq: number, d: string) {
    let t = r.digests.get(seq)
    if (!t) {
      r.digests.set(seq, (t = { groups: new Map(), told: new Set() }))
      while (r.digests.size > 64) r.digests.delete(r.digests.keys().next().value!)
    }
    for (const [k, sites] of t.groups) if (sites.delete(site) && !sites.size) t.groups.delete(k)
    let group = t.groups.get(d)
    if (!group) t.groups.set(d, (group = new Set()))
    group.add(site)
    if (t.agreed !== undefined) return this.settle(r, seq, t, t.agreed)
    if (t.asked) return
    const n = r.peers.size
    for (const [k, g] of t.groups) if (g.size * 2 > n) return t.groups.size > 1 ? this.settle(r, seq, t, k) : undefined
    let reported = 0
    for (const g of t.groups.values()) for (const s of g) if (r.peers.has(s)) reported++
    if (t.groups.size < 2 || reported < n) return
    t.asked = true
    const ask = this.opts.arbiter
    if (!ask) return this.settle(r, seq, t, null)
    void (async () => {
      let k: string | undefined
      try {
        k = await ask(r.id, seq)
      } catch (e) {
        console.error(`[office-engine collab] the arbiter of room ${r.id} failed at ${seq}`, e)
      }
      if (this.rooms.get(r.id) === r && r.digests.get(seq) === t) this.settle(r, seq, t, k ?? null)
    })()
  }

  /** `agreed`: the fingerprint copies must have at `seq` (null: none is known to be right); tells those that differ */
  private settle(r: RoomState, seq: number, t: Tally, agreed: string | null) {
    if (agreed !== null) t.agreed = agreed
    for (const [k, g] of t.groups) {
      if (k === agreed) continue
      for (const s of g) {
        if (t.told.has(s)) continue
        t.told.add(s)
        r.peers.get(s)?.send({ t: 'diverged', seq })
      }
    }
  }

  /** drops an idle room from memory (it is loaded again on the next join); false while peers are connected */
  unload(id: string): boolean {
    const r = this.rooms.get(id)
    if (r?.peers.size) return false
    this.rooms.delete(id)
    return true
  }

  /**
   * Registers a snapshot of a loaded room (`compact` output, its file stored where clients can open
   * it): clients may join from it (with its `init`, those that opened the base file: see `Snapshot.init`), and
   * batches older than `retain` below it are dropped.
   * Returns false when the snapshot doesn't fit the room (e.g. it was reset meanwhile).
   */
  snapshot(id: string, snap: Snapshot): boolean {
    const r = this.rooms.get(id)
    if (!r || snap.seq > r.published || snap.seq < r.start) return false
    r.snaps.set(snap.seq, snap)
    const seqs = [...r.snaps.keys()].sort((a, b) => a - b)
    const newest = seqs[seqs.length - 1]
    r.floor = Math.max(r.floor, mergeFloor(r.snaps.get(newest)!))
    for (const s of seqs.splice(0, Math.max(0, seqs.length - (this.opts.keep ?? 3)))) r.snaps.delete(s)
    const cut = Math.min(seqs[0], seqs[seqs.length - 1] - (this.opts.retain ?? 1000))
    if (cut > r.start) {
      let n = 0
      while (n < r.log.length && r.log[n].seq <= cut) r.ids.delete(r.log[n++].id)
      r.log.splice(0, n)
      r.start = cut
    }
    return true
  }

  connect(send: (m: HubMsg) => void, conn: ConnectOptions = {}): HubConnection {
    let room: RoomState | undefined
    let site = 0
    let closed = false
    /** messages received while the room loads */
    let queued: ClientMsg[] | null = null
    const broadcast = (m: HubMsg, except?: number) => {
      if (!room) return
      for (const [s, p] of room.peers) if (s !== except) p.send(m)
    }
    const join = (r: RoomState, msg: Extract<ClientMsg, { t: 'hello' }>) => {
      let from: number
      let snap: Snapshot | undefined
      let reset: boolean
      if (msg.have !== undefined) {
        // reconnect: everything after `have` is needed, from the same history (the batch it applied last is ours)
        from = msg.have
        reset = from > r.published || from < r.start || !holds(r, from, msg.last)
      } else {
        // first join from the original upload (0) or a snapshot
        from = msg.base ?? 0
        snap = from === 0 ? undefined : r.snaps.get(from)
        reset = from > r.published || from < r.start || (from > 0 && !snap)
        // a snapshot joined by opening the base file: a client that cannot bring that file to it would edit the upload
        // as if it were the snapshot's document (see `Snapshot.init`)
        if (!reset && snap?.init && !msg.init) return send({ t: 'error', message: 'This shared document needs a newer version of the editor' })
      }
      room = r
      // a site again only for the client it was given to: after a restart the hub does not know which client had
      // which site, and two clients with one site would skip each other's batches as their own
      const again = msg.site !== undefined && msg.key !== undefined && r.keys.get(msg.site) === msg.key && !r.peers.has(msg.site)
      site = again ? msg.site! : r.nextSite++
      if (!again) r.keys.set(site, randomKey())
      const used = new Set([...r.peers.values()].map((p) => p.info.color))
      // a color the client asks for is relayed to every peer, whose views use it as CSS: a color, or one of the palette
      const color = cssColor(msg.user.color) || PEER_COLORS.find((c) => !used.has(c)) || PEER_COLORS[site % PEER_COLORS.length]
      const info: PeerInfo = { ...msg.user, site, color }
      const joined = snap && !reset ? { ctx: snap.ctx, ...(snap.init ? { init: snap.init, ...(snap.origin !== undefined ? { origin: snap.origin } : {}) } : {}) } : {}
      send({
        t: 'welcome', site, key: r.keys.get(site), digest: true, seq: r.published, from, reset,
        log: reset ? [] : r.log.filter((b) => b.seq > from && b.seq <= r.published),
        peers: [...r.peers.values()].map((p) => p.info),
        ...joined,
      })
      r.peers.set(site, { info, send })
      broadcast({ t: 'join', peer: info }, site)
    }
    const receive = (raw: ClientMsg) => {
      if (closed) return
      // (from the network: whatever was sent)
      const msg = checkClientMsg(raw)
      if (!msg) return send({ t: 'error', message: 'Malformed message' })
      if (queued) return void queued.push(msg)
      if (msg.t === 'hello') {
        if (room) return
        queued = []
        this.room(msg.room).then(
          (r) => {
            const rest = queued!
            queued = null
            if (closed) return
            join(r, msg)
            rest.forEach(receive)
          },
          (e) => {
            queued = null
            send({ t: 'error', message: `Room failed to load: ${(e as Error).message}` })
          },
        )
        return
      }
      if (!room) return send({ t: 'error', message: 'Not joined' })
      if (msg.t === 'ops') {
        if (room.ids.has(msg.id)) return
        // a room that was reset is gone: what is sent to it would be numbered after the old history and stored with the new
        if (this.rooms.get(room.id) !== room) return send({ t: 'error', message: 'Room was reset' })
        if (conn.readOnly) return send({ t: 'error', message: 'This connection cannot edit the document' })
        // too old for the others to merge: only the sender stops (sequenced, it would stop everyone, for good)
        if (msg.base < room.start || msg.base < room.floor || room.seq - msg.base > (this.opts.maxBehind ?? 4000)) {
          return send({ t: 'error', message: 'Operation is too old to merge; reopen the document' })
        }
        const p = room.peers.get(site)
        const b: Batch = {
          seq: ++room.seq, site, base: Math.min(msg.base, room.seq - 1), id: msg.id, ops: msg.ops,
          time: Date.now(), user: p?.info.id ?? p?.info.name,
        }
        room.log.push(b)
        room.ids.add(b.id)
        this.store(room, b)
      } else if (msg.t === 'digest') {
        // (of a state the room sent: a later one, or one dropped, is nothing to compare)
        if (msg.seq <= room.published && msg.seq >= room.start) this.compare(room, site, msg.seq, msg.d)
      } else if (msg.t === 'presence') {
        const p = room.peers.get(site)
        if (p) p.info.presence = msg.data
        broadcast({ t: 'presence', site, data: msg.data }, site)
      }
    }
    return {
      receive,
      close: () => {
        closed = true
        if (!room || !room.peers.has(site)) return
        room.peers.delete(site)
        broadcast({ t: 'leave', site })
        if (!room.peers.size) this.opts.onIdle?.(room.id)
      },
    }
  }
}

function createRoom(id: string, loaded: Loaded): RoomState {
  const rl: RoomLog = Array.isArray(loaded) ? { log: loaded } : loaded ?? { log: [] }
  const snap = rl.snapshot
  let log = [...rl.log].sort((a, b) => a.seq - b.seq)
  // keep the consecutive run that reaches the end
  for (let i = log.length - 1; i > 0; i--) {
    if (log[i - 1].seq !== log[i].seq - 1) {
      log = log.slice(i)
      break
    }
  }
  let seq = log.length ? log[log.length - 1].seq : 0
  let start = log.length ? log[0].seq - 1 : 0
  if (snap && (snap.seq > seq || snap.seq < start)) {
    // batches after the snapshot were lost (or don't connect to it): continue from the snapshot
    seq = start = snap.seq
    log = []
  }
  let nextSite = Math.max(1, snap?.sites ?? 1)
  for (const b of log) nextSite = Math.max(nextSite, b.site + 1)
  for (const e of snap?.ctx ?? []) nextSite = Math.max(nextSite, e.site + 1)
  return {
    id, seq, log, start, nextSite,
    // (what is loaded was stored)
    published: seq,
    unstored: [],
    ids: new Set(log.map((b) => b.id)),
    peers: new Map(),
    keys: new Map(),
    snaps: new Map(snap ? [[snap.seq, snap]] : []),
    floor: snap ? mergeFloor(snap) : 0,
    digests: new Map(),
  }
}

/** the oldest base a client that joined from the snapshot can merge a batch from */
function mergeFloor({ seq, ctx }: Snapshot): number {
  if (!seq) return 0
  // (a context that does not reach the snapshot is not one to merge with)
  return ctx.length && ctx[ctx.length - 1].seq === seq ? ctx[0].seq - 1 : seq
}

/**
 * Whether the room's history holds the batch `last` at `have`. A client that does not say (an older one) is believed;
 * so is one whose batch the room dropped and whose snapshot does not record ids (stored before they were kept).
 */
function holds(r: RoomState, have: number, last: string | undefined): boolean {
  if (last === undefined || have === 0) return true
  if (have > r.start) {
    const b = r.log[have - r.start - 1]
    return b?.seq === have && b.id === last
  }
  const e = r.snaps.get(have)?.ctx.at(-1)
  return !e || e.seq !== have || e.id === undefined || e.id === last
}

function randomKey(): string {
  const b = crypto.getRandomValues(new Uint8Array(12))
  return Array.from(b, (x) => x.toString(16).padStart(2, '0')).join('')
}
