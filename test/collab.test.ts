import { describe, expect, test } from 'bun:test'
import { CollabHub } from '../src/collab/hub'
import { CollabSession, type Adapter } from '../src/collab/session'
import { MemoryTransport, type Transport } from '../src/collab/transport'
import { PEER_COLORS, type ClientMsg, type HubMsg } from '../src/collab/protocol'
import { decode, encode } from '../src/collab/codec'

type TOp = { t: 'ins'; at: number; s: string } | { t: 'del'; at: number; n: number } | { t: 'set'; k: string; v: number } | { t: 'clear' }

/** toy document: a string + registers; `clear` is pessimistic */
class TextAdapter implements Adapter<TOp> {
  text = ''
  regs: Record<string, number> = {}
  transform(op: TOp, p: TOp): TOp | null {
    // (text typed at the same moment as a clear is kept, at the start of what is left: a toy rule, but one that keeps
    // what a user typed while their own clear was on its way to the hub)
    if (p.t === 'clear') return op.t === 'set' ? op : op.t === 'ins' ? { ...op, at: 0 } : null
    if (op.t === 'set' || op.t === 'clear') return op
    if (p.t === 'ins') {
      if (op.t === 'ins') return op.at >= p.at ? { ...op, at: op.at + p.s.length } : op
      if (op.at >= p.at) return { ...op, at: op.at + p.s.length }
      if (op.at + op.n <= p.at) return op
      return { ...op, n: op.n + p.s.length }
    }
    if (p.t === 'del') {
      const pe = p.at + p.n
      if (op.t === 'ins') return op.at <= p.at ? op : op.at >= pe ? { ...op, at: op.at - p.n } : { ...op, at: p.at }
      const s = op.at
      const e = op.at + op.n
      const ns = s <= p.at ? s : s >= pe ? s - p.n : p.at
      const ne = e <= p.at ? e : e >= pe ? e - p.n : p.at
      return ne > ns ? { ...op, at: ns, n: ne - ns } : null
    }
    return op
  }
  apply(op: TOp) {
    const undo = { text: this.text, regs: { ...this.regs } }
    if (op.t === 'ins') this.text = this.text.slice(0, op.at) + op.s + this.text.slice(op.at)
    else if (op.t === 'del') this.text = this.text.slice(0, op.at) + this.text.slice(op.at + op.n)
    else if (op.t === 'set') this.regs[op.k] = op.v
    else this.text = ''
    return { undo, result: this.text.length }
  }
  revert(u: unknown) {
    const s = u as { text: string; regs: Record<string, number> }
    this.text = s.text
    this.regs = s.regs
  }
  pessimistic(op: TOp): boolean {
    return op.t === 'clear'
  }
}

function rng(seed: number) {
  return () => {
    seed = (seed * 1664525 + 1013904223) % 4294967296
    return seed / 4294967296
  }
}

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

async function settle(sessions: CollabSession<TOp>[]) {
  for (let i = 0; i < 200; i++) {
    await sleep(15)
    await Promise.all(sessions.map((s) => s.idle()))
    if (sessions.every((s) => s.pending === 0 && s.status === 'live') && new Set(sessions.map((s) => s.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

describe('collab', () => {
  test('codec keeps binary payloads', () => {
    const v = decode<{ a: Uint8Array; b: string }>(encode({ a: new Uint8Array([0, 255, 7]), b: 'x' }))
    expect([...v.a]).toEqual([0, 255, 7])
    expect(v.b).toBe('x')
  })

  for (const seed of [1, 2, 3, 4, 5]) {
    test(`random concurrent edits converge (seed ${seed})`, async () => {
      // (the edits and the latencies from a stream each: a latency drawn when a message happens to be sent does not
      // change the edits that follow, so a seed is always the same script)
      const rand = rng(seed)
      const delay = rng(seed + 1000)
      const hub = new CollabHub()
      const clients = [0, 1, 2].map((i) => {
        const adapter = new TextAdapter()
        const transport = new MemoryTransport(hub, () => Math.floor(delay() * 8))
        const session = new CollabSession<TOp>(transport, adapter, { room: 'r', user: { name: `u${i}` } })
        return { adapter, transport, session }
      })
      await settle(clients.map((c) => c.session))
      for (let step = 0; step < 300; step++) {
        const c = clients[Math.floor(rand() * clients.length)]
        const len = c.adapter.text.length
        const x = rand()
        let op: TOp
        if (x < 0.5 || len === 0) op = { t: 'ins', at: Math.floor(rand() * (len + 1)), s: String.fromCharCode(97 + Math.floor(rand() * 26)) }
        else if (x < 0.8) {
          const at = Math.floor(rand() * len)
          op = { t: 'del', at, n: 1 + Math.floor(rand() * Math.min(3, len - at)) }
        } else if (x < 0.98) op = { t: 'set', k: 'k' + Math.floor(rand() * 3), v: step }
        else op = { t: 'clear' }
        void c.session.submit(op)
        if (rand() < 0.02) {
          // connection drop + automatic reconnect
          c.transport.drop()
          setTimeout(() => c.transport.connect(), 5)
        }
        if (rand() < 0.3) await sleep(Math.floor(rand() * 4))
      }
      await settle(clients.map((c) => c.session))
      const texts = clients.map((c) => c.adapter.text)
      expect(new Set(texts).size).toBe(1)
      expect(clients[0].session.rev).toBeGreaterThan(10)
      expect(new Set(clients.map((c) => JSON.stringify(c.adapter.regs))).size).toBe(1)

      // a late joiner replays the log and reaches the same state
      const late = new TextAdapter()
      const ls = new CollabSession<TOp>(new MemoryTransport(hub), late, { room: 'r', user: { name: 'late' } })
      await settle([ls, ...clients.map((c) => c.session)])
      expect(late.text).toBe(texts[0])
      for (const c of clients) c.session.close()
      ls.close()
    })
  }

  test('two keys typed one after the other, and a key of another site between the two places: each where it was typed', async () => {
    const hub = new CollabHub()
    // Ann's ops reach the hub later than Bob's
    const mk = (name: string, latency: number) => {
      const adapter = new TextAdapter()
      return { adapter, session: new CollabSession<TOp>(new MemoryTransport(hub, latency), adapter, { room: 'r', user: { name } }) }
    }
    const ann = mk('Ann', 20)
    const bob = mk('Bob', 0)
    await settle([ann.session, bob.session])
    void ann.session.submit({ t: 'ins', at: 0, s: 'abcdefgh' })
    await settle([ann.session, bob.session])
    // Ann: X after e, then Y after X; Bob, at the same time: Q after f (sequenced first)
    void bob.session.submit({ t: 'ins', at: 6, s: 'Q' })
    void ann.session.submit({ t: 'ins', at: 5, s: 'X' })
    void ann.session.submit({ t: 'ins', at: 6, s: 'Y' })
    await settle([ann.session, bob.session])
    // (Y went after f: abcdeXfYQgh)
    expect(ann.adapter.text).toBe('abcdeXYfQgh')
    expect(bob.adapter.text).toBe('abcdeXYfQgh')
    // a late joiner replays the same
    const late = mk('late', 0)
    await settle([late.session, ann.session, bob.session])
    expect(late.adapter.text).toBe('abcdeXYfQgh')
    for (const c of [ann, bob, late]) c.session.close()
  })

  test('an operation that cannot be prepared is skipped: the room goes on, late joiners included', async () => {
    /** `set bad` (once shared) and `clear` (pessimistic) can be neither prepared nor applied */
    class Flaky extends TextAdapter {
      private bad = (op: TOp) => (op.t === 'set' && op.k === 'bad') || op.t === 'clear'
      prepare(ops: TOp[]) {
        if (ops.some(this.bad)) throw new Error('cannot prepare')
      }
      override apply(op: TOp, kind = 'local') {
        if (this.bad(op) && (kind !== 'local' || op.t === 'clear')) throw new Error('cannot apply')
        return super.apply(op)
      }
    }
    const error = console.error
    console.error = () => {}
    try {
      const hub = new CollabHub()
      const open = (name: string) => {
        const adapter = new Flaky()
        return { adapter, session: new CollabSession<TOp>(new MemoryTransport(hub, () => 1), adapter, { room: 'f', user: { name } }) }
      }
      const a = open('Ann')
      const b = open('Bob')
      await settle([a.session, b.session])
      // fails where it arrives as a remote operation…
      await a.session.submit({ t: 'set', k: 'bad', v: 1 })
      await a.session.submit({ t: 'ins', at: 0, s: 'one' })
      await settle([a.session, b.session])
      // …and for its author, once the hub has ordered it
      expect(await a.session.submit({ t: 'clear' })).toBeNull()
      await settle([a.session, b.session])
      await b.session.submit({ t: 'ins', at: 3, s: ' two' })
      await settle([a.session, b.session])
      const c = open('Cid')
      await settle([a.session, b.session, c.session])
      for (const x of [a, b, c]) expect(x.adapter.text).toBe('one two')
      expect(a.session.rev).toBe(4)
      for (const x of [a, b, c]) x.session.close()
    } finally {
      console.error = error
    }
  })

  test('a message that is not of the protocol is refused: the hub does not throw, the room goes on', async () => {
    const hub = new CollabHub()
    const got: HubMsg[] = []
    const raw = hub.connect((m) => got.push(m))
    const send = (m: unknown) => raw.receive(m as ClientMsg)
    // before joining, and a hello that names no user or no room
    for (const bad of [null, 'text', 42, [], {}, { t: 'nope' }, { t: 'hello' }, { t: 'hello', room: 'w' }, { t: 'hello', room: '', user: { name: 'x' } }, { t: 'hello', room: 'w', user: null }, { t: 'hello', room: 'w', user: { name: 'x' }, site: 'one' }]) {
      got.length = 0
      expect(() => send(bad)).not.toThrow()
      expect(got).toEqual([{ t: 'error', message: 'Malformed message' }])
    }
    send({ t: 'hello', room: 'w', user: { name: 42, color: 'url(https://example.com/x)' } })
    await sleep(5)
    const welcome = got.find((m) => m.t === 'welcome')
    expect(welcome).toBeDefined()
    // batches that are no batches reach nobody
    const adapter = new TextAdapter()
    const peer = new CollabSession<TOp>(new MemoryTransport(hub), adapter, { room: 'w', user: { name: 'Bob' } })
    await settle([peer])
    expect([...peer.peers.values()].map((p) => [p.name, PEER_COLORS.includes(p.color)])).toEqual([['', true]])
    for (const bad of [{ t: 'ops', id: 'a', base: 0, ops: 'not-a-list' }, { t: 'ops', id: 'b', base: 0 }, { t: 'ops', base: 0, ops: [] }, { t: 'ops', id: 'c', base: -1, ops: [] }, { t: 'ops', id: 'd', base: '0', ops: [] }]) send(bad)
    await sleep(5)
    expect(peer.rev).toBe(0)
    expect(peer.status).toBe('live')
    // and the room still works
    send({ t: 'ops', id: 'ok', base: 0, ops: [{ t: 'ins', at: 0, s: 'hi' }] })
    await settle([peer])
    expect(adapter.text).toBe('hi')
    expect(peer.status).toBe('live')
    peer.close()
    raw.close()
  })

  test('a batch without a list of ops (from a hub that does not check) is applied as an empty one', async () => {
    const adapter = new TextAdapter()
    const transport: Transport = { connect: () => transport.onStatus?.('open'), send: () => {}, close: () => {} }
    const session = new CollabSession<TOp>(transport, adapter, { room: 'w', user: { name: 'Ann' } })
    const deliver = (m: HubMsg) => transport.onMessage!(m)
    await sleep(5)
    deliver({ t: 'welcome', site: 1, seq: 0, from: 0, log: [], peers: [] })
    await sleep(5)
    deliver({ t: 'batch', b: { seq: 1, site: 2, base: 0, id: 'x', ops: 'not-a-list' as unknown as unknown[] } })
    deliver({ t: 'batch', b: { seq: 2, site: 2, base: 1, id: 'y', ops: [{ t: 'ins', at: 0, s: 'ok' }] } })
    await sleep(10)
    expect(session.status).toBe('live')
    expect(session.rev).toBe(2)
    expect(adapter.text).toBe('ok')
    session.close()
  })

  test('the caller of a pessimistic op goes on with the local ops made meanwhile back in place', async () => {
    const hub = new CollabHub()
    const open = (name: string) => {
      const adapter = new TextAdapter()
      return { adapter, session: new CollabSession<TOp>(new MemoryTransport(hub, () => 5), adapter, { room: 'w', user: { name } }) }
    }
    const a = open('Ann')
    const b = open('Bob')
    await settle([a.session, b.session])
    await a.session.submit({ t: 'ins', at: 0, s: 'abc' })
    await settle([a.session, b.session])
    // `clear` waits for the hub; like an editor adding a style, then applying it once the style is there
    const cleared = a.session.submit({ t: 'clear' }).then(() => {
      // a local op built on the document as it is now (applied by the caller, as editors do)
      const op: TOp = { t: 'ins', at: a.adapter.text.length, s: '!' }
      a.session.push(op, a.adapter.apply(op).undo)
    })
    await a.session.idle()
    // typed while `clear` is on its way
    await a.session.submit({ t: 'ins', at: 0, s: 'X' })
    expect(a.adapter.text).toBe('Xabc')
    await cleared
    await settle([a.session, b.session])
    expect(a.adapter.text).toBe('X!')
    expect(b.adapter.text).toBe('X!')
    a.session.close()
    b.session.close()
  })

  test('local ops made while a pessimistic op waits for the hub are moved past it before they are sent', async () => {
    // a pessimistic insert at the start (like a row inserted above): text typed meanwhile was typed on the document
    // without it, and must land where it was typed — after it, not as many characters too early
    class Inserts extends TextAdapter {
      override pessimistic(op: TOp): boolean {
        return op.t === 'clear' || (op.t === 'ins' && op.s.startsWith('#'))
      }
    }
    const hub = new CollabHub()
    const open = (name: string, delay: number) => {
      const adapter = new Inserts()
      return { adapter, session: new CollabSession<TOp>(new MemoryTransport(hub, () => delay), adapter, { room: 'p', user: { name } }) }
    }
    const a = open('Ann', 6)
    const b = open('Bob', 0)
    await settle([a.session, b.session])
    await a.session.submit({ t: 'ins', at: 0, s: 'abcdef' })
    await settle([a.session, b.session])
    // a batch on its way, then the insert behind it, then typing: the insert must not be sent with the typing after it
    void a.session.submit({ t: 'ins', at: 6, s: '.' })
    const inserted = a.session.submit({ t: 'ins', at: 0, s: '##' })
    await a.session.submit({ t: 'ins', at: 3, s: 'X' })
    expect(a.adapter.text).toBe('abcXdef.')
    await inserted
    await settle([a.session, b.session])
    expect(a.adapter.text).toBe('##abcXdef.')
    expect(b.adapter.text).toBe('##abcXdef.')
    a.session.close()
    b.session.close()
  })

  test('local ops made while a pessimistic op was being prepared are replayed after it', async () => {
    /** getting ready takes a while (a resource to fetch…): the user goes on typing */
    class Slow extends TextAdapter {
      meanwhile?: () => void
      async prepare() {
        await sleep(2)
        this.meanwhile?.()
        this.meanwhile = undefined
        await sleep(2)
      }
    }
    const hub = new CollabHub()
    const open = (name: string) => {
      const adapter = new Slow()
      return { adapter, session: new CollabSession<TOp>(new MemoryTransport(hub, () => 2), adapter, { room: 's', user: { name } }) }
    }
    const a = open('Ann')
    const b = open('Bob')
    await settle([a.session, b.session])
    await a.session.submit({ t: 'ins', at: 0, s: 'abc' })
    await settle([a.session, b.session])
    a.adapter.meanwhile = () => {
      const op: TOp = { t: 'ins', at: 0, s: 'X' }
      a.session.push(op, a.adapter.apply(op).undo)
    }
    await a.session.submit({ t: 'clear' })
    await settle([a.session, b.session])
    expect(a.adapter.meanwhile).toBeUndefined()
    expect(a.adapter.text).toBe('X')
    expect(b.adapter.text).toBe('X')
    a.session.close()
    b.session.close()
  })

  test('presence and peers', async () => {
    const hub = new CollabHub()
    const a = new CollabSession<TOp>(new MemoryTransport(hub), new TextAdapter(), { room: 'p', user: { name: 'Ann' } })
    const b = new CollabSession<TOp>(new MemoryTransport(hub), new TextAdapter(), { room: 'p', user: { name: 'Bob' } })
    await settle([a, b])
    a.setPresence({ at: 3 })
    await sleep(120)
    const ann = [...b.peers.values()].find((p) => p.name === 'Ann')
    expect(ann?.presence).toEqual({ at: 3 })
    expect(ann?.color).toBeTruthy()
    a.close()
    await sleep(20)
    expect([...b.peers.values()].some((p) => p.name === 'Ann')).toBe(false)
    b.close()
  })
})

describe('a session or a room that stops', () => {
  /** a transport the test speaks for the hub on */
  class Scripted implements Transport {
    onMessage?: (msg: HubMsg) => void
    onStatus?: (s: 'connecting' | 'open' | 'closed') => void
    sent: ClientMsg[] = []
    connect() {
      queueMicrotask(() => this.onStatus?.('open'))
    }
    send(m: ClientMsg) {
      this.sent.push(m)
    }
    close() {}
  }
  const start = async () => {
    const t = new Scripted()
    const s = new CollabSession<TOp>(t, new TextAdapter(), { room: 'r', user: { name: 'x' } })
    const seen: string[] = []
    s.on('status', (st) => seen.push(st))
    s.on('error', () => {})
    await sleep(1)
    return { t, s, seen }
  }
  const batch = (seq: number, base = seq - 1): HubMsg & { t: 'batch' } => ({ t: 'batch', b: { seq, site: 9, base, id: `b${seq}`, ops: [{ t: 'ins', at: 0, s: 'x' }], time: 0 } })

  test('a welcome whose batches cannot be applied leaves the session stopped: it is not live again', async () => {
    const { t, s, seen } = await start()
    // batch 3 without 1 and 2: some were missed
    t.onMessage!({ t: 'welcome', site: 1, seq: 3, from: 0, log: [batch(3).b], peers: [] })
    await s.idle()
    expect(s.status).toBe('error')
    expect(s.error).toContain('Missed operations')
    // (it went on to 'live': the document stayed editable, and what was typed was no longer the room's)
    expect(seen).not.toContain('live')
    expect(t.sent.filter((m) => m.t === 'ops')).toEqual([])
  })

  test('a call that waits for the hub is answered when the session stops or closes', async () => {
    const quiet = console.error
    console.error = () => {}
    try {
      const a = await start()
      a.t.onMessage!({ t: 'welcome', site: 1, seq: 0, from: 0, log: [], peers: [] })
      await a.s.idle()
      expect(a.s.status).toBe('live')
      // `clear` is applied once the hub has sequenced it
      const stopped = a.s.submit({ t: 'clear' }).then(() => 'answered', (e: Error) => e.message)
      await a.s.idle()
      a.t.onMessage!({ t: 'error', message: 'Room was reset' })
      expect(await stopped).toBe('Room was reset')

      const b = await start()
      b.t.onMessage!({ t: 'welcome', site: 1, seq: 0, from: 0, log: [], peers: [] })
      await b.s.idle()
      const closed = b.s.submit({ t: 'clear' }).then(() => 'answered', (e: Error) => e.message)
      await b.s.idle()
      b.s.close()
      expect(await closed).toBe('Collaboration closed')
      // and one made after that
      expect(await b.s.submit({ t: 'clear' }).then(() => 'answered', (e: Error) => e.message)).toBe('Collaboration closed')
    } finally {
      console.error = quiet
    }
  })

  const joined = async (hub: CollabHub, opts?: { readOnly?: boolean }) => {
    const got: HubMsg[] = []
    const conn = hub.connect((m) => got.push(m), opts)
    conn.receive({ t: 'hello', room: 'r', user: { name: 'x' } })
    await sleep(1)
    return { conn, got, last: () => got.at(-1) }
  }
  const ops = (id: string, base: number): ClientMsg => ({ t: 'ops', id, base, ops: [{ t: 'ins', at: 0, s: id }] })

  test('the hub refuses ops based further back than the others can merge: the sender stops, not the room', async () => {
    const stored: string[] = []
    const hub = new CollabHub({ maxBehind: 3, onBatch: (_room, b) => stored.push(b.id) })
    const a = await joined(hub)
    const b = await joined(hub)
    for (let i = 1; i <= 5; i++) a.conn.receive(ops(`a${i}`, i - 1))
    b.conn.receive(ops('old', 0))
    expect(b.last()).toEqual({ t: 'error', message: 'Operation is too old to merge; reopen the document' })
    expect(hub.rooms.get('r')!.seq).toBe(5)
    expect(a.got.some((m) => m.t === 'batch' && m.b.id === 'old')).toBe(false)
    // within reach: sequenced
    b.conn.receive(ops('near', 3))
    expect(stored).toEqual(['a1', 'a2', 'a3', 'a4', 'a5', 'near'])
    // below what the room still has, after a snapshot dropped the batches before it
    const room = hub.rooms.get('r')!
    room.start = 5
    room.log = room.log.filter((x) => x.seq > 5)
    b.conn.receive(ops('gone', 4))
    expect(b.last()).toEqual({ t: 'error', message: 'Operation is too old to merge; reopen the document' })
    expect(room.seq).toBe(6)
  })

  test('a connection that reads sends no ops; a room that was reset takes none from those who were in it', async () => {
    const stored: string[] = []
    const hub = new CollabHub({ onBatch: (_room, b) => stored.push(b.id) })
    const writer = await joined(hub)
    const reader = await joined(hub, { readOnly: true })
    reader.conn.receive(ops('r1', 0))
    expect(reader.last()).toEqual({ t: 'error', message: 'This connection cannot edit the document' })
    expect(stored).toEqual([])
    // where it is, is still told to the others
    reader.conn.receive({ t: 'presence', data: { at: 1 } })
    expect(writer.last()).toMatchObject({ t: 'presence', data: { at: 1 } })
    writer.conn.receive(ops('w1', 0))
    expect(stored).toEqual(['w1'])
    // a new base file: the room starts again, and what its old connections send is not numbered into the new one
    hub.reset('r')
    const next = await joined(hub)
    writer.conn.receive(ops('w2', 1))
    expect(writer.last()).toEqual({ t: 'error', message: 'Room was reset' })
    expect(stored).toEqual(['w1'])
    expect(hub.rooms.get('r')!.seq).toBe(0)
    next.conn.receive(ops('n1', 0))
    expect(stored).toEqual(['w1', 'n1'])
  })
})
