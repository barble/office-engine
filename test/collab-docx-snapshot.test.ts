/**
 * DOCX snapshots: the upload and the operations that bring it to the room's document (`Snapshot.init`, worked out by
 * `compact`). A copy that joins from one opens the upload, applies them (the hub's welcome), then the batches after.
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab, type Collab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { docxHost, docxWritten } from '../src/collab/docx-host'
import { CollabHub } from '../src/collab/hub'
import type { HubMsg, Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import type { Block, Paragraph } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { paraSpec } from '../src/core/docx/spec'
import { opEnter, opInsert } from '../src/react/edit/input'
import { plen, runsText, type RRun } from '../src/react/edit/rich'

const SAMPLE = `${import.meta.dir}/../playground/public/samples/sample.docx`
const upload = () => Bun.file(SAMPLE) as unknown as Blob
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

type Copy = Awaited<ReturnType<typeof join>>

async function join(hub: CollabHub, name: string, base = 0, src: Blob = upload()) {
  const client = await DocumentClient.open(src, { worker: false })
  const host = await docxHost(client)
  const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'd', user: { name }, base })
  for (let i = 0; i < 300 && collab.status !== 'live' && collab.status !== 'error'; i++) await sleep(10)
  return { client, host, collab }
}

async function settle(cs: Collab[]) {
  for (let i = 0; i < 300; i++) {
    await sleep(10)
    await Promise.all(cs.map((c) => c.session.idle()))
    if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

const text = (blocks: Block[]): string[] =>
  blocks.flatMap((b) => (b.t === 'p' ? [`${b.pid}|${b.sid ?? ''}|${runsText(b.runs as RRun[])}`] : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => text(c.blocks))) : []))

async function fingerprint(x: Copy) {
  await x.collab.session.idle()
  await docxWritten(x.host)
  return x.client.direct('collab.digest')
}

/** types `s` at the end of the `nth` editable top-level paragraph, then Enter and `after` when given */
function typeIn(x: Copy, nth: number, s: string, after?: string) {
  const st = x.host.st
  const at = st.blocks.map((b, i) => [b, i] as const).filter(([b]) => b.t === 'p' && b.pid !== undefined && !b.ro)[nth][1]
  const caret = (o: number) => ({ a: { pa: String(at), o }, f: { pa: String(at), o } })
  const end = () => plen((st.blocks[at] as Paragraph).runs as RRun[])
  opInsert(x.host.editor, caret(end()), s)
  if (after === undefined) return
  opEnter(x.host.editor, caret(end()))
  const next = { a: { pa: String(at + 1), o: 0 }, f: { pa: String(at + 1), o: 0 } }
  opInsert(x.host.editor, next, after)
}

/** a room with history, and its snapshot as a server takes it (stored, then sent: through the codec) */
async function room() {
  const hub = new CollabHub()
  const a = await join(hub, 'Ann')
  const b = await join(hub, 'Bob')
  typeIn(a, 0, ' alpha', 'beta line')
  typeIn(b, 3, ' gamma')
  await settle([a.collab, b.collab])
  typeIn(b, 1, ' delta', 'epsilon line')
  await settle([a.collab, b.collab])
  const server = await DocumentClient.open(upload(), { worker: false })
  const snap = decode<Snapshot>(encode(await compact(server, { batches: hub.rooms.get('d')!.log })))
  const saved = await server.call('save')
  server.destroy()
  expect(hub.snapshot('d', snap)).toBe(true)
  return { hub, a, b, snap, saved }
}

describe('DOCX snapshots', () => {
  test('a copy that joins from a snapshot opens the upload, is brought to the snapshot by its `init` and goes on with the room', async () => {
    const { hub, a, b, snap } = await room()
    expect(snap.seq).toBe(hub.rooms.get('d')!.published)
    expect(snap.init!.length).toBeGreaterThan(0)
    expect(snap.origin).toBe(await (async () => {
      const fresh = await DocumentClient.open(upload(), { worker: false })
      await docxHost(fresh)
      const d = (await fresh.direct('collab.digest')) ?? undefined
      fresh.destroy()
      return d
    })())
    // edits after the snapshot: the newcomer gets them as batches
    typeIn(a, 2, ' zeta')
    await settle([a.collab, b.collab])
    const c = await join(hub, 'Cy', snap.seq)
    expect(c.collab.status).toBe('live')
    await settle([a.collab, b.collab, c.collab])
    expect(text(c.host.st.blocks)).toEqual(text(a.host.st.blocks))
    expect(await fingerprint(c)).toBe(await fingerprint(a))
    // and edits made on it, and on the others, land the same everywhere
    typeIn(c, 0, ' eta', 'theta line')
    typeIn(a, 0, ' iota')
    await settle([a.collab, b.collab, c.collab])
    expect(text(c.host.st.blocks)).toEqual(text(a.host.st.blocks))
    expect(text(b.host.st.blocks)).toEqual(text(a.host.st.blocks))
    const [da, db, dc] = await Promise.all([a, b, c].map(fingerprint))
    expect(new Set([da, db, dc]).size).toBe(1)
    for (const x of [a, b, c]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 60_000)

  test('a snapshot taken from a snapshot (its `init`, then the batches after it) is the room too', async () => {
    const { hub, a, b, snap } = await room()
    typeIn(a, 4, ' kappa', 'lambda line')
    typeIn(b, 0, ' mu')
    await settle([a.collab, b.collab])
    const server = await DocumentClient.open(upload(), { worker: false })
    const next = decode<Snapshot>(encode(await compact(server, { from: snap, batches: hub.rooms.get('d')!.log })))
    expect(await server.direct('collab.digest')).toBe(await fingerprint(a))
    server.destroy()
    expect(next.seq).toBeGreaterThan(snap.seq)
    expect(next.origin).toBe(snap.origin)
    expect(hub.snapshot('d', next)).toBe(true)
    const c = await join(hub, 'Cy', next.seq)
    await settle([a.collab, b.collab, c.collab])
    expect(text(c.host.st.blocks)).toEqual(text(a.host.st.blocks))
    expect(await fingerprint(c)).toBe(await fingerprint(a))
    for (const x of [a, b, c]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 60_000)

  test("a copy that opened the snapshot's own file (not the upload) stops instead of having `init` applied twice", async () => {
    const { hub, a, b, snap, saved } = await room()
    const wrong = await join(hub, 'Dee', snap.seq, saved)
    expect(wrong.collab.status).toBe('error')
    expect(wrong.collab.session.error).toContain("open the room's base file")
    // nothing of it reached the room
    typeIn(a, 0, ' nu')
    await settle([a.collab, b.collab])
    expect(text(b.host.st.blocks)).toEqual(text(a.host.st.blocks))
    for (const x of [a, b, wrong]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 60_000)

  test('`fresh`: a snapshot whose `init` does not give the document is not taken (a copy whose worker went out of step with its model)', async () => {
    const { hub, a, b } = await room()
    const log = hub.rooms.get('d')!.log
    const open = () => DocumentClient.open(upload(), { worker: false })
    // the history as it is: checked, taken
    const ok = await open()
    expect((await compact(ok, { batches: log, fresh: open })).init!.length).toBeGreaterThan(0)
    ok.destroy()
    // the document it built holds what its model does not (the file it saves is not the one it shows: its worker went
    // out of step once the history was applied): the operations worked out from the model would give another document
    // to whoever joins
    const off = await open()
    const host = await docxHost(off)
    const p = host.st.blocks.find((x): x is Paragraph => x.t === 'p' && x.pid !== undefined && !x.ro)!
    const direct = off.direct.bind(off) as (m: string, ...a: unknown[]) => Promise<unknown>
    let digests = 0
    off.direct = (async (m: string, ...a: unknown[]) => {
      // (the second fingerprint is the one of the document built: the stray write goes in just before it)
      if (m === 'collab.digest' && ++digests === 2) await direct('docx.edit', { anchor: p.pid!, list: [paraSpec([{ ...p, runs: [{ t: 'text', text: 'stray', s: {} }], edited: true }])] })
      return direct(m, ...a)
    }) as typeof off.direct
    await expect(compact(off, { batches: log, fresh: open })).rejects.toThrow("the snapshot's init gives another document")
    off.destroy()
    // a copy of another file than the upload is refused before anything is compared
    const saved = await (await (async () => {
      const c = await open()
      await compact(c, { batches: log })
      return c
    })()).call('save')
    const wrong = await open()
    await expect(compact(wrong, { batches: log, fresh: () => DocumentClient.open(saved, { worker: false }) })).rejects.toThrow("open the room's base file")
    wrong.destroy()
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 60_000)

  test('a client that cannot apply `init` is refused the snapshot, and given no site', async () => {
    const { hub, a, b, snap } = await room()
    const peers = hub.rooms.get('d')!.peers.size
    const got: HubMsg[] = []
    const conn = hub.connect((m) => got.push(m))
    conn.receive({ t: 'hello', room: 'd', user: { name: 'old' }, base: snap.seq })
    for (let i = 0; i < 100 && !got.length; i++) await sleep(5)
    expect(got).toEqual([{ t: 'error', message: 'This shared document needs a newer version of the editor' }])
    expect(hub.rooms.get('d')!.peers.size).toBe(peers)
    // from the upload (seq 0), the whole history: as before
    const got0: HubMsg[] = []
    hub.connect((m) => got0.push(m)).receive({ t: 'hello', room: 'd', user: { name: 'old' } })
    for (let i = 0; i < 100 && !got0.length; i++) await sleep(5)
    expect(got0[0]).toMatchObject({ t: 'welcome', from: 0 })
    expect((got0[0] as Extract<HubMsg, { t: 'welcome' }>).init).toBeUndefined()
    conn.close()
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 60_000)

  test('a copy that reconnects is not sent `init` again', async () => {
    const { hub, a, b, snap } = await room()
    const c = await join(hub, 'Cy', snap.seq)
    await settle([a.collab, b.collab, c.collab])
    const sent: HubMsg[] = []
    const t = (c.collab.session as unknown as { transport: MemoryTransport }).transport
    const on = t.onMessage!
    t.onMessage = (m) => {
      sent.push(m)
      on(m)
    }
    t.close()
    typeIn(a, 0, ' xi')
    await settle([a.collab, b.collab])
    t.connect()
    await settle([a.collab, b.collab, c.collab])
    const welcome = sent.find((m) => m.t === 'welcome') as Extract<HubMsg, { t: 'welcome' }>
    expect(welcome).toBeDefined()
    expect(welcome.init).toBeUndefined()
    expect(text(c.host.st.blocks)).toEqual(text(a.host.st.blocks))
    expect(await fingerprint(c)).toBe(await fingerprint(a))
    for (const x of [a, b, c]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 60_000)
})
