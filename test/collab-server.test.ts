/** The reference server end to end: directory storage, snapshots, restart, version history. */
import { afterAll, describe, expect, test } from 'bun:test'
import { existsSync, mkdtempSync, readdirSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { startCollab, type Collab } from '../src/collab'
import { docxHost, docxWritten } from '../src/collab/docx-host'
import type { Paragraph } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { opInsert } from '../src/react/edit/input'
import { plen, runsText, type RRun } from '../src/react/edit/rich'

const SAMPLE = `${import.meta.dir}/../playground/public/samples/sample.xlsx`
const DOCX = `${import.meta.dir}/../playground/public/samples/sample.docx`
const ROOT = mkdtempSync(join(tmpdir(), 'oe-collab-'))
const DATA = join(ROOT, 'data')
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
let server: ReturnType<typeof Bun.spawn> | null = null

afterAll(async () => {
  server?.kill()
  // (gone before its data is: a snapshot it is taking would not find its files)
  await server?.exited
  rmSync(ROOT, { recursive: true, force: true })
})

async function start(port: number) {
  server?.kill()
  await server?.exited
  server = Bun.spawn(['bun', 'scripts/collab-server.ts'], {
    cwd: `${import.meta.dir}/..`,
    env: { ...process.env, PORT: String(port), DATA, SNAPSHOT_EVERY: '3' },
    stdout: 'ignore',
    stderr: 'inherit',
  })
  for (let i = 0; i < 100; i++) {
    try {
      if ((await fetch(`http://localhost:${port}`)).ok) return `http://localhost:${port}`
    } catch {
      // not listening yet
    }
    await sleep(50)
  }
  throw new Error('collab server did not start')
}

async function enter(http: string, name: string) {
  const { snapshot } = (await (await fetch(`${http}/rooms/r1`)).json()) as { snapshot: number }
  const client = await DocumentClient.open(`${http}/rooms/r1/file?base=${snapshot}`, { worker: false })
  await client.call('xlsx.load', 0)
  await sleep(30)
  const collab = startCollab(client, { transport: http.replace('http', 'ws') + '/collab', room: 'r1', user: { name }, base: snapshot })
  for (let i = 0; i < 300 && collab.status !== 'live'; i++) await sleep(10)
  expect(collab.status).toBe('live')
  return { client, collab, snapshot }
}

async function settle(cs: Collab[]) {
  for (let i = 0; i < 300; i++) {
    if (cs.every((c) => c.pending === 0) && new Set(cs.map((c) => c.session.rev)).size === 1) return
    await sleep(10)
  }
  throw new Error('did not settle')
}

/** column J of rows 0..n-1 */
async function colJ(client: DocumentClient, n: number) {
  const b = await client.call('xlsx.block', 0, 0, n)
  return Array.from({ length: n }, (_, r) => b.rows.find((x) => x.r === r)?.cells.find((c) => c[0] === 9)?.[1])
}

describe('reference collab server', () => {
  test('edits are stored as an op log, snapshotted, survive a restart and form a version history', async () => {
    const port = 19_000 + Math.floor(Math.random() * 1000)
    let http = await start(port)
    const put = await fetch(`${http}/rooms/r1/file`, { method: 'PUT', body: Bun.file(SAMPLE), headers: { 'X-File-Name': 'sample.xlsx' } })
    expect(await put.json()).toMatchObject({ room: 'r1', seq: 0 })

    const a = await enter(http, 'Ann')
    const b = await enter(http, 'Bob')
    for (let i = 0; i < 8; i++) {
      await (i % 2 ? b : a).client.call('xlsx.set', 0, [{ r: i, c: 9, input: `v${i}` }])
      await settle([a.collab, b.collab])
    }
    const want = await colJ(a.client, 9)
    expect(want).toEqual(['v0', 'v1', 'v2', 'v3', 'v4', 'v5', 'v6', 'v7', undefined])
    expect(await colJ(b.client, 9)).toEqual(want)
    for (const p of [a, b]) {
      p.collab.close()
      p.client.destroy()
    }
    // the last editor left: an idle snapshot catches up with every edit
    let meta: { seq: number; snapshot: number } = { seq: -1, snapshot: -2 }
    for (let i = 0; i < 200 && meta.snapshot !== meta.seq; i++) {
      meta = await (await fetch(`${http}/rooms/r1`)).json()
      await sleep(50)
    }
    expect(meta).toMatchObject({ seq: 8, snapshot: 8 })

    // restart: rooms come back from the directory; a newcomer opens snapshot 8 and replays nothing
    http = await start(port + 1)
    const c = await enter(http, 'Cid')
    expect(c.snapshot).toBe(8)
    expect(c.collab.session.rev).toBe(8)
    expect(await colJ(c.client, 9)).toEqual(want)
    await c.client.call('xlsx.set', 0, [{ r: 8, c: 9, input: 'after restart' }])
    for (let i = 0; i < 100 && c.collab.pending; i++) await sleep(10)
    expect(c.collab.session.rev).toBe(9)

    const history = (await (await fetch(`${http}/rooms/r1/history`)).json()) as { seq: number; snapshots: { seq: number }[]; edits: { seq: number; user: string; time: number }[] }
    expect(history.seq).toBe(9)
    expect(history.snapshots.map((s) => s.seq)).toContain(0)
    expect(history.snapshots.map((s) => s.seq)).toContain(8)
    expect(history.edits.map((e) => e.seq)).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9])
    expect(new Set(history.edits.map((e) => e.user))).toEqual(new Set(['Ann', 'Bob', 'Cid']))
    expect(history.edits.every((e) => e.time > 0)).toBe(true)

    // any version: a snapshot, or one built on demand between snapshots
    for (const seq of [0, 5, 8]) {
      const res = await fetch(`${http}/rooms/r1/file?seq=${seq}`, { method: 'HEAD' })
      expect(res.headers.get('X-Collab-Seq')).toBe(String(seq))
      const old = await DocumentClient.open(`${http}/rooms/r1/file?seq=${seq}`, { worker: false })
      await old.call('xlsx.load', 0)
      await sleep(30)
      expect(await colJ(old, 9)).toEqual(want.map((v, i) => (i < seq ? v : undefined)))
      old.destroy()
    }
    expect((await fetch(`${http}/rooms/r1/file?seq=99`)).status).toBe(404)
    expect((await fetch(`${http}/rooms/missing`)).status).toBe(404)

    // room ids stay inside the data directory
    await fetch(`${http}/rooms/..%2F..%2Fescape/file`, { method: 'PUT', body: 'x' })
    expect(existsSync(join(ROOT, 'escape'))).toBe(false)
    expect(readdirSync(ROOT)).toEqual(['data'])
    c.collab.close()
    c.client.destroy()
  }, 60_000)

  test('a frame that is not of the protocol gets an error back; the server and its rooms go on', async () => {
    const http = await start(19_000 + Math.floor(Math.random() * 1000))
    const ws = new WebSocket(http.replace('http', 'ws') + '/collab')
    const got: { t: string; message?: string }[] = []
    ws.onmessage = (e) => got.push(JSON.parse(String(e.data)))
    await new Promise((r) => (ws.onopen = r))
    const frames = ['not json', 'null', '42', '{"t":"hello"}', '{"t":"hello","room":"r1","user":null}', '{"t":"ops","id":"x","base":0,"ops":"not-a-list"}']
    for (const f of frames) ws.send(f)
    for (let i = 0; i < 100 && got.length < frames.length; i++) await sleep(20)
    expect(got).toEqual(frames.map(() => ({ t: 'error', message: 'Malformed message' })))
    ws.close()
    // still there, and the room of the test before still opens and syncs
    expect(server!.exitCode).toBeNull()
    expect((await fetch(http)).ok).toBe(true)
    const a = await enter(http, 'Ann')
    const b = await enter(http, 'Bob')
    await a.client.call('xlsx.set', 0, [{ r: 20, c: 9, input: 'after' }])
    for (let i = 0; i < 200 && (await colJ(b.client, 21))[20] !== 'after'; i++) await sleep(20)
    expect((await colJ(b.client, 21))[20]).toBe('after')
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 60_000)

  test('a DOCX room is snapshotted too: a newcomer opens the upload (`file?base=`) and the welcome brings it there', async () => {
    const http = await start(19_000 + Math.floor(Math.random() * 1000))
    await fetch(`${http}/rooms/w1/file`, { method: 'PUT', body: Bun.file(DOCX), headers: { 'X-File-Name': 'sample.docx' } })
    const ws = http.replace('http', 'ws') + '/collab'
    const enterDocx = async (name: string, src: string, base: number) => {
      const client = await DocumentClient.open(src, { worker: false })
      const host = await docxHost(client)
      const collab = startCollab(client, { transport: ws, room: 'w1', user: { name }, base })
      for (let i = 0; i < 300 && collab.status !== 'live' && collab.status !== 'error'; i++) await sleep(10)
      return { client, host, collab }
    }
    const texts = (x: { host: { st: { blocks: unknown[] } } }) => (x.host.st.blocks as Paragraph[]).filter((b) => b.t === 'p').map((p) => runsText(p.runs as RRun[]))
    const a = await enterDocx('Ann', `${http}/rooms/w1/file?base=0`, 0)
    expect(a.collab.status).toBe('live')
    // edits one batch at a time: a snapshot every 3
    const first = a.host.st.blocks.findIndex((b) => b.t === 'p' && b.pid !== undefined && !b.ro)
    for (const word of [' one', ' two', ' three', ' four']) {
      const end = plen((a.host.st.blocks[first] as Paragraph).runs as RRun[])
      opInsert(a.host.editor, { a: { pa: String(first), o: end }, f: { pa: String(first), o: end } }, word)
      for (let i = 0; i < 300 && a.collab.pending; i++) await sleep(10)
    }
    let snapshot = 0
    for (let i = 0; i < 200 && snapshot < 3; i++) {
      snapshot = ((await (await fetch(`${http}/rooms/w1`)).json()) as { snapshot: number }).snapshot
      await sleep(50)
    }
    expect(snapshot).toBeGreaterThanOrEqual(3)
    // the file to open to join from it is the upload; the document at it, a file of its own (a download)
    const base = await fetch(`${http}/rooms/w1/file?base=${snapshot}`)
    expect(base.headers.get('X-Collab-Base')).toBe(String(snapshot))
    expect(new Uint8Array(await base.arrayBuffer())).toEqual(new Uint8Array(await Bun.file(DOCX).arrayBuffer()))
    const b = await enterDocx('Bob', `${http}/rooms/w1/file?base=${snapshot}`, snapshot)
    expect(b.collab.status).toBe('live')
    for (let i = 0; i < 300 && b.collab.session.rev !== a.collab.session.rev; i++) await sleep(10)
    expect(texts(b)).toEqual(texts(a))
    expect(texts(b)[first]).toEndWith(' one two three four')
    await Promise.all([a, b].map((x) => x.collab.session.idle().then(() => docxWritten(x.host))))
    expect(await b.client.direct('collab.digest')).toBe(await a.client.direct('collab.digest'))
    const at = await DocumentClient.open(`${http}/rooms/w1/file?seq=${snapshot}`, { worker: false })
    const atHost = await docxHost(at)
    expect(runsText((atHost.st.blocks[first] as Paragraph).runs as RRun[])).toContain(' one two three')
    at.destroy()
    // a version between snapshots: built from the upload, the snapshot's `init` and the batches after it
    const end = plen((a.host.st.blocks[first] as Paragraph).runs as RRun[])
    opInsert(a.host.editor, { a: { pa: String(first), o: end }, f: { pa: String(first), o: end } }, ' five')
    for (let i = 0; i < 300 && a.collab.pending; i++) await sleep(10)
    const now = a.collab.session.rev
    expect(((await (await fetch(`${http}/rooms/w1`)).json()) as { snapshot: number }).snapshot).toBeLessThan(now)
    const later = await DocumentClient.open(`${http}/rooms/w1/file?seq=${now}`, { worker: false })
    expect(runsText(((await docxHost(later)).st.blocks[first] as Paragraph).runs as RRun[])).toEndWith(' one two three four five')
    later.destroy()
    // a host that took that file to join from the snapshot is stopped (it would have the edits twice)
    const wrong = await enterDocx('Cid', `${http}/rooms/w1/file?seq=${snapshot}`, snapshot)
    expect(wrong.collab.status).toBe('error')
    for (const x of [a, b, wrong]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 60_000)

  test('two copies that differ: the server rebuilds the room from its log and stops only the copy unlike it', async () => {
    const http = await start(19_000 + Math.floor(Math.random() * 1000))
    await fetch(`${http}/rooms/d1/file`, { method: 'PUT', body: Bun.file(SAMPLE), headers: { 'X-File-Name': 'sample.xlsx' } })
    const join = async (name: string) => {
      const client = await DocumentClient.open(`${http}/rooms/d1/file?seq=0`, { worker: false })
      await client.call('xlsx.load', 0)
      const collab = startCollab(client, { transport: http.replace('http', 'ws') + '/collab', room: 'd1', user: { name }, digestDelay: 20 })
      const told: number[] = []
      collab.on('diverged', (seq) => told.push(seq))
      for (let i = 0; i < 300 && collab.status !== 'live'; i++) await sleep(10)
      expect(collab.status).toBe('live')
      return { client, collab, told }
    }
    const a = await join('Ann')
    const b = await join('Bob')
    await a.client.call('xlsx.set', 0, [{ r: 2, c: 9, input: 'shared' }])
    await settle([a.collab, b.collab])
    await sleep(200)
    expect([a.told, b.told]).toEqual([[], []])
    // Bob's copy changed behind the room's back: one each, no majority; the log says Ann's is the room's
    await b.client.direct('xlsx.set', 0, [{ r: 7, c: 9, input: 'stray' }])
    await a.client.call('xlsx.set', 0, [{ r: 3, c: 9, input: 'next' }])
    for (let i = 0; i < 300 && b.collab.status !== 'error'; i++) await sleep(20)
    expect(b.collab.status).toBe('error')
    expect(b.told.length).toBe(1)
    await sleep(200)
    expect(a.told).toEqual([])
    expect(a.collab.status).toBe('live')
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 60_000)
})
