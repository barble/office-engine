/**
 * The divergence check end to end, through the engine (`collab.digest`) and the adapters: copies that applied the same
 * operations report equal fingerprints and keep working; a copy changed behind the room's back is told it went out of
 * step and stops, the others carry on.
 */
import { describe, expect, test } from 'bun:test'
import { CollabHub } from '../src/collab/hub'
import { startCollab, type Collab } from '../src/collab'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'

const S = (n: string) => `${import.meta.dir}/../playground/public/samples/${n}`
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

interface Copy {
  name: string
  client: DocumentClient
  collab: Collab
  diverged: number[]
}

async function open(hub: CollabHub, kind: 'xlsx' | 'pptx', name: string, latency: number): Promise<Copy> {
  const client = await DocumentClient.open(Bun.file(S(`sample.${kind}`)) as unknown as Blob, { worker: false })
  if (kind === 'xlsx') await client.call('xlsx.load', 0)
  const collab = startCollab(client, { transport: new MemoryTransport(hub, () => latency), room: kind, user: { name }, digestDelay: 20 })
  const copy: Copy = { name, client, collab, diverged: [] }
  collab.on('diverged', (seq) => copy.diverged.push(seq))
  return copy
}

async function settle(cs: Copy[]) {
  for (let i = 0; i < 300; i++) {
    await sleep(10)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

/** waits past the quiet time, for the fingerprints to be reported and compared */
async function compared(cs: Copy[]) {
  for (let i = 0; i < 40; i++) {
    await sleep(20)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
  }
}

const close = (cs: Copy[]) => {
  for (const c of cs) {
    c.collab.close()
    c.client.destroy()
  }
}

describe('collab: divergence check through the engine', () => {
  test('xlsx: equal copies carry on; a copy changed behind the room is stopped, the others are not', async () => {
    const hub = new CollabHub()
    const cs = [await open(hub, 'xlsx', 'A', 2), await open(hub, 'xlsx', 'B', 5), await open(hub, 'xlsx', 'C', 9)]
    await settle(cs)
    const [a, b, c] = cs
    await a.client.call('xlsx.set', 0, [{ r: 3, c: 3, input: 'from A' }])
    await b.client.call('xlsx.set', 0, [{ r: 4, c: 3, input: '42' }])
    await b.client.call('xlsx.format', 0, { r0: 4, c0: 3, r1: 4, c1: 3 }, { b: true })
    await settle(cs)
    await compared(cs)
    expect(cs.map((x) => x.diverged)).toEqual([[], [], []])
    expect(cs.map((x) => x.collab.status)).toEqual(['live', 'live', 'live'])
    const d = await Promise.all(cs.map((x) => x.client.direct('collab.digest')))
    expect(d[0]).toMatch(/^[0-9a-f]{16}$/)
    expect(new Set(d).size).toBe(1)

    // C's copy changed without the room knowing (a bug, a stray write): the next shared change shows it
    await c.client.direct('xlsx.set', 0, [{ r: 9, c: 9, input: 'stray' }])
    await a.client.call('xlsx.set', 0, [{ r: 5, c: 3, input: 'next' }])
    await compared(cs)
    expect(c.diverged.length).toBe(1)
    expect(c.collab.status).toBe('error')
    expect(a.diverged).toEqual([])
    expect(b.diverged).toEqual([])
    expect([a.collab.status, b.collab.status]).toEqual(['live', 'live'])
    // and the others keep working together
    await b.client.call('xlsx.set', 0, [{ r: 6, c: 3, input: 'after' }])
    await settle([a, b])
    close(cs)
  }, 30000)

  test('pptx: equal copies carry on; a copy changed behind the room is stopped', async () => {
    const hub = new CollabHub()
    const cs = [await open(hub, 'pptx', 'A', 3), await open(hub, 'pptx', 'B', 6), await open(hub, 'pptx', 'C', 1)]
    await settle(cs)
    const [a, b, c] = cs
    await a.client.call('pptx.shapes', 0, [{ op: 'insert', kind: 'rect', box: { x: 10, y: 10, w: 50, h: 50 } }])
    await b.client.call('pptx.shapes', 1, [{ op: 'insert', kind: 'ellipse', box: { x: 100, y: 10, w: 50, h: 50 } }])
    await settle(cs)
    await compared(cs)
    expect(cs.map((x) => x.diverged)).toEqual([[], [], []])
    const d = await Promise.all(cs.map((x) => x.client.direct('collab.digest')))
    expect(new Set(d).size).toBe(1)

    await c.client.direct('pptx.shapes', 0, [{ op: 'insert', kind: 'rect', box: { x: 300, y: 300, w: 20, h: 20 } }])
    await a.client.call('pptx.shapes', 1, [{ op: 'insert', kind: 'rect', box: { x: 200, y: 200, w: 20, h: 20 } }])
    await compared(cs)
    expect(c.diverged.length).toBe(1)
    expect(c.collab.status).toBe('error')
    expect([a.diverged, b.diverged]).toEqual([[], []])
    close(cs)
  }, 30000)
})
