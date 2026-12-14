/**
 * The divergence check end to end, through the engine (`collab.digest`) and the adapters: copies that applied the same
 * operations report equal fingerprints and keep working; a copy changed behind the room's back is told it went out of
 * step and stops, the others carry on.
 */
import { describe, expect, test } from 'bun:test'
import { CollabHub } from '../src/collab/hub'
import { compact, startCollab, type Collab } from '../src/collab'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { registerHost } from '../src/collab/hosts'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opInsert } from '../src/react/edit/input'
import { paraSpec } from '../src/core/docx/spec'
import type { Paragraph } from '../src/core/docx/types'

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

/** a DOCX copy with its editor (no view), in room `docx`; it reports fingerprints soon after a change */
async function openDocx(hub: CollabHub, name: string, latency: number) {
  const client = await DocumentClient.open(Bun.file(S('sample.docx')) as unknown as Blob, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  const done = new Promise<void>((r) => client.on('docx:done', () => r()))
  void client.call('docx.start')
  await done
  const editor = new DocxEditor(client, st, () => {})
  registerHost(client, 'docx', { editor, st })
  const collab = startCollab(client, { transport: new MemoryTransport(hub, () => latency), room: 'docx', user: { name }, digestDelay: 20 })
  const copy = { name, client, collab, diverged: [] as number[], editor, st }
  collab.on('diverged', (seq) => copy.diverged.push(seq))
  return copy
}

/** the caret at the start of the paragraph of `x` that starts with `text` */
const at = (x: { st: DocState }, text: string) => {
  const bi = x.st.blocks.findIndex((p) => p.t === 'p' && !p.ro && p.pid !== undefined && (p as Paragraph).runs.some((r) => r.t === 'text' && r.text.startsWith(text)))
  return { a: { pa: String(bi), o: 0 }, f: { pa: String(bi), o: 0 } }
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

  test('docx: equal copies carry on, whatever order their edits came in; a copy changed behind the room is stopped', async () => {
    const hub = new CollabHub()
    const cs = [await openDocx(hub, 'A', 2), await openDocx(hub, 'B', 7), await openDocx(hub, 'C', 4)]
    await settle(cs)
    const [a, b, c] = cs
    // the three type at once, two in the same paragraph, and one makes a word bold
    opInsert(a.editor, at(a, 'This document'), 'A says: ')
    opInsert(b.editor, at(b, 'This document'), 'B says: ')
    opInsert(c.editor, at(c, 'Revenue grew'), 'C: ')
    b.editor.input.lastSel = { ...at(b, 'Two new'), f: { ...at(b, 'Two new').f, o: 3 } }
    b.editor.toggle('b')
    await settle(cs)
    await compared(cs)
    expect(cs.map((x) => x.diverged)).toEqual([[], [], []])
    expect(cs.map((x) => x.collab.status)).toEqual(['live', 'live', 'live'])
    const d = await Promise.all(cs.map((x) => x.client.direct('collab.digest')))
    expect(d[0]).toMatch(/^[0-9a-f]{32}$/)
    expect(new Set(d).size).toBe(1)

    // C's copy changed without the room knowing (a bug, a stray write): the next shared change shows it
    const p = c.st.blocks.find((x) => x.t === 'p' && x.runs.some((r) => r.t === 'text' && r.text.startsWith('Customer churn'))) as Paragraph
    await c.client.direct('docx.edit', { anchor: p.pid!, list: [paraSpec([{ ...p, runs: [{ t: 'text', text: 'stray', s: {} }], edited: true }])] })
    opInsert(a.editor, at(a, 'Expand to'), 'next ')
    await compared(cs)
    expect(c.diverged.length).toBe(1)
    expect(c.collab.status).toBe('error')
    expect([a.diverged, b.diverged]).toEqual([[], []])
    expect([a.collab.status, b.collab.status]).toEqual(['live', 'live'])
    close(cs)
  }, 30000)

  test('docx: two copies that differ, no majority: the arbiter builds the room’s document from the upload and its history, and only the copy unlike it is told', async () => {
    const asked: number[] = []
    const hub: CollabHub = new CollabHub({
      // as the server does: the uploaded file + the room's batches up to `seq`, applied with no view
      arbiter: async (_room, seq) => {
        asked.push(seq)
        const server = await DocumentClient.open(Bun.file(S('sample.docx')) as unknown as Blob, { worker: false })
        try {
          await compact(server, { batches: hub.rooms.get('docx')!.log.filter((b) => b.seq <= seq) })
          return (await server.call('collab.digest')) ?? undefined
        } finally {
          server.destroy()
        }
      },
    })
    const cs = [await openDocx(hub, 'A', 3), await openDocx(hub, 'C', 5)]
    await settle(cs)
    const [a, c] = cs
    opInsert(a.editor, at(a, 'This document'), 'A says: ')
    await settle(cs)
    await compared(cs)
    expect(cs.map((x) => x.diverged)).toEqual([[], []])
    // C's copy changed without the room knowing; one copy each way: no majority, the arbiter settles it
    const p = c.st.blocks.find((x) => x.t === 'p' && x.runs.some((r) => r.t === 'text' && r.text.startsWith('Customer churn'))) as Paragraph
    await c.client.direct('docx.edit', { anchor: p.pid!, list: [paraSpec([{ ...p, runs: [{ t: 'text', text: 'stray', s: {} }], edited: true }])] })
    opInsert(a.editor, at(a, 'Expand to'), 'next ')
    await compared(cs)
    expect(asked.length).toBeGreaterThan(0)
    expect(c.diverged.length).toBe(1)
    expect(c.collab.status).toBe('error')
    expect(a.diverged).toEqual([])
    expect(a.collab.status).toBe('live')
    close(cs)
  }, 30000)
})
