/**
 * XLSX and PPTX snapshots: a copy that joins a room from a snapshot (the document saved at some point of the history,
 * and the batches after it) is the copy of one that was there from the start. What an operation needs is in the
 * operation (the paragraphs a text edit writes, what an operation taken back had changed, the part of a picture), and
 * what the store keeps of a comment is what the file gives back.
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab, type Collab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import type { DocComment } from '../src/core/comments'
import type { PParaSpec, SlideModel, TextBody } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { baseOf, prepareOf, type Format } from './collab-fuzz-lib'
import { book, rows } from './xlsx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

type Copy = { client: DocumentClient; collab: Collab }

async function join(format: Format, hub: CollabHub, name: string, src: Blob, base = 0): Promise<Copy> {
  const client = await DocumentClient.open(src, { worker: false })
  await prepareOf(format, client)
  const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name }, base })
  for (let i = 0; i < 300 && collab.status !== 'live' && collab.status !== 'error'; i++) await sleep(5)
  expect(collab.status).toBe('live')
  return { client, collab }
}

async function settle(cs: Copy[]) {
  for (let i = 0; i < 400; i++) {
    await sleep(5)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle: ' + cs.map((c) => `${c.collab.status} ${c.collab.session.error ?? ''}`).join(', '))
}

/** the room's snapshot as a server takes it (from its snapshot before, when it has one), and the file to join it from */
async function snapshot(format: Format, hub: CollabHub, upload: Blob, last?: { snap: Snapshot; file: Blob }) {
  const server = await DocumentClient.open(last?.file ?? upload, { worker: false })
  await prepareOf(format, server)
  const snap = decode<Snapshot>(encode(await compact(server, { ...(last ? { from: last.snap } : {}), batches: hub.rooms.get('r')!.log })))
  const file = await server.call('save')
  server.destroy()
  expect(hub.snapshot('r', snap)).toBe(true)
  return { snap, file }
}

/** every part of the file a copy saves, as text */
async function parts(c: Copy): Promise<Record<string, string>> {
  const zip = await ZipArchive.open(new BlobSource(await c.client.call('save')))
  const out: Record<string, string> = {}
  for (const e of zip.list()) if (!e.name.endsWith('/')) out[e.name] = Buffer.from(await zip.bytes(e.name)).toString('latin1')
  return out
}

/** the copies hold one document: the hub would tell them apart by their fingerprints, and they save the same file */
async function same(cs: Copy[]) {
  const digests = await Promise.all(cs.map((c) => c.client.direct('collab.digest')))
  expect(new Set(digests).size).toBe(1)
  const files = await Promise.all(cs.map(parts))
  for (const f of files.slice(1)) expect(f).toEqual(files[0])
}

describe('pptx: a copy that joined from a snapshot', () => {
  const upload = () => baseOf('pptx')
  const shapeText = async (c: Copy, slide: number, sid: number) => (((await c.client.call('pptx.slide', slide)) as SlideModel).els.find((e) => e.t === 'shape' && e.sid === sid) as { text: TextBody }).text
  /** the text as a view takes it up: by reference to the paragraphs and runs the model names */
  const spec = (t: TextBody): PParaSpec[] => t.paras.map((p) => ({ k: p.k, runs: p.runs.map((r) => ({ text: r.text, ...(r.src ? { src: r.src } : {}) })) }))

  async function room() {
    const hub = new CollabHub()
    const file = await upload()
    const a = await join('pptx', hub, 'Ann', file)
    const b = await join('pptx', hub, 'Bob', file)
    return { hub, file, a, b }
  }

  test('writes what the others write of a text that was edited before the snapshot and is edited again', async () => {
    const { hub, file, a, b } = await room()
    // slide 1, shape 3: five paragraphs. Ann keeps the last two, the first of them made bold.
    const t0 = spec(await shapeText(a, 1, 3))
    await a.client.call('pptx.setText', 1, 3, [{ ...t0[3], runs: [{ ...t0[3].runs[0], set: { b: true } }] }, t0[4]])
    await settle([a, b])
    const s = await snapshot('pptx', hub, file)
    const j = await join('pptx', hub, 'Joe', s.file, s.snap.seq)
    // each edits it again from the model of their own copy
    for (const [c, word] of [[a, 'again'], [j, 'too']] as const) {
      const t = spec(await shapeText(c, 1, 3))
      await c.client.call('pptx.setText', 1, 3, [{ ...t[0], runs: [...t[0].runs, { text: ` ${word}`, src: t[0].runs[0].src, set: { i: true } }] }, ...t.slice(1)])
      await settle([a, b, j])
    }
    const now = await shapeText(b, 1, 3)
    expect(now.paras[0].runs.map((r) => [r.text, !!r.b, !!r.i])).toEqual([[t0[3].runs[0].text, true, false], [' again', true, true], [' too', true, true]])
    await same([a, b, j])
  })

  test('takes back, with the others, an edit made before the snapshot', async () => {
    const { hub, file, a, b } = await room()
    const before = spec(await shapeText(a, 0, 2))
    await a.client.call('pptx.setText', 0, 2, [{ ...before[0], runs: [{ ...before[0].runs[0], text: 'A new title' }] }])
    const box = ((await a.client.call('pptx.slide', 2)) as SlideModel).els.find((e) => e.top !== undefined)!
    await a.client.call('pptx.shapes', 2, [{ op: 'delete', top: box.top! }])
    await settle([a, b])
    const s = await snapshot('pptx', hub, file)
    const j = await join('pptx', hub, 'Joe', s.file, s.snap.seq)
    await a.client.call('pptx.undo', false)
    await a.client.call('pptx.undo', false)
    await settle([a, b, j])
    expect((await shapeText(j, 0, 2)).paras[0].runs[0].text).toBe(before[0].runs[0].text)
    expect(((await j.client.call('pptx.slide', 2)) as SlideModel).els.some((e) => e.top === box.top)).toBe(true)
    await same([a, b, j])
    // and makes it again with them
    await a.client.call('pptx.undo', true)
    await settle([a, b, j])
    expect((await shapeText(j, 0, 2)).paras[0].runs[0].text).toBe('A new title')
    await same([a, b, j])
  })

  test('shows a picture inserted after the snapshot whose image was sent before it', async () => {
    const { hub, file, a, b } = await room()
    const png = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='), (ch) => ch.charCodeAt(0))
    const rid = await a.client.call('pptx.image', 0, png.buffer.slice(0), 'png')
    await settle([a, b])
    const s = await snapshot('pptx', hub, file)
    const j = await join('pptx', hub, 'Joe', s.file, s.snap.seq)
    await a.client.call('pptx.shapes', 0, [{ op: 'insert', kind: 'image', box: { x: 20, y: 20, w: 40, h: 40 }, rid }])
    await settle([a, b, j])
    const pic = ((await j.client.call('pptx.slide', 0)) as SlideModel).els.find((e) => e.t === 'pic')
    expect(pic).toBeDefined()
    await same([a, b, j])
  })

  test('holds the comments the others hold, and writes them as they do', async () => {
    const { hub, file, a, b } = await room()
    const slide = a.client.info.pptx!.slides[0].path
    const cm = (n: number, name: string, extra: Partial<DocComment>): DocComment => ({ id: `{AAAAAAA${n}-AAAA-4AAA-8AAA-AAAAAAAAAAA${n}}`, author: { name }, time: `2026-12-01T10:0${n}:00.${n}17Z`, text: `note ${n}`, ...extra })
    const first = cm(5, 'Zed', { at: { slide, x: 120.4, y: 80.7 } })
    await a.client.call('comments.set', first.id, first)
    await settle([a, b])
    const s = await snapshot('pptx', hub, file)
    const j = await join('pptx', hub, 'Joe', s.file, s.snap.seq)
    await same([a, b, j])
    // one made after it by somebody whose name sorts first, earlier on the clock; a reply; the first one resolved
    const second = cm(1, 'Ann', { at: { slide, x: 300, y: 40 } })
    await b.client.call('comments.set', second.id, second)
    const reply = cm(2, 'Joe', { parent: first.id })
    await j.client.call('comments.set', reply.id, reply)
    await a.client.call('comments.set', first.id, { ...first, done: true })
    await settle([a, b, j])
    expect((await j.client.direct('comments.list')).length).toBe(3)
    await same([a, b, j])
    // the comments gone, nothing of them is left in any of the files
    for (const id of [reply.id, second.id, first.id]) await b.client.call('comments.set', id, null)
    await settle([a, b, j])
    expect(Object.keys(await parts(j)).filter((n) => /comment|authors/i.test(n))).toEqual([])
    await same([a, b, j])
  })
})

describe('xlsx: a copy that joined from a snapshot', () => {
  const upload = () => baseOf('xlsx')
  const cell = async (c: Copy, sheet: number, r: number, col: number) => (await c.client.call('xlsx.cell', sheet, r, col))?.value ?? ''

  async function room() {
    const hub = new CollabHub()
    const file = await upload()
    const a = await join('xlsx', hub, 'Ann', file)
    const b = await join('xlsx', hub, 'Bob', file)
    return { hub, file, a, b }
  }

  test('takes back, with the others, what was done before the snapshot: cells, a format, a sort, a pane', async () => {
    const { hub, file, a, b } = await room()
    await a.client.call('xlsx.set', 0, [{ r: 1, c: 0, input: 'cherry' }, { r: 2, c: 1, input: '=B2*2' }])
    await a.client.call('xlsx.format', 0, { r0: 1, c0: 0, r1: 3, c1: 1 }, { b: true, numFmt: '0.00' })
    await a.client.call('xlsx.sheetOp', 1, { op: 'sort', range: { r0: 0, c0: 0, r1: 3, c1: 2 }, col: 1, desc: true })
    await a.client.call('xlsx.sheetOp', 0, { op: 'freeze', rows: 1, cols: 1 })
    await settle([a, b])
    expect([await cell(b, 0, 1, 0), await cell(b, 1, 0, 0)]).toEqual(['cherry', 'w'])
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    await same([a, b, j])
    for (let i = 0; i < 4; i++) {
      await a.client.call('xlsx.undo')
      await settle([a, b, j])
      await same([a, b, j])
    }
    expect([await cell(j, 0, 1, 0), await cell(j, 0, 2, 1), await cell(j, 1, 0, 0)]).toEqual(['apple', '2', 'x'])
    // and makes it again with them
    for (let i = 0; i < 4; i++) await a.client.call('xlsx.redo')
    await settle([a, b, j])
    expect([await cell(j, 0, 1, 0), await cell(j, 1, 0, 0)]).toEqual(['cherry', 'w'])
    await same([a, b, j])
  })

  test('holds the comments the others hold, and writes them as they do', async () => {
    const { hub, file, a, b } = await room()
    const [s1, s2] = a.client.info.xlsx!.sheets.map((x) => x.path)
    const cm = (n: number, name: string, extra: Partial<DocComment>): DocComment => ({ id: `{BBBBBBB${n}-BBBB-4BBB-8BBB-BBBBBBBBBBB${n}}`, author: { name }, time: `2026-12-01T10:0${n}:00.${n}17Z`, text: `note ${n}`, ...extra })
    // on the second sheet first: the file the newcomer opens has comment parts for that sheet only
    const first = cm(5, 'Zed', { at: { sheet: s2, r: 2, c: 1 } })
    await a.client.call('comments.set', first.id, first)
    await settle([a, b])
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    await same([a, b, j])
    const second = cm(1, 'Ann', { at: { sheet: s1, r: 0, c: 0 }, text: 'ask @Zed', mentions: [{ name: 'Zed' }] })
    await b.client.call('comments.set', second.id, second)
    const third = cm(3, 'Joe', { at: { sheet: s2, r: 0, c: 0 } })
    await j.client.call('comments.set', third.id, third)
    const reply = cm(2, 'Joe', { parent: first.id })
    await j.client.call('comments.set', reply.id, reply)
    await settle([a, b, j])
    expect((await j.client.direct('comments.list')).length).toBe(4)
    await same([a, b, j])
    // rows deleted under a thread take it away; the last comments gone, nothing of them is left
    await a.client.call('xlsx.sheetOp', 1, { op: 'deleteRows', at: 2, n: 1 })
    await settle([a, b, j])
    await same([a, b, j])
    for (const id of [second.id, third.id]) await b.client.call('comments.set', id, null)
    await settle([a, b, j])
    expect(Object.keys(await parts(j)).filter((n) => /comment|person|vml/i.test(n))).toEqual([])
    await same([a, b, j])
  })

  test('takes back a change of the rules of some cells with the rules of its own file, not at the places the sender\'s file has them', async () => {
    const hub = new CollabHub()
    const dv = (sqref: string, list: string, title: string) => `<dataValidation type="list" allowBlank="1" showErrorMessage="1" errorTitle="${title}" sqref="${sqref}"><formula1>"${list}"</formula1></dataValidation>`
    const file = await book({
      sheets: [{ name: 'S', rows: rows([['a', 'b', 'c'], ['x', 'y', 'z'], ['x', 'y', 'z'], ['x', 'y', 'z']]), tail: `<dataValidations count="3">${dv('A2:A4', 'x,q', 'first')}${dv('B2:B4', 'y,q', 'second')}${dv('C2:C4', 'z,q', 'third')}</dataValidations>` }],
    })
    const a = await join('xlsx', hub, 'Ann', file)
    const b = await join('xlsx', hub, 'Bob', file)
    // the first rule goes: in the file saved next, the second rule is the first
    await a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: 1, c0: 0, r1: 3, c1: 0 }, rule: null })
    await settle([a, b])
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    // the third rule goes too (the newcomer's file still has its element, at the place the second has in the upload)
    await a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: 1, c0: 2, r1: 3, c1: 2 }, rule: null })
    // a rule put on one cell of the second, then taken back
    await a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: 2, c0: 1, r1: 2, c1: 1 }, rule: { values: ['k'] } })
    await settle([a, b, j])
    expect((await j.client.call('xlsx.cell', 0, 2, 1))?.validation?.values).toEqual(['k'])
    await a.client.call('xlsx.undo')
    await settle([a, b, j])
    await same([a, b, j])
    // the file each of them saves gives every cell the rule it had
    for (const c of [a, j]) {
      const re = await DocumentClient.open(await c.client.call('save'), { worker: false })
      await prepareOf('xlsx', re)
      // (the rules come after the rows in the sheet: read once the sheet is read to its end)
      for (let i = 0; i < 200 && !(await re.call('xlsx.cell', 0, 1, 1))?.validation; i++) await sleep(5)
      expect((await re.call('xlsx.cell', 0, 2, 1))?.validation?.values).toEqual(['y', 'q'])
      expect((await re.call('xlsx.cell', 0, 2, 2))?.validation).toBeUndefined()
      expect((await re.call('xlsx.cell', 0, 2, 0))?.validation).toBeUndefined()
      // (the cell of the second rule is written as the second rule: not as the element the sender's place names here)
      const xml = Buffer.from(await (await ZipArchive.open(new BlobSource(await c.client.call('save')))).bytes('xl/worksheets/sheet1.xml')).toString()
      expect(xml.match(/errorTitle="second"/g)?.length).toBe(2)
      expect(xml).not.toContain('errorTitle="first"')
      expect(xml).not.toContain('errorTitle="third"')
      re.destroy()
    }
  })

  test('takes back a change of a filter that has a criterion kept as its file has it, which its own file has at another place', async () => {
    const hub = new CollabHub()
    // a filter with a custom criterion on its third column (the kind that is kept as read)
    const file = await book({
      sheets: [{
        name: 'S',
        rows: rows([['k', 'n', 'm'], ['a', 1, 5], ['b', 2, 6], ['a', 3, 7], ['c', 4, 8]]),
        tail: '<autoFilter ref="A1:C5"><filterColumn colId="2"><customFilters><customFilter operator="greaterThan" val="0"/></customFilters></filterColumn></autoFilter>',
      }],
    })
    const a = await join('xlsx', hub, 'Ann', file)
    const b = await join('xlsx', hub, 'Bob', file)
    // a column goes in before it: in the file saved next the criterion is the fourth column's
    await a.client.call('xlsx.sheetOp', 0, { op: 'insertCols', at: 1, n: 1 })
    await settle([a, b])
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    await same([a, b, j])
    // the values of the first column chosen, then that taken back
    await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: 0, shown: ['a'] })
    await settle([a, b, j])
    await same([a, b, j])
    await a.client.call('xlsx.undo')
    await settle([a, b, j])
    await same([a, b, j])
    const xml = Buffer.from(await (await ZipArchive.open(new BlobSource(await j.client.call('save')))).bytes('xl/worksheets/sheet1.xml')).toString()
    expect(xml).toContain('<filterColumn colId="3"><customFilters><customFilter operator="greaterThan" val="0"/></customFilters></filterColumn>')
    expect(xml).not.toContain('<filters')
  })

  test('a thread a sort moved does not come back onto a cell another thread took since', async () => {
    const { a, b } = await room()
    const sheet = a.client.info.xlsx!.sheets[1].path
    const cm = (n: number, r: number): DocComment => ({ id: `{DDDDDDD${n}-DDDD-4DDD-8DDD-DDDDDDDDDDD${n}}`, author: { name: 'Ann' }, time: '2026-12-01T10:00:00Z', text: `note ${n}`, at: { sheet, r, c: 0 } })
    await a.client.call('comments.set', cm(1, 1).id, cm(1, 1))
    // rows x, y, z, w by their numbers, the largest first: the row of the thread goes from the second place to the third
    await a.client.call('xlsx.sheetOp', 1, { op: 'sort', range: { r0: 0, c0: 0, r1: 3, c1: 2 }, col: 1, desc: true })
    await settle([a, b])
    const at = async (c: Copy) => Object.fromEntries((await c.client.direct('comments.list')).map((x) => [x.text, x.parent ?? (x.at as { r: number }).r]))
    expect(await at(b)).toEqual({ 'note 1': 2 })
    await b.client.call('comments.set', cm(3, 1).id, cm(3, 1))
    await settle([a, b])
    await a.client.call('xlsx.undo')
    await settle([a, b])
    // (two threads on one cell would be one thread and its answer once the file is read again)
    expect(await at(a)).toEqual({ 'note 1': 2, 'note 3': 1 })
    await same([a, b])
    const re = await DocumentClient.open(await a.client.call('save'), { worker: false })
    await prepareOf('xlsx', re)
    expect(await re.direct('collab.digest')).toBe(await a.client.direct('collab.digest'))
    re.destroy()
  })

  test('two threads set at once on one cell: the one the hub took first is the thread, the other answers it, everywhere', async () => {
    const { a, b } = await room()
    const sheet = a.client.info.xlsx!.sheets[0].path
    const cm = (n: number, name: string): DocComment => ({ id: `{CCCCCCC${n}-CCCC-4CCC-8CCC-CCCCCCCCCCC${n}}`, author: { name }, time: '2026-12-01T10:00:00Z', text: `note ${n}`, at: { sheet, r: 4, c: 2 } })
    // (neither has seen the other's when it sets its own)
    await Promise.all([a.client.call('comments.set', cm(1, 'Ann').id, cm(1, 'Ann')), b.client.call('comments.set', cm(2, 'Bob').id, cm(2, 'Bob'))])
    await settle([a, b])
    const list = await a.client.direct('comments.list')
    const root = list.find((c) => !c.parent)!
    expect(list.find((c) => c.parent)).toMatchObject({ parent: root.id })
    expect(list.filter((c) => !c.parent).length).toBe(1)
    await same([a, b])
  })
})

describe('operations from before they carried their content are applied by the copies that hold what they name', () => {
  test('xlsx: an operation taken back by its name alone', async () => {
    const c = await DocumentClient.open(await baseOf('xlsx'), { worker: false })
    await prepareOf('xlsx', c)
    const sheet = c.info.xlsx!.sheets[0].path
    await c.direct('collab.xlsx.apply', { t: 'set', id: '1.1.a', sheet, cells: [{ r: 1, c: 0, input: 'cherry' }] }, 'remote')
    expect((await c.call('xlsx.cell', 0, 1, 0))?.value).toBe('cherry')
    const { rec } = await c.direct('collab.xlsx.apply', { t: 'revert', id: '1.2.a', target: '1.1.a', which: 'prev' }, 'remote')
    expect(rec).not.toBeNull()
    expect((await c.call('xlsx.cell', 0, 1, 0))?.value).toBe('apple')
  })

  test('pptx: a text edit by reference, and taken back by its name alone', async () => {
    const c = await DocumentClient.open(await baseOf('pptx'), { worker: false })
    const slide = c.info.pptx!.slides[0].path
    const title = async () => (((await c.call('pptx.slide', 0)) as SlideModel).els.find((e) => e.t === 'shape' && e.sid === 2) as { text: TextBody }).text.paras[0].runs[0].text
    const was = await title()
    await c.direct('collab.pptx.apply', { t: 'text', id: '1.1.a', slide, sid: 2, paras: [{ k: 0, runs: [{ text: 'By reference', src: [0, 0] }] }] })
    expect(await title()).toBe('By reference')
    await c.direct('collab.pptx.apply', { t: 'revert', id: '1.2.a', target: '1.1.a', which: 'prev' })
    expect(await title()).toBe(was)
  })
})
