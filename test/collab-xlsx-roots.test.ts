/**
 * Spreadsheet collaboration: the divergence and data loss that came from records, undo and footprints that did not
 * say what an operation touched (see `docs/collaboration.md`). Each test is a case that forked two replicas or took
 * a collaborator's change away before the fix.
 */
import { describe, expect, test } from 'bun:test'
import { compact } from '../src/collab/compact'
import { CollabHub } from '../src/collab/hub'
import { startCollab, type Collab } from '../src/collab'
import { MemoryTransport } from '../src/collab/transport'
import { conflictsX, footprints, transformX, type XOp } from '../src/collab/xlsx-ops'
import { xlsxDigest, XlsxCollabWorker } from '../src/collab/xlsx-worker'
import { DocumentClient } from '../src/core/worker/client'
import { openSource } from '../src/core/source'
import type { XfSpec, XlsxEditor } from '../src/core/xlsx/editor'
import { joinCols } from '../src/core/xlsx/layout'
import { ZipArchive } from '../src/core/zip'
import { normalizeCommon } from './collab-fuzz-lib'

const S = (n: string) => `${import.meta.dir}/../playground/public/samples/${n}`
const file = (n: string) => Bun.file(S(n)) as unknown as Blob
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const SHEET = 'xl/worksheets/sheet1.xml'

async function open(hub: CollabHub, name: string, latency: number) {
  const client = await DocumentClient.open(file('sample.xlsx'), { worker: false })
  await client.call('xlsx.load', 0)
  await sleep(50)
  const collab = startCollab(client, { transport: new MemoryTransport(hub, () => latency), room: 'x', user: { name } })
  return { client, collab }
}

async function settle(cs: Collab[]) {
  for (let i = 0; i < 300; i++) {
    await sleep(10)
    await Promise.all(cs.map((c) => c.session.idle()))
    if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

async function part(client: DocumentClient, p: string) {
  const zip = await ZipArchive.open(await openSource(await client.call('save')))
  return new TextDecoder().decode(await zip.bytes(p))
}

/** a client's editor (it runs on this thread) */
const editor = (client: DocumentClient) => (client as unknown as { engine: { xed(): XlsxEditor } }).engine.xed()
const digest = (client: DocumentClient) => xlsxDigest(editor(client))

const tag = (xml: string, name: string) => xml.match(new RegExp(`<${name}\\b.*?</${name}>`, 's'))?.[0] ?? 'none'
const hidden = (xml: string) => (xml.match(/<row [^>]*hidden="1"[^>]*>/g) ?? []).length

describe('rollback and undo put back what an operation changed, not the sheet as it was', () => {
  test('a pending column width rolled back by a rebase keeps the merge someone made meanwhile', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 80)
    const b = await open(hub, 'B', 0)
    await sleep(300)
    await b.client.call('xlsx.sheetOp', 0, { op: 'merge', range: { r0: 4, c0: 3, r1: 5, c1: 4 } })
    await sleep(10)
    await a.client.call('xlsx.sheetOp', 0, { op: 'colWidth', c0: 0, c1: 0, px: 200 })
    await sleep(10)
    // a structural op conflicts with everything: A rolls back its pending width over the merge it received
    await b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 30, n: 1 })
    await settle([a.collab, b.collab])
    const [xa, xb] = [await part(a.client, SHEET), await part(b.client, SHEET)]
    expect(tag(xb, 'mergeCells')).toContain('D5:E6')
    expect(tag(xa, 'mergeCells')).toBe(tag(xb, 'mergeCells'))
    expect(tag(xa, 'cols')).toBe(tag(xb, 'cols'))
    expect(await digest(a.client)).toBe(await digest(b.client))
  })

  test('a pending validation rolled back keeps the list someone set on other cells', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 80)
    const b = await open(hub, 'B', 0)
    await sleep(300)
    await b.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: 10, c0: 5, r1: 12, c1: 5 }, rule: { values: ['x', 'y', 'z'] } })
    await sleep(10)
    await a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: 10, c0: 7, r1: 12, c1: 7 }, rule: { values: ['p', 'q'] } })
    await sleep(10)
    await b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 30, n: 1 })
    await settle([a.collab, b.collab])
    const [xa, xb] = [await part(a.client, SHEET), await part(b.client, SHEET)]
    expect(tag(xb, 'dataValidations')).toContain('F11:F13')
    expect(tag(xb, 'dataValidations')).toContain('H11:H13')
    expect(tag(xa, 'dataValidations')).toContain('F11:F13')
    expect(await digest(a.client)).toBe(await digest(b.client))
  })

  test("a rolled back multi-line cell leaves the rows someone hid alone", async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 80)
    const b = await open(hub, 'B', 0)
    await sleep(300)
    await b.client.call('xlsx.sheetOp', 0, { op: 'hideRows', a: 20, b: 22, hidden: true })
    await sleep(10)
    // (grows the row it is in: the change records the rows' heights)
    await a.client.call('xlsx.set', 0, [{ r: 2, c: 8, input: 'one\ntwo\nthree\nfour' }])
    await sleep(10)
    await b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 40, n: 1 })
    await settle([a.collab, b.collab])
    expect(hidden(await part(a.client, SHEET))).toBe(3)
    expect(hidden(await part(b.client, SHEET))).toBe(3)
    expect(await digest(a.client)).toBe(await digest(b.client))
  })

  test('shared undo of a column width leaves the merge and the hidden rows others made since', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 0)
    const b = await open(hub, 'B', 0)
    await sleep(300)
    await a.client.call('xlsx.sheetOp', 0, { op: 'colWidth', c0: 0, c1: 0, px: 200 })
    await sleep(100)
    await b.client.call('xlsx.sheetOp', 0, { op: 'merge', range: { r0: 4, c0: 3, r1: 5, c1: 4 } })
    await b.client.call('xlsx.sheetOp', 0, { op: 'hideRows', a: 20, b: 22, hidden: true })
    await sleep(100)
    const widened = tag(await part(a.client, SHEET), 'cols')
    await a.client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    for (const c of [a, b]) {
      const x = await part(c.client, SHEET)
      expect(tag(x, 'mergeCells')).toContain('D5:E6')
      expect(hidden(x)).toBe(3)
      // (and the width is undone)
      expect(tag(x, 'cols')).not.toBe(widened)
    }
    expect(await digest(a.client)).toBe(await digest(b.client))
  })

  test('shared undo skips a key somebody else changed since, as it does for a cell', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 0)
    const b = await open(hub, 'B', 0)
    await sleep(300)
    await a.client.call('xlsx.sheetOp', 0, { op: 'hideRows', a: 20, b: 22, hidden: true })
    await sleep(100)
    // B gives one of those rows a height (which shows it): that row is B's now, A's undo shows the other two
    await b.client.call('xlsx.sheetOp', 0, { op: 'rowHeight', r0: 21, r1: 21, px: 60 })
    await sleep(100)
    await a.client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    for (const c of [a, b]) {
      const x = await part(c.client, SHEET)
      expect(hidden(x)).toBe(0)
      expect(x).toMatch(/<row r="22"[^>]*ht="45"/)
    }
    expect(await digest(a.client)).toBe(await digest(b.client))
  })
})

describe('shared undo of a validation', () => {
  test('leaves the list somebody set on the same cells since, and the lists on other cells', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 0)
    const b = await open(hub, 'B', 0)
    await sleep(300)
    await a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: 10, c0: 5, r1: 12, c1: 5 }, rule: { values: ['x', 'y'] } })
    await sleep(100)
    await b.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: 10, c0: 5, r1: 12, c1: 5 }, rule: { values: ['mine', 'theirs'] } })
    await b.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: 10, c0: 7, r1: 12, c1: 7 }, rule: { values: ['p', 'q'] } })
    await sleep(100)
    await a.client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    for (const c of [a, b]) {
      const dv = tag(await part(c.client, SHEET), 'dataValidations')
      expect(dv).toContain('mine,theirs')
      expect(dv).toContain('p,q')
      expect(dv).not.toContain('x,y')
    }
    expect(await digest(a.client)).toBe(await digest(b.client))
  })
})

describe('a cut and paste meets the formulas it rewrites', () => {
  test('a value typed over a formula the cut rewrote stays, when the cut is rolled back and applied again', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 80)
    const b = await open(hub, 'B', 0)
    await sleep(300)
    await b.client.call('xlsx.set', 0, [
      { r: 60, c: 25, input: '7' },
      { r: 60, c: 24, input: '=Z61' },
    ])
    await settle([a.collab, b.collab])
    // A cuts Z61 (pending): Y61 is rewritten to read Z63. B types a value over Y61 (not in the cut's cells: it commutes),
    // then inserts rows: A rolls the cut back, and must not put the formula it had rewritten over B's value
    const clip = await a.client.call('xlsx.copy', 0, { r0: 60, c0: 25, r1: 60, c1: 25 })
    await a.client.call('xlsx.sheetOp', 0, { op: 'paste', range: { r0: 62, c0: 25, r1: 62, c1: 25 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 60, c0: 25 }, moved: true })
    await sleep(10)
    await b.client.call('xlsx.set', 0, [{ r: 60, c: 24, input: 'typed' }])
    await sleep(10)
    // (sequenced before the cut reaches the hub: A receives it while the cut is pending)
    await b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 200, n: 1 })
    await settle([a.collab, b.collab])
    for (const c of [a, b]) {
      const y = await c.client.call('xlsx.cell', 0, 60, 24)
      expect([y?.formula, y?.value]).toEqual([undefined, 'typed'])
    }
    expect(await part(a.client, SHEET)).toBe(await part(b.client, SHEET))
  })

  test('a formula typed while the cells are cut ends the same on both replicas', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 60)
    const b = await open(hub, 'B', 0)
    await sleep(300)
    await b.client.call('xlsx.set', 0, [
      { r: 60, c: 25, input: '7' },
      { r: 60, c: 24, input: '=Z61' },
    ])
    await settle([a.collab, b.collab])
    const clip = await a.client.call('xlsx.copy', 0, { r0: 60, c0: 25, r1: 60, c1: 25 })
    await a.client.call('xlsx.sheetOp', 0, { op: 'paste', range: { r0: 62, c0: 25, r1: 62, c1: 25 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 60, c0: 25 }, moved: true })
    await sleep(10)
    await b.client.call('xlsx.set', 0, [{ r: 61, c: 24, input: '=Z61' }])
    await settle([a.collab, b.collab])
    const f = async (c: { client: DocumentClient }) => [(await c.client.call('xlsx.cell', 0, 60, 24))?.formula, (await c.client.call('xlsx.cell', 0, 61, 24))?.formula]
    expect(await f(a)).toEqual(await f(b))
    // (the formula that existed was rewritten to read the cells where they went)
    expect((await f(b))[0]).toBe('=Z63')
    expect(await digest(a.client)).toBe(await digest(b.client))
  })

  test('its footprint is its destination, its source, and it meets every op that writes formulas', () => {
    const cells = [[[0, 7, 0] as [number, unknown, number]]] as never
    const moved: XOp = { t: 'sheet', id: '1', sheet: 's1', op: { op: 'paste', range: { r0: 62, c0: 25, r1: 62, c1: 25 }, cells, from: { sheet: 's1', r0: 60, c0: 25 }, moved: true } }
    expect(footprints(moved)).toEqual([
      { sheet: 's1', range: { r0: 62, c0: 25, r1: 62, c1: 25 } },
      { sheet: 's1', range: { r0: 60, c0: 25, r1: 60, c1: 25 } },
    ])
    const far = (input: string): XOp => ({ t: 'set', id: '2', sheet: 's2', cells: [{ r: 500, c: 3, input }] })
    // a formula anywhere, on any sheet
    expect(conflictsX([moved], [far('=Z61')])).toBe(true)
    expect(conflictsX([far('=Z61')], [moved])).toBe(true)
    // plain values elsewhere and a format do not read formulas: they still commute with it
    expect(conflictsX([moved], [far('5')])).toBe(false)
    expect(conflictsX([far('5')], [moved])).toBe(false)
    expect(conflictsX([moved], [{ t: 'fmt', id: '3', sheet: 's1', range: { r0: 0, c0: 0, r1: 3, c1: 3 }, patch: { b: true } }])).toBe(false)
    // a copy (not cut) writes its cells only
    const copy: XOp = { t: 'sheet', id: '4', sheet: 's1', op: { op: 'paste', range: { r0: 62, c0: 25, r1: 62, c1: 25 }, cells, from: { sheet: 's1', r0: 60, c0: 25 } } }
    expect(conflictsX([copy], [far('=Z61')])).toBe(false)
  })

  test('a paste is as large as the cells it carries, whatever range it names; a sort reads its key column', () => {
    const row = [0, 1, 2].map((i) => [0, i, 0]) as never
    const p: XOp = { t: 'sheet', id: '1', sheet: 's1', op: { op: 'paste', range: { r0: 5, c0: 5, r1: 5, c1: 5 }, cells: [row, row], from: { sheet: 's1', r0: 0, c0: 0 } } }
    expect(footprints(p)).toEqual([{ sheet: 's1', range: { r0: 5, c0: 5, r1: 6, c1: 7 } }])
    const sort: XOp = { t: 'sheet', id: '2', sheet: 's1', op: { op: 'sort', range: { r0: 1, c0: 2, r1: 9, c1: 4 }, col: 6 } }
    expect(footprints(sort)[0].range).toEqual({ r0: 1, c0: 2, r1: 9, c1: 6 })
  })
})

describe('undo of inserted rows follows later inserts and deletes', () => {
  test('after a local delete above, undo deletes the rows that were inserted', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 0)
    await sleep(300)
    await a.client.call('xlsx.set', 0, [
      { r: 50, c: 0, input: 'KEEP-A' },
      { r: 51, c: 0, input: 'KEEP-B' },
    ])
    await a.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 50, n: 2 })
    await sleep(50)
    await a.client.call('xlsx.sheetOp', 0, { op: 'deleteRows', at: 5, n: 1 })
    await sleep(50)
    const at = async (r: number) => (await a.client.call('xlsx.cell', 0, r, 0))?.value
    expect([await at(51), await at(52)]).toEqual(['KEEP-A', 'KEEP-B'])
    await a.client.call('xlsx.undo')
    await settle([a.collab])
    // the two blank rows went (they were at 49 and 50 once the row above was deleted), the cells stayed
    expect([await at(49), await at(50)]).toEqual(['KEEP-A', 'KEEP-B'])
    // redo puts them back where they were
    await a.client.call('xlsx.redo')
    await settle([a.collab])
    expect([await at(51), await at(52)]).toEqual(['KEEP-A', 'KEEP-B'])
  })

  test('a collaborator inserting above moves the rows to undo', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 0)
    const b = await open(hub, 'B', 0)
    await sleep(300)
    await a.client.call('xlsx.set', 0, [{ r: 50, c: 0, input: 'KEEP' }])
    await a.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 50, n: 1 })
    await settle([a.collab, b.collab])
    await b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 3, n: 4 })
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    for (const c of [a, b]) expect((await c.client.call('xlsx.cell', 0, 54, 0))?.value).toBe('KEEP')
    expect(await digest(a.client)).toBe(await digest(b.client))
  })
})

describe('paint format carries its format as content', () => {
  const fontOf = async (client: DocumentClient, r: number, c: number) => {
    const sheet = await part(client, SHEET)
    const ref = String.fromCharCode(65 + c) + (r + 1)
    const s = Number(sheet.match(new RegExp(`<c r="${ref}"[^>]*? s="(\\d+)"`))?.[1] ?? 0)
    const styles = await part(client, 'xl/styles.xml')
    const xf = [...tag(styles, 'cellXfs').matchAll(/<xf\b[^>]*?(?:\/>|>.*?<\/xf>)/gs)][s][0]
    const fontId = Number(xf.match(/fontId="(\d+)"/)![1])
    return [...tag(styles, 'fonts').matchAll(/<font\b.*?<\/font>|<font\/>/gs)][fontId][0]
  }

  test('a format painted from a style derived meanwhile elsewhere is the format that was painted', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 80)
    const b = await open(hub, 'B', 0)
    await sleep(300)
    // A makes a bold format (a new style) and paints it: the index it paints is the one of A's table
    await a.client.call('xlsx.format', 0, { r0: 70, c0: 0, r1: 70, c1: 0 }, { b: true })
    const xf = (await a.client.call('xlsx.block', 0, 70, 71)).rows[0].cells.find((c) => c[0] === 0)![2] as number
    expect(xf).toBeGreaterThan(0)
    await a.client.call('xlsx.format', 0, { r0: 71, c0: 0, r1: 71, c1: 0 }, { xf })
    await sleep(10)
    // B makes an italic one at the same moment, sequenced first: it takes the index A's bold one had
    await b.client.call('xlsx.format', 0, { r0: 72, c0: 0, r1: 72, c1: 0 }, { i: true })
    await settle([a.collab, b.collab])
    for (const c of [a, b]) {
      expect(await fontOf(c.client, 70, 0)).toContain('<b/>')
      expect(await fontOf(c.client, 71, 0)).toContain('<b/>')
      expect(await fontOf(c.client, 71, 0)).not.toContain('<i/>')
      expect(await fontOf(c.client, 72, 0)).toContain('<i/>')
    }
    expect(await digest(a.client)).toBe(await digest(b.client))
  })

  test('pasted cells keep the format they were copied with, when a style was derived meanwhile elsewhere', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 80)
    const b = await open(hub, 'B', 0)
    await sleep(300)
    // A makes a bold cell (a new style), copies it and pastes it: the cells carry the index of A's table
    await a.client.call('xlsx.set', 0, [{ r: 80, c: 0, input: 'bold' }])
    await a.client.call('xlsx.format', 0, { r0: 80, c0: 0, r1: 80, c1: 0 }, { b: true })
    const clip = await a.client.call('xlsx.copy', 0, { r0: 80, c0: 0, r1: 80, c1: 0 })
    expect(clip.cells[0][0]![2]).toBeGreaterThan(0)
    await a.client.call('xlsx.sheetOp', 0, { op: 'paste', range: { r0: 81, c0: 0, r1: 81, c1: 0 }, cells: clip.cells, from: { sheet: clip.sheet, r0: 80, c0: 0 } })
    await sleep(10)
    // B makes an italic one at the same moment, sequenced first: it takes the index A's bold one had
    await b.client.call('xlsx.format', 0, { r0: 82, c0: 0, r1: 82, c1: 0 }, { i: true })
    await settle([a.collab, b.collab])
    for (const c of [a, b]) {
      expect(await fontOf(c.client, 81, 0)).toContain('<b/>')
      expect(await fontOf(c.client, 81, 0)).not.toContain('<i/>')
      expect(await fontOf(c.client, 82, 0)).toContain('<i/>')
    }
    expect(await digest(a.client)).toBe(await digest(b.client))
  })

  test('every format of a table, as content, is found in that table again: nothing is added', async () => {
    for (const name of ['sample.xlsx', 'formats.xlsx']) {
      let blob: Blob
      try {
        blob = file(name)
        if (!(await (blob as unknown as { exists(): Promise<boolean> }).exists())) continue
      } catch {
        continue
      }
      const client = await DocumentClient.open(blob, { worker: false })
      await client.call('xlsx.load', 0)
      const ed = editor(client)
      const st = await (ed as unknown as { styles(): Promise<{ adopt(s: XfSpec): number }> }).styles()
      const n = ed.workbook.styles.xfs.length
      expect(n).toBeGreaterThan(1)
      for (let i = 0; i < n; i++) {
        const spec = await ed.xfSpec(i)
        const k = st.adopt(spec)
        // the entry itself, or an earlier one of the same content (a table may hold a format twice)
        expect(k).toBeLessThanOrEqual(i)
        expect(await ed.xfSpec(k)).toEqual(spec)
      }
      client.destroy()
    }
  })

  test('an op of an older version (a bare index) still applies', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 0)
    await sleep(300)
    await a.client.call('xlsx.format', 0, { r0: 70, c0: 0, r1: 70, c1: 0 }, { b: true })
    const xf = (await a.client.call('xlsx.block', 0, 70, 71)).rows[0].cells.find((c) => c[0] === 0)![2] as number
    const w = new XlsxCollabWorker(editor(a.client), editor(a.client).workbook, () => {})
    await w.apply({ t: 'fmt', id: '9.1.x', sheet: SHEET, range: { r0: 73, c0: 0, r1: 73, c1: 0 }, patch: { xf } })
    expect((await a.client.call('xlsx.block', 0, 73, 74)).rows[0].cells.find((c) => c[0] === 0)![2]).toBe(xf)
  })
})

describe('shared undo is decided alike on every replica', () => {
  /** a replica that applies `ops` in the order given, then the op `last` */
  async function replica(ops: XOp[], last: XOp) {
    const client = await DocumentClient.open(file('sample.xlsx'), { worker: false })
    await client.call('xlsx.load', 0)
    for (const op of ops) await client.direct('collab.xlsx.apply', op)
    await client.direct('collab.xlsx.apply', last)
    return client
  }
  const set = (site: number, i: number): XOp => ({ t: 'set', id: `${site}.${i}.x`, sheet: SHEET, cells: [{ r: 100 + i, c: site, input: `s${site}-${i}` }] })

  test('records are not dropped by the order they were made in', async () => {
    // 250 ops of each of two sites (500 > the 400 records an old replica held): one replica applies them site by site,
    // the other the other way round (ops that commute are applied in either order)
    const one = Array.from({ length: 250 }, (_, i) => set(1, i + 1))
    const two = Array.from({ length: 250 }, (_, i) => set(2, i + 1))
    const revert: XOp = { t: 'revert', id: '2.999.x', target: '1.1.x', which: 'prev' }
    const x = await replica([...one, ...two], revert)
    const y = await replica([...two, ...one], revert)
    // the first op of site 1 is among its last 250: both undo it
    expect((await x.call('xlsx.cell', 0, 101, 1))?.value ?? '').toBe('')
    expect((await y.call('xlsx.cell', 0, 101, 1))?.value ?? '').toBe('')
  }, 30000)
})

describe('comments follow a concurrent sort', () => {
  const at = (r: number) => ({ sheet: SHEET, r, c: 1 })
  const thread = (text: string, r: number) => ({ id: 'AAAA0001', author: { name: 'Ann' }, time: '2026-12-01T10:00:00Z', text, at: at(r) })
  const where = async (c: { client: DocumentClient }) => (await c.client.call('comments.list')).map((x) => `${x.id}@${x.at && 'sheet' in x.at ? x.at.r : '-'}:${x.text}`)

  async function setup(la: number, lb: number) {
    const hub = new CollabHub()
    const a = await open(hub, 'A', la)
    const b = await open(hub, 'B', lb)
    await sleep(300)
    await a.client.call('comments.set', 'AAAA0001', thread('first', 3))
    await settle([a.collab, b.collab])
    return { a, b }
  }

  test('a thread edited while its row is sorted elsewhere is where the sort put it, for everyone', async () => {
    // the sorter is slow: the edit is sequenced first
    const { a, b } = await setup(80, 0)
    await a.client.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: 1, c0: 0, r1: 20, c1: 5 }, col: 2, desc: true })
    await sleep(10)
    await b.client.call('comments.set', 'AAAA0001', thread('edited', 3))
    await settle([a.collab, b.collab])
    expect(await where(a)).toEqual(await where(b))
    expect((await where(a))[0]).toContain(':edited')
    expect(await digest(a.client)).toBe(await digest(b.client))
  })

  test('the edit is sequenced after the sort: it is meant for the thread, wherever the sort put it', async () => {
    const { a, b } = await setup(0, 80)
    await a.client.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: 1, c0: 0, r1: 20, c1: 5 }, col: 2, desc: true })
    await sleep(10)
    await b.client.call('comments.set', 'AAAA0001', thread('edited', 3))
    await settle([a.collab, b.collab])
    expect(await where(a)).toEqual(await where(b))
    const moved = await where(a)
    // the sort moved it (row 3 holds a value that is not the largest of the column)
    expect(moved[0]).not.toContain('@3:')
    expect(moved[0]).toContain(':edited')
  })

  test('transformX maps a comment over a sort that carries its order', () => {
    const c: Extract<XOp, { t: 'comment' }> = { t: 'comment', id: 'c1', cid: 'x', c: { id: 'x', author: { name: 'A' }, time: 't', text: 'x', at: at(2) } }
    const sort: XOp = { t: 'sheet', id: '1', sheet: SHEET, op: { op: 'sort', range: { r0: 0, c0: 0, r1: 3, c1: 3 }, col: 0, order: [3, 2, 1, 0] } }
    const out = transformX(c, sort) as Extract<XOp, { t: 'comment' }>
    expect((out.c!.at as { r: number }).r).toBe(1)
    // outside its columns or rows it stays
    expect(transformX({ ...c, c: { ...c.c!, at: { sheet: SHEET, r: 2, c: 9 } } }, sort)).toEqual({ ...c, c: { ...c.c!, at: { sheet: SHEET, r: 2, c: 9 } } })
  })
})

describe('xlsx.import in a room', () => {
  test('is refused: it would run here alone', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 0)
    await sleep(300)
    const sheets = a.client.info.xlsx!.sheets.length
    await expect(a.client.call('xlsx.import', 0, new Blob(['a,b\n1,2']), { name: 'Imported' })).rejects.toThrow(/shared session/)
    await settle([a.collab])
    expect(a.client.info.xlsx!.sheets.length).toBe(sheets)
    a.collab.close()
    // (outside a room it works as it did)
    const res = await a.client.call('xlsx.import', 0, new Blob(['a,b\n1,2']), { name: 'Imported' })
    expect(res).toBeTruthy()
  })
})

describe('xlsxDigest', () => {
  test('replicas that converged agree, a headless compact of the log agrees, one cell apart does not', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 40)
    const b = await open(hub, 'B', 0)
    await sleep(300)
    await a.client.call('xlsx.set', 0, [
      { r: 80, c: 0, input: 'hello' },
      { r: 80, c: 1, input: '=A81&"!"' },
      { r: 81, c: 0, input: '12.5' },
    ])
    await b.client.call('xlsx.format', 0, { r0: 80, c0: 0, r1: 81, c1: 1 }, { b: true, fill: '#ffee00' })
    await b.client.call('xlsx.sheetOp', 0, { op: 'merge', range: { r0: 90, c0: 3, r1: 91, c1: 4 } })
    await a.client.call('xlsx.sheetOp', 0, { op: 'colWidth', c0: 2, c1: 3, px: 150 })
    await b.client.call('xlsx.sheetOp', 0, { op: 'hideRows', a: 95, b: 96, hidden: true })
    await a.client.call('xlsx.sheetOp', 0, { op: 'freeze', rows: 1, cols: 0 })
    await a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: 10, c0: 7, r1: 12, c1: 7 }, rule: { values: ['p', 'q'] } })
    await a.client.call('comments.set', 'AAAA0002', { id: 'AAAA0002', author: { name: 'Ann' }, time: '2026-12-01T10:00:00Z', text: 'look', at: { sheet: SHEET, r: 80, c: 0 } })
    await settle([a.collab, b.collab])
    const [da, db] = [await digest(a.client), await digest(b.client)]
    expect(da).toMatch(/^[0-9a-f]{16}$/)
    expect(da).toBe(db)
    // a headless replay of the room's log on the original file
    const server = await DocumentClient.open(file('sample.xlsx'), { worker: false })
    await compact(server, { batches: hub.rooms.get('x')!.log })
    expect(await digest(server)).toBe(da)
    // a cell that differs (typed outside the room: the replicas fork) changes it, and putting it back puts it back
    const was = (await a.client.call('xlsx.cell', 0, 81, 0))!.value
    await a.client.direct('xlsx.set', 0, [{ r: 81, c: 0, input: '12.6' }])
    expect(await digest(a.client)).not.toBe(db)
    await a.client.direct('xlsx.set', 0, [{ r: 81, c: 0, input: was }])
    expect(await digest(a.client)).toBe(db)
    // so does a layout key, a format, a comment
    await a.client.direct('xlsx.sheetOp', 0, { op: 'colWidth', c0: 2, c1: 2, px: 151 })
    expect(await digest(a.client)).not.toBe(db)
    await a.client.direct('xlsx.undo')
    expect(await digest(a.client)).toBe(db)
    await a.client.direct('xlsx.format', 0, { r0: 80, c0: 0, r1: 80, c1: 0 }, { i: true })
    expect(await digest(a.client)).not.toBe(db)
    await a.client.direct('xlsx.undo')
    expect(await digest(a.client)).toBe(db)
    await a.client.direct('comments.set', 'AAAA0002', null)
    expect(await digest(a.client)).not.toBe(db)
  }, 30000)

  test('does not depend on how the replica came to hold the same format', async () => {
    // the same format made as the 9th and as the 10th style of a table: another index, the same content
    const one = await DocumentClient.open(file('sample.xlsx'), { worker: false })
    const two = await DocumentClient.open(file('sample.xlsx'), { worker: false })
    await one.call('xlsx.load', 0)
    await two.call('xlsx.load', 0)
    await two.call('xlsx.format', 0, { r0: 0, c0: 0, r1: 0, c1: 0 }, { i: true })
    await two.call('xlsx.undo')
    for (const c of [one, two]) await c.call('xlsx.format', 0, { r0: 5, c0: 5, r1: 5, c1: 5 }, { u: true })
    expect(await digest(one)).toBe(await digest(two))
  })
})

describe('what a replica saves depends on what it holds, not on what it tried and took back', () => {
  test('a sort taken back, then refused over a merge made first elsewhere, leaves its rows as the file had them', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 80)
    const b = await open(hub, 'B', 0)
    await sleep(300)
    // B's merge is sequenced first: A takes its sort back to put the merge before it, and the sort is refused then
    await b.client.call('xlsx.sheetOp', 0, { op: 'merge', range: { r0: 5, c0: 0, r1: 5, c1: 2 } })
    await sleep(10)
    await a.client.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: 1, c0: 0, r1: 5, c1: 3 }, col: 0 }).catch(() => {})
    await settle([a.collab, b.collab])
    const [xa, xb] = [await part(a.client, SHEET), await part(b.client, SHEET)]
    expect(tag(xb, 'mergeCells')).toContain('A6:C6')
    expect(xa).toBe(xb)
  })

  test('a change taken back takes its marks only: a remote one applied over it meanwhile keeps the columns it set', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 80)
    const b = await open(hub, 'B', 0)
    await sleep(300)
    // A's list is pending; B's width commutes with it (applied over it), B's list then does not: A takes its list
    // back, and puts it again after B's
    await a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: 20, c0: 7, r1: 22, c1: 7 }, rule: { values: ['p', 'q'] } })
    await sleep(10)
    await b.client.call('xlsx.sheetOp', 0, { op: 'colWidth', c0: 9, c1: 9, px: 200 })
    await sleep(30)
    await b.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: 20, c0: 5, r1: 22, c1: 5 }, rule: { values: ['x', 'y'] } })
    await settle([a.collab, b.collab])
    const [xa, xb] = [await part(a.client, SHEET), await part(b.client, SHEET)]
    expect(tag(xb, 'cols')).toContain('min="10" max="10"')
    expect(xa).toBe(xb)
  })

  test('lists set on cells apart of one sheet are put in the order the hub gave them, on every replica', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 60)
    const b = await open(hub, 'B', 60)
    await sleep(300)
    // each one's own list first here, the other's first there, were they taken as commuting
    await Promise.all([
      a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: 30, c0: 1, r1: 30, c1: 1 }, rule: { values: ['a1', 'a2'] } }),
      b.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: 32, c0: 1, r1: 32, c1: 1 }, rule: { values: ['b1', 'b2'] } }),
    ])
    await settle([a.collab, b.collab])
    const [xa, xb] = [await part(a.client, SHEET), await part(b.client, SHEET)]
    expect(tag(xa, 'dataValidations')).toContain('a1,a2')
    expect(tag(xa, 'dataValidations')).toContain('b1,b2')
    expect(xa).toBe(xb)
  })

  test('two changes of the rules of one sheet conflict, of two sheets they do not', () => {
    const v = (id: string, sheet: string, r: number): XOp => ({ t: 'sheet', id, sheet, op: { op: 'validate', range: { r0: r, c0: 1, r1: r, c1: 1 }, rule: { values: ['x'] } } })
    expect(conflictsX([v('a.1.x', SHEET, 0)], [v('b.1.x', SHEET, 2)])).toBe(true)
    expect(conflictsX([v('a.1.x', SHEET, 0)], [v('b.1.x', 'xl/worksheets/sheet2.xml', 2)])).toBe(false)
  })
})

describe('the columns of a sheet are held in one form', () => {
  test('joinCols: each column as the last element over it says, alike neighbours joined', () => {
    const c = (min: number, max: number, w: number) => ({ min, max, w })
    expect(joinCols([c(0, 10, 5), c(3, 4, 9), c(4, 6, 5)])).toEqual([c(0, 2, 5), c(3, 3, 9), c(4, 10, 5)])
    expect(joinCols([c(4, 6, 5), c(0, 2, 5), c(3, 3, 5)])).toEqual([c(0, 6, 5)])
    expect(joinCols([c(0, 3, 5), c(0, 3, 7)])).toEqual([c(0, 3, 7)])
  })

  test('columns inserted between alike columns are of them, however the edits that made them cut the runs', async () => {
    const cols = async (ops: object[]) => {
      const client = await DocumentClient.open(file('sample.xlsx'), { worker: false })
      await client.call('xlsx.load', 0)
      await sleep(50)
      for (const op of ops) await client.call('xlsx.sheetOp', 0, op as never)
      const xml = await part(client, SHEET)
      client.destroy()
      return tag(xml, 'cols')
    }
    const insert = { op: 'insertCols', at: 3, n: 2 }
    // A..D hidden in one go, or as A..C then D: the same columns
    const one = await cols([{ op: 'hideCols', a: 0, b: 3, hidden: true }, insert])
    const two = await cols([{ op: 'hideCols', a: 0, b: 2, hidden: true }, { op: 'hideCols', a: 3, b: 3, hidden: true }, insert])
    // (A and B have widths of their own: C..D is the run the inserted columns are inside)
    expect(one).toContain('<col min="3" max="6" width="9.1429" customWidth="1" hidden="1"/>')
    expect(two).toBe(one)
  })
})

describe('what an edit reads outside its cells is resolved where it is made', () => {
  test('shared undo of a sort moves a formula typed meanwhile in its rows with its cell', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 0)
    const b = await open(hub, 'B', 0)
    await sleep(300)
    await a.client.call('xlsx.set', 0, [
      { r: 30, c: 24, input: 'b' },
      { r: 31, c: 24, input: 'a' },
    ])
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: 30, c0: 24, r1: 31, c1: 25 }, col: 24 })
    await settle([a.collab, b.collab])
    // B types a formula beside "a" (row 31 before the sort, row 30 now); A undoes the sort: it goes back with its row
    await b.client.call('xlsx.set', 0, [{ r: 30, c: 25, input: '=1+1' }])
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.undo')
    await settle([a.collab, b.collab])
    for (const c of [a, b]) {
      expect((await c.client.call('xlsx.cell', 0, 31, 24))?.value).toBe('a')
      expect((await c.client.call('xlsx.cell', 0, 31, 25))?.formula).toBe('=1+1')
      expect((await c.client.call('xlsx.cell', 0, 30, 25))?.formula).toBeUndefined()
    }
    expect(await part(a.client, SHEET)).toBe(await part(b.client, SHEET))
  })

  test('a formula keeps the format it took from the cells it reads when typed, though a sort moved others there meanwhile', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 80)
    const b = await open(hub, 'B', 0)
    await sleep(300)
    await b.client.call('xlsx.set', 0, [
      { r: 40, c: 24, input: 'b' },
      { r: 41, c: 24, input: 'a' },
      { r: 41, c: 25, input: '45000' },
    ])
    await b.client.call('xlsx.format', 0, { r0: 41, c0: 25, r1: 41, c1: 25 }, { numFmt: 'yyyy-mm-dd' })
    await settle([a.collab, b.collab])
    // B's sort brings the date to Z41's row 40; A types "=Z41+1" in the meantime, Z41 being General where A typed it
    await b.client.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: 40, c0: 24, r1: 41, c1: 25 }, col: 24 })
    await sleep(5)
    await a.client.call('xlsx.set', 0, [{ r: 0, c: 23, input: '=Z41+1' }])
    await settle([a.collab, b.collab])
    expect(await part(a.client, SHEET)).toBe(await part(b.client, SHEET))
    expect(await digest(a.client)).toBe(await digest(b.client))
  })
})

describe('what a save writes is the document, not the order of its edits nor chance', () => {
  /** every part of the saved file (docProps: only what the wall clock stamps is left out) */
  async function saved(client: DocumentClient): Promise<Map<string, string>> {
    const zip = await ZipArchive.open(await openSource(await client.call('save')))
    const out = new Map<string, string>()
    for (const e of zip.list()) if (!e.name.endsWith('/')) out.set(e.name, normalizeCommon(e.name, new TextDecoder().decode(await zip.bytes(e.name))))
    return out
  }
  const alone = async () => {
    const client = await DocumentClient.open(file('sample.xlsx'), { worker: false })
    await client.call('xlsx.load', 0)
    await sleep(50)
    return client
  }
  const G = (n: number) => `{0000000${n}-0000-4000-8000-00000000000${n}}`
  const note = (id: string, name: string, text: string, at: { sheet: string; r: number; c: number } | undefined, parent?: string) => ({
    id,
    author: { name },
    time: '2026-12-01T10:00:00Z',
    text,
    ...(at ? { at } : {}),
    ...(parent ? { parent } : {}),
  })

  test('two threads started on one cell at once: every replica writes the same thread and the same reply', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 60)
    const b = await open(hub, 'B', 60)
    await sleep(300)
    const at = { sheet: SHEET, r: 40, c: 3 }
    // each one's own first here, the other's first there, were they listed in the order they came
    await Promise.all([a.client.call('comments.set', G(1), note(G(1), 'Ann', 'from A', at)), b.client.call('comments.set', G(2), note(G(2), 'Bob', 'from B', at))])
    await settle([a.collab, b.collab])
    const [fa, fb] = [await saved(a.client), await saved(b.client)]
    const tc = [...fa.keys()].find((k) => k.startsWith('xl/threadedComments/'))!
    expect(fa.get(tc)).toContain('from A')
    expect(fa.get(tc)).toContain('from B')
    expect(fa).toEqual(fb)
  })

  test('replies of one second are listed alike whichever came first', async () => {
    const at = { sheet: SHEET, r: 41, c: 3 }
    const [x, y] = [await alone(), await alone()]
    for (const [c, order] of [[x, [2, 3]], [y, [3, 2]]] as const) {
      await c.call('comments.set', G(1), note(G(1), 'Ann', 'root', at))
      for (const n of order) await c.call('comments.set', G(n), note(G(n), n === 2 ? 'Bob' : 'Cy', `reply ${n}`, undefined, G(1)))
    }
    expect(await saved(x)).toEqual(await saved(y))
  })

  test('two copies that took the same comments write the same persons and mentions, and so does a second save', async () => {
    const at = { sheet: SHEET, r: 42, c: 3 }
    const [x, y] = [await alone(), await alone()]
    for (const c of [x, y]) await c.call('comments.set', G(1), { ...note(G(1), 'Dee', 'ask @Eve', at), mentions: [{ name: 'Eve' }] })
    const fx = await saved(x)
    expect([...fx.keys()].some((k) => k.startsWith('xl/persons/'))).toBe(true)
    expect(fx).toEqual(await saved(y))
    expect(await saved(x)).toEqual(fx)
  })

  test('a thread whose ids are not GUIDs: its replies and its legacy copy name the GUID it is written with', async () => {
    const c = await alone()
    await c.call('comments.set', 'root-1', note('root-1', 'Ann', 'root', { sheet: SHEET, r: 43, c: 3 }))
    await c.call('comments.set', 'reply-1', note('reply-1', 'Bob', 'reply', undefined, 'root-1'))
    const f = await saved(c)
    const tc = f.get([...f.keys()].find((k) => k.startsWith('xl/threadedComments/'))!)!
    const root = /<threadedComment ref="D44"[^>]*\sid="(\{[^"]+\})"(?![^>]*parentId)/.exec(tc)?.[1]
    expect(root).toBeDefined()
    expect(tc).toContain(`parentId="${root}"`)
    const legacy = f.get([...f.keys()].find((k) => /^xl\/comments\d*\.xml$/.test(k))!)!
    expect(legacy).toContain(`<author>tc=${root}</author>`)
  })

  test('merges are written in the order of the sheet, not in the order they were made', async () => {
    const [x, y] = [await alone(), await alone()]
    const m1 = { op: 'merge', range: { r0: 50, c0: 0, r1: 50, c1: 1 } }
    const m2 = { op: 'merge', range: { r0: 52, c0: 0, r1: 52, c1: 1 } }
    for (const op of [m1, m2]) await x.call('xlsx.sheetOp', 0, op as never)
    for (const op of [m2, m1]) await y.call('xlsx.sheetOp', 0, op as never)
    const [sx, sy] = [(await saved(x)).get(SHEET)!, (await saved(y)).get(SHEET)!]
    expect(tag(sx, 'mergeCells').indexOf('A51:B51')).toBeLessThan(tag(sx, 'mergeCells').indexOf('A53:B53'))
    expect(sx).toBe(sy)
  })

  test('a number format derived and taken back leaves the style sheet as it stood, its <numFmts> too', async () => {
    for (const was of ['', '<numFmts count="0"/>']) {
      const c = await alone()
      const ed = editor(c)
      const src = await ed.workbook.pkg.text('xl/styles.xml')
      ed.workbook.pkg.setPart('xl/styles.xml', src.replace(/<numFmts\b[\s\S]*?<\/numFmts>/, was))
      const styles = () => (ed as unknown as { styles(): Promise<{ xml(): string }> }).styles()
      const before = (await styles()).xml()
      const m = await ed.styleMark()
      await ed.format(0, { r0: 60, c0: 0, r1: 60, c1: 0 }, { numFmt: '0.0000' })
      expect((await styles()).xml()).toContain('formatCode="0.0000"')
      await ed.styleTruncate(m)
      expect((await styles()).xml()).toBe(before)
    }
  })
})
