import { describe, expect, test } from 'bun:test'
import { rowsToXlsx } from '../src/core/convert'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { XlsxWorkbook } from '../src/core/xlsx/workbook'
import { XlsxEditor, getEntry } from '../src/core/xlsx/editor'
import type { Range } from '../src/core/xlsx/types'
import { book, openBook, rows as gridRows } from './xlsx-builder'

async function setup(rows: string) {
  const zip = await ZipArchive.open(new BlobSource(await rowsToXlsx([['base']])))
  const pkg = new OpcPackage(zip)
  pkg.setPart('xl/worksheets/sheet1.xml', `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rows}</sheetData></worksheet>`)
  const wb = await XlsxWorkbook.open(pkg, 'xl/workbook.xml')
  await wb.loadSheet(0, () => {})
  const ed = new XlsxEditor(wb)
  const d = wb.sheetsData.get(0)!
  const value = (r: number, c = 0) => getEntry(d, r, c)?.[1]
  return { ed, value, workbook: wb }
}

const src = (r0: number, r1: number, c = 0): Range => ({ r0, c0: c, r1, c1: c })
const range = (r0: number, r1: number, c = 0): Range => ({ r0, c0: c, r1, c1: c })

test('a single number advances by one in a series fill', async () => {
  const { ed, value } = await setup('<row r="1"><c r="A1"><v>1</v></c></row>')
  await ed.sheetOp(0, { op: 'fill', range: range(0, 3), dir: 'down', mode: 'series', src: src(0, 0) })
  expect([value(0), value(1), value(2), value(3)]).toEqual([1, 2, 3, 4])
})

test('two numbers continue their difference', async () => {
  const { ed, value } = await setup('<row r="1"><c r="A1"><v>2</v></c></row><row r="2"><c r="A2"><v>5</v></c></row>')
  await ed.sheetOp(0, { op: 'fill', range: range(0, 5), dir: 'down', mode: 'series', src: src(0, 1) })
  expect([value(2), value(3), value(4), value(5)]).toEqual([8, 11, 14, 17])
})

test('a descending sequence keeps its negative step', async () => {
  const { ed, value } = await setup('<row r="1"><c r="A1"><v>10</v></c></row><row r="2"><c r="A2"><v>8</v></c></row>')
  await ed.sheetOp(0, { op: 'fill', range: range(0, 4), dir: 'down', mode: 'series', src: src(0, 1) })
  expect([value(2), value(3), value(4)]).toEqual([6, 4, 2])
})

test('a repeated number has no step and just copies in a series fill', async () => {
  const { ed, value } = await setup('<row r="1"><c r="A1"><v>7</v></c></row><row r="2"><c r="A2"><v>7</v></c></row>')
  await ed.sheetOp(0, { op: 'fill', range: range(0, 4), dir: 'down', mode: 'series', src: src(0, 1) })
  expect([value(2), value(3), value(4)]).toEqual([7, 7, 7])
})

test('text has no series and repeats the source block', async () => {
  const { ed, value } = await setup(
    '<row r="1"><c r="A1" t="inlineStr"><is><t>a</t></is></c></row>' +
    '<row r="2"><c r="A2" t="inlineStr"><is><t>b</t></is></c></row>',
  )
  await ed.sheetOp(0, { op: 'fill', range: range(0, 5), dir: 'down', mode: 'series', src: src(0, 1) })
  expect([value(2), value(3), value(4), value(5)]).toEqual(['a', 'b', 'a', 'b'])
})

test('a date advances a day at a time', async () => {
  const { ed, value } = await setup('<row r="1"><c r="A1" t="d"><v>2024-01-15</v></c></row>')
  await ed.sheetOp(0, { op: 'fill', range: range(0, 3), dir: 'down', mode: 'series', src: src(0, 0) })
  expect([value(0), value(1), value(2), value(3)]).toEqual(['2024-01-15', '2024-01-16', '2024-01-17', '2024-01-18'])
})

test('a formula keeps relative references in a series fill', async () => {
  const { ed, workbook } = await setup(
    '<row r="1"><c r="A1"><v>3</v></c><c r="B1"><f>A1</f><v>3</v></c></row>' +
    '<row r="2"><c r="A2"><v>4</v></c></row>',
  )
  await ed.sheetOp(0, { op: 'fill', range: range(0, 4, 1), dir: 'down', mode: 'series', src: src(0, 0, 1) })
  const formula = (r: number) => workbook.sheetsData.get(0)!.formulas.get(r * 16384 + 1)
  expect(formula(1)).toBe('A2')
  expect(formula(2)).toBe('A3')
  expect(formula(3)).toBe('A4')
})

test('a rightward series advances across columns', async () => {
  const { ed, value } = await setup('<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>3</v></c></row>')
  await ed.sheetOp(0, { op: 'fill', range: { r0: 0, c0: 0, r1: 0, c1: 4 }, dir: 'right', mode: 'series', src: { r0: 0, c0: 0, r1: 0, c1: 1 } })
  expect([value(0, 2), value(0, 3), value(0, 4)]).toEqual([5, 7, 9])
})

test('copy mode still repeats the source value', async () => {
  const { ed, value } = await setup('<row r="1"><c r="A1"><v>1</v></c></row>')
  await ed.sheetOp(0, { op: 'fill', range: range(0, 3), dir: 'down' })
  expect([value(1), value(2), value(3)]).toEqual([1, 1, 1])
})

test('0.1, 0.2 continues as 0.3, not as 0.30000000000000004', async () => {
  const { ed, value } = await setup('<row r="1"><c r="A1"><v>0.1</v></c></row><row r="2"><c r="A2"><v>0.2</v></c></row>')
  await ed.sheetOp(0, { op: 'fill', range: range(0, 5), dir: 'down', mode: 'series', src: src(0, 1) })
  expect([value(2), value(3), value(4), value(5)]).toEqual([0.3, 0.4, 0.5, 0.6])
})

test('a date-time serial keeps its time of day when the step is rounded', async () => {
  const { ed, value } = await setup('<row r="1"><c r="A1" t="d"><v>2024-01-15T10:30:00</v></c></row>')
  await ed.sheetOp(0, { op: 'fill', range: range(0, 2), dir: 'down', mode: 'series', src: src(0, 0) })
  expect([value(1), value(2)]).toEqual(['2024-01-16T10:30:00', '2024-01-17T10:30:00'])
})

test('a source that is not the head of the range is refused before anything changes', async () => {
  const { ed, value } = await setup('<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>9</v></c></row>')
  const fill = (r: Range, s: Range, dir: 'down' | 'right' = 'down') => ed.sheetOp(0, { op: 'fill', range: r, dir, mode: 'series', src: s })
  // below the first row, inverted, past the end of the range, or empty of rows
  await expect(fill(range(0, 5), src(1, 2))).rejects.toThrow(/first rows/)
  await expect(fill(range(0, 5), src(1, 0))).rejects.toThrow(/first rows/)
  await expect(fill(range(0, 5), src(0, 6))).rejects.toThrow(/first rows/)
  await expect(fill(range(0, 5), { r0: 0, c0: 0, r1: 1.5, c1: 0 })).rejects.toThrow(/first rows/)
  await expect(fill({ r0: 0, c0: 0, r1: 0, c1: 5 }, { r0: 0, c0: 1, r1: 0, c1: 2 }, 'right')).rejects.toThrow(/first columns/)
  expect([value(2), value(3)]).toEqual([9, undefined])
  expect(ed.history.undo).toBe(0)
})

test('the columns of the source are those of the range, whatever the source says', async () => {
  const { ed, value } = await setup(
    '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>10</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="B2"><v>20</v></c></row>',
  )
  await ed.sheetOp(0, { op: 'fill', range: { r0: 0, c0: 0, r1: 3, c1: 1 }, dir: 'down', mode: 'series', src: { r0: 0, c0: 7, r1: 1, c1: 7 } })
  expect([value(2, 0), value(3, 0), value(2, 1), value(3, 1)]).toEqual([3, 4, 30, 40])
})

test('undo puts a series fill back exactly, formulas and values, and redo does it again', async () => {
  const { ed, value, workbook } = await setup(
    '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>A1*2</f><v>2</v></c></row>' +
    '<row r="2"><c r="A2"><v>2</v></c><c r="B2"><f>A2*2</f><v>4</v></c></row>' +
    '<row r="3"><c r="A3" t="inlineStr"><is><t>keep</t></is></c></row>',
  )
  const d = workbook.sheetsData.get(0)!
  const formula = (r: number, c: number) => d.formulas.get(r * 16384 + c)
  await ed.sheetOp(0, { op: 'fill', range: { r0: 0, c0: 0, r1: 4, c1: 1 }, dir: 'down', mode: 'series', src: { r0: 0, c0: 0, r1: 1, c1: 1 } })
  expect([value(2), value(3), value(4)]).toEqual([3, 4, 5])
  expect([formula(2, 1), formula(4, 1)]).toEqual(['A3*2', 'A5*2'])
  expect(ed.history).toEqual({ undo: 1, redo: 0 })
  ed.undo()
  expect([value(2), value(3), value(4)]).toEqual(['keep', undefined, undefined])
  expect([formula(2, 1), formula(3, 1), formula(4, 1)]).toEqual([undefined, undefined, undefined])
  expect([value(0), value(1), formula(0, 1), formula(1, 1)]).toEqual([1, 2, 'A1*2', 'A2*2'])
  ed.redo()
  expect([value(2), value(3), value(4)]).toEqual([3, 4, 5])
  expect([formula(2, 1), formula(4, 1)]).toEqual(['A3*2', 'A5*2'])
})

describe('a series fill on a protected sheet', () => {
  const STYLES =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>' +
    '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyProtection="1"><protection locked="0"/></xf></cellXfs></styleSheet>'
  // column A: the two source cells locked, the cells under them unlocked (s=1) or, in column B, locked
  const open = async () =>
    openBook(await book({ styles: STYLES, sheets: [{ name: 'S', rows: gridRows([[1, 1], [2, 2], [{ s: 1 }, null], [{ s: 1 }, null], [{ s: 1 }, null]]), tail: '<sheetProtection sheet="1"/>' }] }))
  const fill = (o: Awaited<ReturnType<typeof open>>, range: Range, s: Range) => o.engine.call('xlsx.sheetOp', [0, { op: 'fill', range, dir: 'down', mode: 'series', src: s }])

  test('locked cells it would write are refused, locked cells of its source are not', async () => {
    const o = await open()
    // the source (A1:A2) is locked, what it writes (A3:A5) is not: allowed (the copy mode asks for the same cells but one)
    await fill(o, { r0: 0, c0: 0, r1: 4, c1: 0 }, { r0: 0, c0: 0, r1: 1, c1: 0 })
    expect([await o.shown(0, 2, 0), await o.shown(0, 3, 0), await o.shown(0, 4, 0)]).toEqual(['3', '4', '5'])
    // column B is locked all the way down: it is refused, and nothing was written
    await expect(fill(o, { r0: 0, c0: 1, r1: 4, c1: 1 }, { r0: 0, c0: 1, r1: 1, c1: 1 })).rejects.toThrow(/protected/)
    expect(await o.shown(0, 2, 1)).toBe('')
  })

  test('a source the range does not start with is refused as such, protected or not', async () => {
    const o = await open()
    await expect(fill(o, { r0: 0, c0: 0, r1: 4, c1: 0 }, { r0: 1, c0: 0, r1: 1, c1: 0 })).rejects.toThrow(/first rows/)
  })
})

const num = (ref: string, v: number) => `<c r="${ref}"><v>${v}</v></c>`
const str = (ref: string, v: string) => `<c r="${ref}" t="inlineStr"><is><t>${v}</t></is></c>`
const col = (cells: string[]) => cells.map((c, i) => `<row r="${i + 1}">${c}</row>`).join('')
const down = (r: Range, s: Range, mode: 'series' | 'auto') => ({ op: 'fill' as const, range: r, dir: 'down' as const, mode, src: s })

describe('the step of a series is the linear trend through the source numbers', () => {
  test('1, 2, 10 continues the least-squares line, not the last difference', async () => {
    const { ed, value } = await setup(col([num('A1', 1), num('A2', 2), num('A3', 10)]))
    await ed.sheetOp(0, down(range(0, 5), src(0, 2), 'series'))
    expect([value(3), value(4), value(5)]).toEqual([13.3333333333333, 17.8333333333333, 22.3333333333333])
  })

  test('three numbers on a line stay on it, and dates go by their serials', async () => {
    const { ed, value } = await setup(col([num('A1', 5), num('A2', 7), num('A3', 9)]))
    await ed.sheetOp(0, down(range(0, 5), src(0, 2), 'series'))
    expect([value(3), value(4), value(5)]).toEqual([11, 13, 15])
    const d = await setup(col([`<c r="A1" t="d"><v>2024-01-01</v></c>`, `<c r="A2" t="d"><v>2024-01-02</v></c>`, `<c r="A3" t="d"><v>2024-01-10</v></c>`]))
    await d.ed.sheetOp(0, down(range(0, 4), src(0, 2), 'series'))
    // serials 45292, 45293, 45301: a slope of 4.5 days, from the line through them (45304.33 at the fourth)
    expect([d.value(3), d.value(4)]).toEqual(['2024-01-13T08:00:00', '2024-01-17T20:00:00'])
  })
})

describe('text that ends in a number counts up', () => {
  test('one cell: Item 1 goes on as Item 2, Item 3, in a series fill and in an automatic one', async () => {
    for (const mode of ['series', 'auto'] as const) {
      const { ed, value } = await setup(col([str('A1', 'Item 1')]))
      await ed.sheetOp(0, down(range(0, 2), src(0, 0), mode))
      expect([value(1), value(2)]).toEqual(['Item 2', 'Item 3'])
    }
  })

  test('the zero padding is kept: week 09 goes on as week 10', async () => {
    const { ed, value } = await setup(col([str('A1', 'week 09')]))
    await ed.sheetOp(0, down(range(0, 2), src(0, 0), 'auto'))
    expect([value(1), value(2)]).toEqual(['week 10', 'week 11'])
    const p = await setup(col([str('A1', 'n007')]))
    await p.ed.sheetOp(0, down(range(0, 1), src(0, 0), 'auto'))
    expect(p.value(1)).toBe('n008')
  })

  test('several cells with the same text before the number go on as numbers do, in whole numbers', async () => {
    const { ed, value } = await setup(col([str('A1', 'Item 1'), str('A2', 'Item 3')]))
    await ed.sheetOp(0, down(range(0, 3), src(0, 1), 'auto'))
    expect([value(2), value(3)]).toEqual(['Item 5', 'Item 7'])
    const t = await setup(col([str('A1', 'x1'), str('A2', 'x2'), str('A3', 'x4')]))
    await t.ed.sheetOp(0, down(range(0, 4), src(0, 2), 'series'))
    // the line through 1, 2, 4 is 7/6 + 1.5x at x = 3: 5.1667 -> 5, then 6.6667 -> 7
    expect([t.value(3), t.value(4)]).toEqual(['x5', 'x7'])
  })

  test('cells whose text before the number differs are repeated as a block', async () => {
    const { ed, value } = await setup(col([str('A1', 'a1'), str('A2', 'b2')]))
    await ed.sheetOp(0, down(range(0, 4), src(0, 1), 'auto'))
    expect([value(2), value(3), value(4)]).toEqual(['a1', 'b2', 'a1'])
  })

  test('a number that would go below zero is written without its sign', async () => {
    const { ed, value } = await setup(col([str('A1', 'p3'), str('A2', 'p2')]))
    await ed.sheetOp(0, down(range(0, 5), src(0, 1), 'series'))
    expect([value(2), value(3), value(4), value(5)]).toEqual(['p1', 'p0', 'p1', 'p2'])
  })

  test('the days of the week are not a list here: Mon stays a text with no number', async () => {
    const { ed, value } = await setup(col([str('A1', 'Mon')]))
    await ed.sheetOp(0, down(range(0, 2), src(0, 0), 'auto'))
    expect([value(1), value(2)]).toEqual(['Mon', 'Mon'])
  })
})

describe('an automatic fill decides as Excel does, column by column', () => {
  test('two numbers continue, one number is copied, text is repeated: in one drag over three columns', async () => {
    const { ed, value } = await setup(
      '<row r="1">' + num('A1', 1) + num('B1', 5) + str('C1', 'x') + '</row><row r="2">' + num('A2', 2) + num('B2', 5) + str('C2', 'y') + '</row>',
    )
    const res = await ed.sheetOp(0, { op: 'fill', range: { r0: 0, c0: 0, r1: 5, c1: 2 }, dir: 'down', mode: 'auto', src: { r0: 0, c0: 0, r1: 1, c1: 2 } })
    expect([value(2, 0), value(3, 0), value(4, 0)]).toEqual([3, 4, 5])
    // (a repeated number has no step: it is copied, as two of them are in a series fill)
    expect([value(2, 1), value(3, 1)]).toEqual([5, 5])
    expect([value(2, 2), value(3, 2), value(4, 2)]).toEqual(['x', 'y', 'x'])
    expect(res.filled).toBe('series')
  })

  test('a lone number is copied by the drag and counted up by Fill Series', async () => {
    const a = await setup(col([num('A1', 4)]))
    const res = await a.ed.sheetOp(0, down(range(0, 2), src(0, 0), 'auto'))
    expect([a.value(1), a.value(2)]).toEqual([4, 4])
    expect(res.filled).toBe('copy')
    const s = await setup(col([num('A1', 4)]))
    const sr = await s.ed.sheetOp(0, down(range(0, 2), src(0, 0), 'series'))
    expect([s.value(1), s.value(2)]).toEqual([5, 6])
    // (only the automatic fill says what it amounted to)
    expect(sr.filled).toBeUndefined()
  })

  test('a lone date and a lone date-time go on by one day', async () => {
    const a = await setup(col([`<c r="A1" t="d"><v>2024-02-28</v></c>`]))
    await a.ed.sheetOp(0, down(range(0, 2), src(0, 0), 'auto'))
    expect([a.value(1), a.value(2)]).toEqual(['2024-02-29', '2024-03-01'])
    const t = await setup(col([`<c r="A1" t="d"><v>2024-01-15T10:30:00</v></c>`]))
    await t.ed.sheetOp(0, down(range(0, 1), src(0, 0), 'auto'))
    expect(t.value(1)).toBe('2024-01-16T10:30:00')
  })

  test('mixed cells, booleans and blanks repeat the source block', async () => {
    const m = await setup(col([num('A1', 1), str('A2', 'a')]))
    const res = await m.ed.sheetOp(0, down(range(0, 4), src(0, 1), 'auto'))
    expect([m.value(2), m.value(3), m.value(4)]).toEqual([1, 'a', 1])
    expect(res.filled).toBe('copy')
    const b = await setup(col([num('A1', 1), '', num('A3', 3)]))
    await b.ed.sheetOp(0, down(range(0, 5), src(0, 2), 'auto'))
    expect([b.value(3), b.value(4), b.value(5)]).toEqual([1, undefined, 3])
  })

  test('formulas are repeated with their relative references, in every mode', async () => {
    for (const mode of ['auto', 'series'] as const) {
      const { ed, workbook } = await setup(
        '<row r="1"><c r="A1"><v>3</v></c><c r="B1"><f>A1</f><v>3</v></c></row><row r="2"><c r="A2"><v>4</v></c><c r="B2"><f>A2</f><v>4</v></c></row>',
      )
      await ed.sheetOp(0, down({ r0: 0, c0: 1, r1: 4, c1: 1 }, { r0: 0, c0: 1, r1: 1, c1: 1 }, mode))
      const f = (r: number) => workbook.sheetsData.get(0)!.formulas.get(r * 16384 + 1)
      expect([f(2), f(3), f(4)]).toEqual(['A3', 'A4', 'A5'])
    }
  })

  test('a drag to the right decides per row', async () => {
    const { ed, value } = await setup('<row r="1">' + num('A1', 1) + num('B1', 2) + '</row><row r="2">' + num('A2', 7) + '</row>')
    await ed.sheetOp(0, { op: 'fill', range: { r0: 0, c0: 0, r1: 1, c1: 3 }, dir: 'right', mode: 'auto', src: { r0: 0, c0: 0, r1: 1, c1: 0 } })
    // (the source is one column: both rows hold one number, copied over B1)
    expect([value(0, 1), value(1, 1), value(1, 2)]).toEqual([1, 7, 7])
    const r = await setup('<row r="1">' + num('A1', 1) + num('B1', 2) + '</row><row r="2">' + num('A2', 7) + num('B2', 7) + '</row>')
    await r.ed.sheetOp(0, { op: 'fill', range: { r0: 0, c0: 0, r1: 1, c1: 3 }, dir: 'right', mode: 'auto', src: { r0: 0, c0: 0, r1: 1, c1: 1 } })
    expect([r.value(0, 2), r.value(0, 3), r.value(1, 2), r.value(1, 3)]).toEqual([3, 4, 7, 7])
  })

  test('undo puts an automatic fill back exactly and redo does it again', async () => {
    const { ed, value } = await setup(col([num('A1', 1), num('A2', 2), str('A3', 'keep')]))
    await ed.sheetOp(0, down(range(0, 4), src(0, 1), 'auto'))
    expect([value(2), value(3), value(4)]).toEqual([3, 4, 5])
    expect(ed.history).toEqual({ undo: 1, redo: 0 })
    ed.undo()
    expect([value(2), value(3), value(4)]).toEqual(['keep', undefined, undefined])
    ed.redo()
    expect([value(2), value(3), value(4)]).toEqual([3, 4, 5])
  })

  test('a source that is not the head of the range is refused for auto as for series', async () => {
    const { ed, value } = await setup(col([num('A1', 1), num('A2', 2), num('A3', 9)]))
    const fill = (r: Range, s: Range) => ed.sheetOp(0, down(r, s, 'auto'))
    await expect(fill(range(0, 5), src(1, 2))).rejects.toThrow(/first rows/)
    await expect(fill(range(0, 5), src(0, 6))).rejects.toThrow(/first rows/)
    await expect(fill(range(0, 5), { r0: 0, c0: 0, r1: 1.5, c1: 0 })).rejects.toThrow(/first rows/)
    expect([value(2), value(3)]).toEqual([9, undefined])
    expect(ed.history.undo).toBe(0)
  })

  test('without a source it is the plain copy', async () => {
    const { ed, value } = await setup(col([num('A1', 1), num('A2', 2)]))
    await ed.sheetOp(0, { op: 'fill', range: range(0, 2), dir: 'down', mode: 'auto' })
    expect([value(1), value(2)]).toEqual([1, 1])
  })
})

describe('an automatic fill on a protected sheet', () => {
  const STYLES =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>' +
    '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyProtection="1"><protection locked="0"/></xf></cellXfs></styleSheet>'
  const open = async () =>
    openBook(await book({ styles: STYLES, sheets: [{ name: 'S', rows: gridRows([[1, 1], [2, 2], [{ s: 1 }, null], [{ s: 1 }, null], [{ s: 1 }, null]]), tail: '<sheetProtection sheet="1"/>' }] }))
  const fill = (o: Awaited<ReturnType<typeof open>>, range: Range, s: Range) => o.engine.call('xlsx.sheetOp', [0, { op: 'fill', range, dir: 'down', mode: 'auto', src: s }])

  test('locked cells it would write are refused, unlocked ones are filled', async () => {
    const o = await open()
    await fill(o, { r0: 0, c0: 0, r1: 4, c1: 0 }, { r0: 0, c0: 0, r1: 1, c1: 0 })
    expect([await o.shown(0, 2, 0), await o.shown(0, 3, 0), await o.shown(0, 4, 0)]).toEqual(['3', '4', '5'])
    await expect(fill(o, { r0: 0, c0: 1, r1: 4, c1: 1 }, { r0: 0, c0: 1, r1: 1, c1: 1 })).rejects.toThrow(/protected/)
    expect(await o.shown(0, 2, 1)).toBe('')
  })
})

test('choosing the other mode after a fill is one undo step: the fill is undone, the other one applied', async () => {
  const { ed, value } = await setup(col([num('A1', 1), num('A2', 2)]))
  await ed.sheetOp(0, down(range(0, 4), src(0, 1), 'auto'))
  expect([value(2), value(3), value(4)]).toEqual([3, 4, 5])
  // what the tag's menu does: take the fill back, then fill again as the other mode says
  ed.undo()
  await ed.sheetOp(0, { op: 'fill', range: range(1, 4), dir: 'down' })
  expect([value(2), value(3), value(4)]).toEqual([2, 2, 2])
  expect(ed.history).toEqual({ undo: 1, redo: 0 })
  ed.undo()
  expect([value(0), value(1), value(2), value(3), value(4)]).toEqual([1, 2, undefined, undefined, undefined])
  expect(ed.history).toEqual({ undo: 0, redo: 1 })
})

test('a fill named past the last column of a sheet stops at it, whoever sent it', async () => {
  const { ed, value } = await setup('<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row>')
  // (16,384 columns: XFD is the last; an op of a peer or a host may name any range)
  const res = await ed.sheetOp(0, { op: 'fill', range: { r0: 0, c0: 0, r1: 0, c1: 50_000 }, dir: 'right', mode: 'auto', src: { r0: 0, c0: 0, r1: 0, c1: 1 } })
  expect(res?.range).toEqual({ r0: 0, c0: 0, r1: 0, c1: 16_383 })
  expect([value(0, 2), value(0, 16_383), value(0, 16_384)]).toEqual([3, 16_384, undefined])
  // the plain copy too
  const copy = await ed.sheetOp(0, { op: 'fill', range: { r0: 0, c0: 0, r1: 0, c1: 50_000 }, dir: 'right' })
  expect(copy?.range.c1).toBe(16_383)
  expect([value(0, 16_383), value(0, 16_384)]).toEqual([1, undefined])
})
