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
