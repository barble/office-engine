import { expect, test } from 'bun:test'
import { rowsToXlsx } from '../src/core/convert'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { loadDelimited, type LoadReport } from '../src/core/xlsx/import'
import type { ByteSource } from '../src/core/source'
import { MAX_ROWS, SheetData, XlsxWorkbook } from '../src/core/xlsx/workbook'

async function stats(rows: string, range: { r0: number; c0: number; r1: number; c1: number }, tail = '') {
  const zip = await ZipArchive.open(new BlobSource(await rowsToXlsx([['base']])))
  const pkg = new OpcPackage(zip)
  pkg.setPart('xl/worksheets/sheet1.xml', `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rows}</sheetData>${tail}</worksheet>`)
  const wb = await XlsxWorkbook.open(pkg, 'xl/workbook.xml')
  await wb.loadSheet(0, () => {})
  return wb.stats(0, range)
}

test('the selected range counts filled cells and sums its numbers, not its booleans or text', async () => {
  const out = await stats(
    '<row r="1"><c r="A1"><v>1.5</v></c><c r="B1"><v>2</v></c><c r="C1" t="b"><v>1</v></c><c r="D1" t="inlineStr"><is><t>note</t></is></c></row>' +
    '<row r="2"><c r="A2"><v>4</v></c><c r="B2"><f>SUM(A1:A2)</f><v>5.5</v></c></row>',
    { r0: 0, c0: 0, r1: 1, c1: 3 },
  )
  expect(out.count).toBe(6)
  expect(out.numericCount).toBe(4)
  expect(out.sum).toBeCloseTo(13)
})

test('a range outside the sheet holds no figures', async () => {
  const out = await stats('<row r="1"><c r="A1"><v>7</v></c></row>', { r0: 5, c0: 5, r1: 8, c1: 8 })
  expect(out).toEqual({ count: 0, numericCount: 0, sum: 0 })
})

test('the rows a filter hides are not counted, those hidden by hand outside it are', async () => {
  const row = (r: number, hidden = false) => `<row r="${r}"${hidden ? ' hidden="1"' : ''}><c r="A${r}"><v>${r}</v></c></row>`
  const rows = row(1) + row(2) + row(3, true) + row(4, true) + row(5) + row(6) + row(7, true)
  const all = { r0: 0, c0: 0, r1: 6, c1: 0 }
  // the filter covers A1:A5 (A1 is its header): rows 3 and 4 are filtered out, row 7 was hidden by hand
  const filtered = await stats(rows, all, '<autoFilter ref="A1:A5"/>')
  expect(filtered).toEqual({ count: 5, numericCount: 5, sum: 1 + 2 + 5 + 6 + 7 })
  // without a filter nothing is left out
  expect(await stats(rows, all)).toEqual({ count: 7, numericCount: 7, sum: 28 })
})

/** a one-column text of `n` ones, read by pages (a small budget keeps only the first ones in memory) */
async function paged(n: number) {
  const bytes = new TextEncoder().encode('1\n'.repeat(n))
  const source: ByteSource = {
    size: bytes.length,
    read: async (offset, length) => bytes.subarray(offset, offset + length),
    // (a few KB at a time: the budget is checked between chunks)
    stream: (offset, length) => {
      let pos = offset
      const end = Math.min(offset + length, bytes.length)
      return new ReadableStream<Uint8Array>({
        pull(ctrl) {
          if (pos >= end) return ctrl.close()
          ctrl.enqueue(bytes.slice(pos, Math.min(pos + 4096, end)))
          pos += 4096
        },
      })
    },
  }
  const d = new SheetData()
  const report: LoadReport = { chunk: async () => {}, reset: () => {} }
  await loadDelimited(d, { source, sep: ',', budget: 1000, pageRows: 1024 }, report)
  expect(d.pages).toBeDefined()
  const zip = await ZipArchive.open(new BlobSource(await rowsToXlsx([['base']])))
  const wb = await XlsxWorkbook.open(new OpcPackage(zip), 'xl/workbook.xml')
  await wb.loadSheet(0, () => {})
  wb.sheetsData.set(0, d)
  return wb
}

test('a whole-column selection of a sheet with more rows than a workbook holds counts them all', async () => {
  const wb = await paged(MAX_ROWS + 500)
  const out = await wb.stats(0, { r0: 0, c0: 0, r1: MAX_ROWS + 499, c1: 0 })
  expect(out).toEqual({ count: MAX_ROWS + 500, numericCount: MAX_ROWS + 500, sum: MAX_ROWS + 500 })
}, 60_000)

test('a range of a paged sheet too long to read at once says its figures are partial', async () => {
  const wb = await paged(5000)
  const whole = await wb.stats(0, { r0: 0, c0: 0, r1: 4999, c1: 0 })
  expect(whole).toEqual({ count: 5000, numericCount: 5000, sum: 5000 })
  // (the limit is a parameter for this: the real one is millions of rows)
  const cut = await wb.stats(0, { r0: 0, c0: 0, r1: 4999, c1: 0 }, 2000)
  expect(cut).toEqual({ count: 2000, numericCount: 2000, sum: 2000, partial: true })
  // a range inside the limit is whole
  expect(await wb.stats(0, { r0: 10, c0: 0, r1: 19, c1: 0 }, 2000)).toEqual({ count: 10, numericCount: 10, sum: 10 })
})
