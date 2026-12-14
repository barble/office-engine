/**
 * What a saved workbook keeps of the file it was read from. The editor patches what it changes and carries the rest
 * through; where it writes XML from its model, the model carries what it does not understand as the file had it:
 * the x14 extensions (validations, conditional formats, sparklines), what a cell holds besides its value (rich value
 * metadata, runs, data tables), the references of parts other than the sheet, the note shapes, the panes of a view,
 * and the line breaks of attribute values.
 */
import { describe, expect, test } from 'bun:test'
import { book, openBook, rows } from './xlsx-builder'
import { escAttr, getAttr, parseRaw, rootEl, setAttr } from '../src/core/raw'
import { attrValue } from '../src/core/xml'

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const XM = 'http://schemas.microsoft.com/office/excel/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const SHEET1 = 'xl/worksheets/sheet1.xml'
const SHEET2 = 'xl/worksheets/sheet2.xml'

const sheetOp = (o: Awaited<ReturnType<typeof openBook>>, sheet: number, op: any) => o.engine.call('xlsx.sheetOp', [sheet, op])
const bookOp = (o: Awaited<ReturnType<typeof openBook>>, op: any) => o.engine.call('xlsx.bookOp', [op])

describe('x14 extensions follow the sheet', () => {
  const x14dv = (f: string, sq: string) =>
    `<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="${X14}" xmlns:xm="${XM}"><x14:dataValidations count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>${f}</xm:f></x14:formula1><xm:sqref>${sq}</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>`

  test('renaming the sheet a list reads keeps <xm:f> inside <x14:formula1>', async () => {
    const o = await openBook(
      await book({ sheets: [{ name: 'Data', rows: rows([[1], [2], [3]]) }, { name: 'S2', rows: rows([[1]]), tail: x14dv('Data!$A$1:$A$3', 'D1') }] }),
    )
    await o.load(1)
    await bookOp(o, { op: 'rename', index: 0, name: 'Renamed' })
    const xml = await (await o.save()).text(SHEET2)
    expect(xml).toContain('<x14:formula1><xm:f>Renamed!$A$1:$A$3</xm:f></x14:formula1>')
    expect(xml).toContain('<xm:sqref>D1</xm:sqref>')
  })

  test('inserting rows moves the ranges (<xm:sqref>) and the formulas (<xm:f>) of x14 validations, conditional formats and sparklines', async () => {
    const tail =
      `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}" xmlns:xm="${XM}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="dataBar" priority="2" id="{1}"><x14:dataBar minLength="0" maxLength="100"><x14:cfvo type="formula"><xm:f>Sheet1!$A$10</xm:f></x14:cfvo></x14:dataBar></x14:cfRule><xm:sqref>A10:A12</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>` +
      `<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14}" xmlns:xm="${XM}"><x14:sparklineGroups><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Sheet1!A10:A12</xm:f><xm:sqref>B10</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext>` +
      `<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="${X14}" xmlns:xm="${XM}"><x14:dataValidations count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>Sheet1!$A$10:$A$12</xm:f></x14:formula1><xm:sqref>D10</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>`
    const o = await openBook(await book({ sheets: [{ name: 'Sheet1', rows: rows([[1]]) + '<row r="10"><c r="A10"><v>1</v></c></row>', tail }] }))
    await sheetOp(o, 0, { op: 'insertRows', at: 0, n: 2 })
    const xml = await (await o.save()).text(SHEET1)
    expect(xml).toContain('<xm:sqref>A12:A14</xm:sqref>')
    expect(xml).toContain('<xm:f>Sheet1!$A$12</xm:f>')
    expect(xml).toContain('<xm:f>Sheet1!A12:A14</xm:f>')
    expect(xml).toContain('<xm:sqref>B12</xm:sqref>')
    expect(xml).toContain('<x14:formula1><xm:f>Sheet1!$A$12:$A$14</xm:f></x14:formula1>')
    expect(xml).toContain('<xm:sqref>D12</xm:sqref>')
    expect(xml).not.toContain('<xm:sqref>A10:A12</xm:sqref>')
  })

  test('deleting the rows an x14 validation applies to takes it away, with its list and the count', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'Sheet1', rows: rows([[1], [2], [3]]), tail: x14dv('$A$1:$A$3', 'D2') }] }))
    await sheetOp(o, 0, { op: 'deleteRows', at: 1, n: 1 })
    const xml = await (await o.save()).text(SHEET1)
    expect(xml).not.toContain('x14:dataValidation')
    expect(xml).not.toContain('<xm:sqref>')
    expect(xml).toContain('</worksheet>')
  })
})

describe('what a cell holds besides its value survives rows written again', () => {
  const cells =
    '<row r="1"><c r="A1" t="inlineStr"><is><r><rPr><b/></rPr><t>Bold</t></r><r><t xml:space="preserve"> plain</t></r></is></c><c r="B1" vm="1" t="e"><v>#VALUE!</v></c><c r="C1"><f t="dataTable" ref="C1:C1" dt2D="0" dtr="0" r1="B3"/><v>3</v></c></row>' +
    '<row r="2"><c r="A2"><f ca="1">B3*2</f><v>2</v></c><c r="B2"><v>0.1</v></c></row>' +
    '<row r="3"><c r="A3" t="inlineStr"><is><t>lead</t><phoneticPr fontId="1"/></is></c><c r="B3"><v>1</v></c></row>'
  const open = async () => openBook(await book({ sheets: [{ name: 'S', rows: cells }] }))

  test('an inserted row keeps vm, the runs of inline text, a data table, ca and the phonetic guides', async () => {
    const o = await open()
    await sheetOp(o, 0, { op: 'insertRows', at: 0, n: 1 })
    const xml = await (await o.save()).text(SHEET1)
    expect(xml).toContain('vm="1"')
    expect(xml).toContain('<is><r><rPr><b/></rPr><t>Bold</t></r><r><t xml:space="preserve"> plain</t></r></is>')
    // (the table's input cell B3 moved to B4 with the row)
    expect(xml).toMatch(/<f t="dataTable" ref="C2:C2" dt2D="0" dtr="0" r1="B4"\/><v>3<\/v>/)
    expect(xml).toMatch(/<f ca="1">B4\*2<\/f>/)
    expect(xml).toContain('<is><t>lead</t><phoneticPr fontId="1"/></is>')
  })

  test('a cell the user gave another value keeps no rich value, runs or data table; the others keep theirs', async () => {
    const o = await open()
    await o.set(0, 'B1', '7')
    await o.set(0, 'A1', 'typed')
    await o.set(0, 'C1', '8')
    const xml = await (await o.save()).text(SHEET1)
    const cell = (ref: string) => new RegExp(`<c r="${ref}"[^>]*>.*?</c>`).exec(xml)![0]
    expect(cell('B1')).not.toContain('vm=')
    expect(cell('A1')).not.toContain('<r>')
    expect(cell('A1')).toContain('typed')
    expect(cell('C1')).not.toContain('dataTable')
    expect(cell('C1')).toContain('<v>8</v>')
    // not edited: still as the file had them
    expect(cell('A3')).toContain('<phoneticPr fontId="1"/>')
    expect(cell('A2')).toContain('ca="1"')
  })

  test('a formula cell computed to another value drops vm, and keeps ca', async () => {
    const o = await openBook(
      await book({ sheets: [{ name: 'S', rows: '<row r="1"><c r="A1"><v>1</v></c><c r="B1" vm="2"><f ca="1">A1+1</f><v>2</v></c></row>' }] }),
    )
    await o.set(0, 'A1', '5')
    await sheetOp(o, 0, { op: 'insertRows', at: 0, n: 1 })
    const xml = await (await o.save()).text(SHEET1)
    const b = /<c r="B2"[^>]*>.*?<\/c>/.exec(xml)![0]
    expect(b).toContain('<f ca="1">A2+1</f>')
    expect(b).toContain('<v>6</v>')
    expect(b).not.toContain('vm=')
  })

  test('inserting a column moves the extras with their cells', async () => {
    const o = await open()
    await sheetOp(o, 0, { op: 'insertCols', at: 0, n: 1 })
    const xml = await (await o.save()).text(SHEET1)
    expect(xml).toMatch(/<c r="C1"[^>]*vm="1"/)
    expect(xml).toMatch(/<f t="dataTable" ref="D1:D1" dt2D="0" dtr="0" r1="C3"\/>/)
  })
})

describe('what other parts and sheets reference follows the cells', () => {
  const PIVOT_CACHE = (sheet: string, ref: string) =>
    `<pivotCacheDefinition xmlns="${MAIN}"><cacheSource type="worksheet"><worksheetSource ref="${ref}" sheet="${sheet}"/></cacheSource></pivotCacheDefinition>`
  const PIVOT_TABLE = `<pivotTableDefinition xmlns="${MAIN}" name="PT"><location ref="E3:G9" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/></pivotTableDefinition>`
  const PT_TYPES = '<Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>'
  const sheetRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>`

  test('inserting rows moves the pivot table and the range its cache reads, and a rename names the sheet', async () => {
    const o = await openBook(
      await book({
        sheets: [{ name: 'Data', rows: rows([[1, 2, 3]]) }],
        types: PT_TYPES,
        parts: {
          'xl/pivotCache/pivotCacheDefinition1.xml': PIVOT_CACHE('Data', 'A1:C10'),
          'xl/pivotTables/pivotTable1.xml': PIVOT_TABLE,
          'xl/worksheets/_rels/sheet1.xml.rels': sheetRels,
        },
      }),
    )
    await sheetOp(o, 0, { op: 'insertRows', at: 0, n: 2 })
    let saved = await o.save()
    expect(await saved.text('xl/pivotCache/pivotCacheDefinition1.xml')).toContain('ref="A3:C12"')
    expect(await saved.text('xl/pivotTables/pivotTable1.xml')).toContain('<location ref="E5:G11"')
    await bookOp(o, { op: 'rename', index: 0, name: 'Numbers' })
    saved = await o.save()
    expect(await saved.text('xl/pivotCache/pivotCacheDefinition1.xml')).toContain('sheet="Numbers"')
  })

  test('the formula of a conditional format and the location of a link on ANOTHER sheet follow rows inserted in the sheet they name', async () => {
    const o = await openBook(
      await book({
        sheets: [
          { name: 'Sheet1', rows: '<row r="10"><c r="A10"><v>1</v></c></row>' },
          {
            name: 'S2',
            rows: rows([[1]]),
            tail:
              '<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>Sheet1!$A$10=1</formula></cfRule></conditionalFormatting>' +
              '<hyperlinks><hyperlink ref="B1" location="Sheet1!A10" display="go"/></hyperlinks>',
          },
        ],
      }),
    )
    await sheetOp(o, 0, { op: 'insertRows', at: 0, n: 2 })
    const xml = await (await o.save()).text(SHEET2)
    expect(xml).toContain('<formula>Sheet1!$A$12=1</formula>')
    expect(xml).toContain('location="Sheet1!A12"')
    // its own cells did not move
    expect(xml).toContain('sqref="A1"')
  })

  test('undoing the insert puts them back', async () => {
    const o = await openBook(
      await book({
        sheets: [
          { name: 'Sheet1', rows: '<row r="10"><c r="A10"><v>1</v></c></row>' },
          { name: 'S2', rows: rows([[1]]), tail: '<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>Sheet1!$A$10=1</formula></cfRule></conditionalFormatting>' },
        ],
      }),
    )
    await sheetOp(o, 0, { op: 'insertRows', at: 0, n: 2 })
    await o.engine.call('xlsx.undo', [])
    const xml = await (await o.save()).text(SHEET2)
    expect(xml).toContain('<formula>Sheet1!$A$10=1</formula>')
  })

  test('a conditional format value that is a formula follows the rows', async () => {
    const o = await openBook(
      await book({
        sheets: [
          {
            name: 'Sheet1',
            rows: rows([[1]]),
            tail: '<conditionalFormatting sqref="A1"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="formula" val="$B$5"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule></conditionalFormatting>',
          },
        ],
      }),
    )
    await sheetOp(o, 0, { op: 'insertRows', at: 0, n: 1 })
    const xml = await (await o.save()).text(SHEET1)
    expect(xml).toContain('<cfvo type="formula" val="$B$6"/>')
    expect(xml).toContain('sqref="A2"')
  })

  test('the cells a form control of the sheet is linked to follow the rows', async () => {
    const o = await openBook(
      await book({
        sheets: [{ name: 'S', rows: rows([[1]]) }],
        parts: {
          'xl/ctrlProps/ctrlProp1.xml': `<formControlPr xmlns="${MAIN}" objectType="Drop" fmlaLink="$B$2" fmlaRange="$A$1:$A$3"/>`,
          'xl/worksheets/_rels/sheet1.xml.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/ctrlProp" Target="../ctrlProps/ctrlProp1.xml"/></Relationships>`,
        },
      }),
    )
    await sheetOp(o, 0, { op: 'insertRows', at: 0, n: 1 })
    expect(await (await o.save()).text('xl/ctrlProps/ctrlProp1.xml')).toContain('fmlaLink="$B$3" fmlaRange="$A$2:$A$4"')
  })
})

describe('the note shapes of sheets and notes nobody changed', () => {
  const types = '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/><Override PartName="/xl/comments2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>'
  const relsFor = (n: number) =>
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/vmlDrawing" Target="../drawings/vmlDrawing${n}.vml"/><Relationship Id="rId2" Type="${REL}/comments" Target="../comments${n}.xml"/></Relationships>`
  const comments = (text: string) =>
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><comments xmlns="${MAIN}"><authors><author>Ann</author></authors><commentList><comment ref="B2" authorId="0" shapeId="0"><text><t>Ann:\n${text}</t></text></comment><comment ref="A3" authorId="0" shapeId="0"><text><t>Ann:\nsecond</t></text></comment></commentList></comments>`
  const HEAD = `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"/>`
  // a note box the user made big and set to show all the time
  const shape = (id: number, r: number, c: number, show: boolean) =>
    `<v:shape id="_x0000_s${id}" type="#_x0000_t202" style="position:absolute;width:300pt;height:150pt;z-index:1;visibility:${show ? 'visible' : 'hidden'}" fillcolor="#ffffe1"><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:Anchor>${c + 1}, 15, ${r}, 2, ${c + 6}, 15, ${r + 8}, 16</x:Anchor>${show ? '<x:Visible/>' : ''}<x:Row>${r}</x:Row><x:Column>${c}</x:Column></x:ClientData></v:shape>`
  const make = () =>
    book({
      sheets: [
        { name: 'A', rows: rows([['a', 'b'], ['c', 'd'], ['e', 'f']]), tail: '<legacyDrawing r:id="rId1"/>' },
        { name: 'B', rows: rows([['a', 'b'], ['c', 'd'], ['e', 'f']]), tail: '<legacyDrawing r:id="rId1"/>' },
      ],
      types,
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels': relsFor(1),
        'xl/worksheets/_rels/sheet2.xml.rels': relsFor(2),
        'xl/comments1.xml': comments('one'),
        'xl/comments2.xml': comments('two'),
        'xl/drawings/vmlDrawing1.vml': HEAD + shape(1025, 1, 1, true) + shape(1026, 2, 0, false) + '</xml>',
        'xl/drawings/vmlDrawing2.vml': HEAD + shape(2049, 1, 1, true) + shape(2050, 2, 0, false) + '</xml>',
      },
    })

  test('a sheet whose notes did not change keeps its VML as it was, when another sheet is edited', async () => {
    const o = await openBook(await make())
    const list = (await o.engine.call('comments.list', [])) as any[]
    const note = list.find((c) => c.text === 'two' && c.at.sheet.endsWith('sheet2.xml'))
    await o.engine.call('comments.set', [note.id, { ...note, text: 'changed' }])
    const saved = await o.save()
    const a = await saved.text('xl/drawings/vmlDrawing1.vml')
    expect(a).toContain('width:300pt;height:150pt')
    expect(a).toContain('visibility:visible')
    expect(a).toContain('<x:Anchor>2, 15, 1, 2, 7, 15, 9, 16</x:Anchor>')
    expect(await saved.text('xl/comments1.xml')).toContain('<author>Ann</author>')
  })

  test('in a sheet that changed, the notes that did not keep their own shape; a note that moved takes its box along', async () => {
    const o = await openBook(await make())
    const list = (await o.engine.call('comments.list', [])) as any[]
    const note = list.find((c) => c.text === 'two' && c.at.sheet.endsWith('sheet2.xml'))
    await o.engine.call('comments.set', [note.id, { ...note, text: 'changed' }])
    await sheetOp(o, 1, { op: 'insertRows', at: 0, n: 1 })
    const saved = await o.save()
    const b = await saved.text('xl/drawings/vmlDrawing2.vml')
    // B2 -> B3 (shown, big), A3 -> A4 (hidden, big)
    expect(b).toContain('<x:Row>2</x:Row><x:Column>1</x:Column>')
    expect(b).toContain('<x:Anchor>2, 15, 2, 2, 7, 15, 10, 16</x:Anchor>')
    expect(b.match(/width:300pt;height:150pt/g)?.length).toBe(2)
    expect(b.match(/visibility:visible/g)?.length).toBe(1)
    // the numbers of the shapes the file had are kept: no two shapes share one
    const ids = [...b.matchAll(/id="(_x0000_s\d+)"/g)].map((m) => m[1])
    expect(new Set(ids).size).toBe(ids.length)
  })
})

describe('the view of a sheet when only part of it changed', () => {
  const view = (inner: string) => `<sheetViews><sheetView workbookViewId="0">${inner}</sheetView></sheetViews>`

  test('a split pane that is not frozen stays when gridlines are turned off', async () => {
    const split = '<pane xSplit="2400" ySplit="1800" topLeftCell="C5" activePane="bottomRight" state="split"/><selection pane="topRight" activeCell="C1" sqref="C1"/><selection pane="bottomRight" activeCell="C5" sqref="C5"/>'
    const o = await openBook(await book({ sheets: [{ name: 'S', head: view(split), rows: rows([[1, 2], [3, 4]]) }] }))
    await sheetOp(o, 0, { op: 'gridlines', show: false })
    const xml = await (await o.save()).text(SHEET1)
    expect(xml).toContain('showGridLines="0"')
    expect(xml).toContain('<pane xSplit="2400" ySplit="1800" topLeftCell="C5" activePane="bottomRight" state="split"/>')
    expect(xml).toContain('<selection pane="topRight" activeCell="C1" sqref="C1"/>')
  })

  test('freezing replaces what was frozen, and keeps the selection that names no pane', async () => {
    const frozen = '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection activeCell="B3" sqref="B3"/><selection pane="bottomLeft" activeCell="A5" sqref="A5"/>'
    const o = await openBook(await book({ sheets: [{ name: 'S', head: view(frozen), rows: rows([[1, 2], [3, 4]]) }] }))
    await sheetOp(o, 0, { op: 'freeze', rows: 2, cols: 1 })
    const xml = await (await o.save()).text(SHEET1)
    expect(xml).toContain('<pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/>')
    expect(xml).not.toContain('<pane ySplit="1"')
    expect(xml).toContain('<selection activeCell="B3" sqref="B3"/>')
    expect(xml).not.toContain('pane="bottomLeft"')
  })

  test('a frozen pane that did not change is not touched by an edit of the grid lines', async () => {
    const frozen = '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A5" sqref="A5"/>'
    const o = await openBook(await book({ sheets: [{ name: 'S', head: view(frozen), rows: rows([[1, 2], [3, 4]]) }] }))
    await sheetOp(o, 0, { op: 'gridlines', show: false })
    const xml = await (await o.save()).text(SHEET1)
    expect(xml).toContain('<selection pane="bottomLeft" activeCell="A5" sqref="A5"/>')
  })
})

describe('line breaks in attribute values', () => {
  test('escAttr writes tab, line feed and carriage return as character references', () => {
    expect(escAttr('a\tb\nc\rd"<&')).toBe('a&#9;b&#10;c&#13;d&quot;&lt;&amp;')
  })

  test('read as XML reads them: written as themselves they are spaces, as references they are kept; a value read and written again means the same', () => {
    const raw = 'a\tb\r\nc\nd&#10;e&#9;f'
    expect(attrValue(raw)).toBe('a b c d\ne\tf')
    const n = rootEl(parseRaw(`<x v="${raw}"/>`))!
    expect(getAttr(n, 'v')).toBe('a b c d\ne\tf')
    setAttr(n, 'v', getAttr(n, 'v'))
    expect(attrValue(/v="([^"]*)"/.exec(n.a)![1])).toBe('a b c d\ne\tf')
  })

  test('a filter value with a line break is written once as a reference, and reads back with its break', async () => {
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([['h'], ['a\nb'], ['c']]), tail: '<autoFilter ref="A1:A3"/>' }] }))
    await sheetOp(o, 0, { op: 'filter', range: { r0: 0, c0: 0, r1: 2, c1: 0 } })
    await sheetOp(o, 0, { op: 'filterBy', col: 0, shown: ['a\nb'] })
    const xml = await (await o.save()).text(SHEET1)
    expect(xml).not.toContain('&amp;#')
    expect(xml).toContain('<filter val="a&#10;b"/>')
  })
})
