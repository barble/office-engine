/**
 * A package after an edit is closed under its relationships: deleting a slide leaves no relationship to it, and no part
 * only it used (its chart, the chart's workbook); deleting a sheet leaves no drawing, chart, table or comment of it;
 * a duplicated slide owns its charts. Each saved file is read again with the engine's own reader.
 */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import type { PresentationMeta } from '../src/core/pptx/types'
import { Engine } from '../src/core/worker/engine'
import { assertPackageClosed, packageProblems, unzipBlob, type Unzipped } from './package-closed'
import { book } from './xlsx-builder'

const sample = new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`))
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const rels = (z: Unzipped, p: string) => strFromU8(z[p])
const edit = (z: Unzipped, p: string, f: (s: string) => string) => {
  const was = strFromU8(z[p])
  const now = f(was)
  if (now === was) throw new Error(`the fixture edit changed nothing in ${p}`)
  z[p] = strToU8(now)
}

async function open(bytes: Uint8Array, name = 'd.pptx') {
  const engine = new Engine(() => {})
  const info = await engine.open(new Blob([bytes as BlobPart]), { name })
  const slides = (ops: object[]) => engine.call('pptx.slides', [ops[0]]) as Promise<PresentationMeta>
  const save = async () => (await engine.call('save', [])) as Blob
  return { engine, info, slides, save }
}

describe('the sample is closed (the helper itself)', () => {
  test('sample.pptx', async () => {
    await assertPackageClosed(new Blob([sample as BlobPart]))
  })
  test('the helper sees a relationship to a part that is gone, and an id that is not one', async () => {
    const z = await unzipBlob(new Blob([sample as BlobPart]))
    delete z['ppt/slides/slide2.xml']
    edit(z, 'ppt/slides/slide1.xml', (s) => s.replace('<a:t>office-engine', '<a:r><a:rPr><a:hlinkClick r:id="rId99"/></a:rPr></a:r><a:t>office-engine'))
    const p = packageProblems(z).join('\n')
    expect(p).toContain('targets ppt/slides/slide2.xml')
    expect(p).toContain('rId99')
  })
})

describe('deleting a slide', () => {
  /** sample.pptx whose first slide links to the second, by a run, by a shape and by the presentation's custom show */
  function linked(): Uint8Array {
    const z = unzipSync(sample)
    edit(z, 'ppt/slides/_rels/slide1.xml.rels', (s) => s.replace('</Relationships>', `<Relationship Id="rId77" Type="${REL}/slide" Target="slide2.xml"/></Relationships>`))
    edit(z, 'ppt/slides/slide1.xml', (s) =>
      s
        .replace('<a:r><a:t>office-engine</a:t></a:r>', '<a:r><a:rPr lang="en-US"><a:hlinkClick r:id="rId77" action="ppaction://hlinksldjump"/></a:rPr><a:t>office-engine</a:t></a:r>')
        .replace('<p:cNvPr id="3" name="Subtitle 2"/>', '<p:cNvPr id="3" name="Subtitle 2"><a:hlinkClick r:id="rId77" action="ppaction://hlinksldjump"/></p:cNvPr>'),
    )
    edit(z, 'ppt/presentation.xml', (s) => s.replace('<p:defaultTextStyle>', '<p:custShowLst><p:custShow name="Tour" id="0"><p:sldLst><p:sld r:id="rId8"/><p:sld r:id="rId9"/></p:sldLst></p:custShow></p:custShowLst><p:defaultTextStyle>'))
    return zipSync(z)
  }

  test('relationships to it, and the links that used them, go (the text and the shape stay)', async () => {
    const src = linked()
    const d = await open(src)
    const meta = await d.slides([{ op: 'delete', index: 1 }])
    expect(meta.count).toBe(4)
    const blob = await d.save()
    const z = await unzipBlob(blob)
    expect(z['ppt/slides/slide2.xml']).toBeUndefined()
    expect(rels(z, 'ppt/slides/_rels/slide1.xml.rels')).not.toContain('slide2.xml')
    const s1 = strFromU8(z['ppt/slides/slide1.xml'])
    expect(s1).not.toContain('rId77')
    expect(s1).not.toContain('hlinkClick')
    expect(s1).toContain('office-engine')
    expect(s1).toContain('name="Subtitle 2"')
    expect(strFromU8(z['ppt/presentation.xml'])).toContain('<p:sld r:id="rId9"/>')
    expect(strFromU8(z['ppt/presentation.xml'])).not.toContain('r:id="rId8"')
    await assertPackageClosed(blob, src)
    // read again by the engine
    const again = await open(new Uint8Array(await blob.arrayBuffer()))
    expect(again.info.pptx!.count).toBe(4)
    expect(((await again.engine.call('pptx.slide', [0])) as any).els.length).toBeGreaterThan(0)
  })

  test('a link to a slide that stays is kept', async () => {
    const src = linked()
    const d = await open(src)
    await d.slides([{ op: 'delete', index: 3 }])
    const z = await unzipBlob(await d.save())
    expect(strFromU8(z['ppt/slides/slide1.xml'])).toContain('r:id="rId77"')
    expect(rels(z, 'ppt/slides/_rels/slide1.xml.rels')).toContain('slide2.xml')
  })

  test('the chart slide takes its chart, its workbook and their content types with it', async () => {
    const d = await open(sample)
    await d.slides([{ op: 'delete', index: 4 }])
    const blob = await d.save()
    const z = await unzipBlob(blob)
    expect(Object.keys(z).filter((k) => /chart|embeddings|slide5/.test(k))).toEqual([])
    expect(strFromU8(z['[Content_Types].xml'])).not.toContain('chart1')
    await assertPackageClosed(blob, sample)
  })

  test('a picture another slide shows stays, one nothing else shows goes', async () => {
    const z = unzipSync(sample)
    // slide 1 shows the picture of slide 3 too
    edit(z, 'ppt/slides/_rels/slide1.xml.rels', (s) => s.replace('</Relationships>', `<Relationship Id="rId78" Type="${REL}/image" Target="../media/image1.png"/></Relationships>`))
    const shared = zipSync(z)
    const a = await open(shared)
    await a.slides([{ op: 'delete', index: 2 }])
    const za = await unzipBlob(await a.save())
    expect(za['ppt/media/image1.png']).toBeDefined()
    await assertPackageClosed(new Blob([zipSync(za) as BlobPart]), shared)
    const b = await open(sample)
    await b.slides([{ op: 'delete', index: 2 }])
    const blob = await b.save()
    expect((await unzipBlob(blob))['ppt/media/image1.png']).toBeUndefined()
    await assertPackageClosed(blob, sample)
  })

  test('what was out of reach in the file stays: only what the edit orphaned goes', async () => {
    const z = unzipSync(sample)
    z['ppt/stray.bin'] = new Uint8Array([1, 2, 3])
    // out of reach, and it points at the picture of slide 3: that stays with it
    z['ppt/strayPart.xml'] = strToU8('<x/>')
    z['ppt/_rels/strayPart.xml.rels'] = strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/image" Target="media/image1.png"/></Relationships>`)
    const src = zipSync(z)
    const d = await open(src)
    await d.slides([{ op: 'delete', index: 2 }])
    const blob = await d.save()
    const out = await unzipBlob(blob)
    expect(out['ppt/stray.bin']).toBeDefined()
    expect(out['ppt/strayPart.xml']).toBeDefined()
    expect(out['ppt/media/image1.png']).toBeDefined()
    await assertPackageClosed(blob, src)
  })

  test('undo brings back the chart and its workbook (bytes included); redo takes them again', async () => {
    const d = await open(sample)
    const before = await unzipBlob(await d.save())
    await d.slides([{ op: 'delete', index: 4 }])
    await d.engine.call('pptx.undo', [])
    const back = await unzipBlob(await d.save())
    expect(back['ppt/embeddings/Microsoft_Excel_Sheet1.xlsx']).toEqual(before['ppt/embeddings/Microsoft_Excel_Sheet1.xlsx'])
    expect(back['ppt/charts/chart1.xml']).toBeDefined()
    expect(packageProblems(back, before)).toEqual([])
    await d.engine.call('pptx.undo', [true])
    const gone = await unzipBlob(await d.save())
    expect(gone['ppt/charts/chart1.xml']).toBeUndefined()
    expect(packageProblems(gone, before)).toEqual([])
  })
})

describe('duplicating a slide', () => {
  test('the copy owns its chart and the chart its workbook; the original is untouched', async () => {
    const d = await open(sample)
    await d.slides([{ op: 'duplicate', index: 4 }])
    const blob = await d.save()
    const z = await unzipBlob(blob)
    const charts = Object.keys(z).filter((k) => /^ppt\/charts\/chart\d+\.xml$/.test(k)).sort()
    expect(charts).toEqual(['ppt/charts/chart1.xml', 'ppt/charts/chart2.xml'])
    const embeds = Object.keys(z).filter((k) => k.startsWith('ppt/embeddings/'))
    expect(embeds.length).toBe(2)
    // each slide has a chart of its own, each chart a workbook of its own
    const targets = ['slide5', 'slide6'].map((s) => /Target="\.\.\/charts\/(chart\d+\.xml)"/.exec(rels(z, `ppt/slides/_rels/${s}.xml.rels`))![1])
    expect(new Set(targets).size).toBe(2)
    const books = charts.map((c) => /Target="\.\.\/embeddings\/([^"]+)"/.exec(rels(z, `ppt/charts/_rels/${c.split('/').pop()}.rels`))![1])
    expect(new Set(books).size).toBe(2)
    expect(z['ppt/embeddings/' + books[1]]).toEqual(z['ppt/embeddings/' + books[0]])
    expect(strFromU8(z['[Content_Types].xml'])).toContain('/ppt/charts/chart2.xml')
    // the layout is shared
    expect(/slideLayout\d+\.xml/.exec(rels(z, 'ppt/slides/_rels/slide6.xml.rels'))![0]).toBe(/slideLayout\d+\.xml/.exec(rels(z, 'ppt/slides/_rels/slide5.xml.rels'))![0])
    await assertPackageClosed(blob, sample)
    // read again; delete the copy: its chart goes, the original keeps its own
    const again = await open(new Uint8Array(await blob.arrayBuffer()))
    expect(again.info.pptx!.count).toBe(6)
    await again.slides([{ op: 'delete', index: 5 }])
    const z2 = await unzipBlob(await again.save())
    expect(Object.keys(z2).filter((k) => /^ppt\/charts\/chart\d+\.xml$/.test(k))).toHaveLength(1)
    expect(Object.keys(z2).filter((k) => k.startsWith('ppt/embeddings/'))).toHaveLength(1)
    expect(packageProblems(z2, z)).toEqual([])
  })

  test('pictures stay shared', async () => {
    const d = await open(sample)
    await d.slides([{ op: 'duplicate', index: 2 }])
    const z = await unzipBlob(await d.save())
    expect(Object.keys(z).filter((k) => k.startsWith('ppt/media/'))).toEqual(['ppt/media/image1.png'])
    expect(packageProblems(z, await unzipBlob(new Blob([sample as BlobPart])))).toEqual([])
  })
})

describe('deleting a sheet', () => {
  const W = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  const OO = 'application/vnd.openxmlformats-officedocument.'
  const xml = (body: string) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${body}`
  const relsXml = (items: [string, string, string][]) =>
    xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.map(([id, t, to]) => `<Relationship Id="${id}" Type="${t}" Target="${to}"/>`).join('')}</Relationships>`)

  /** Sheet2 holds a drawing (a chart with its workbook cache and a picture), a table, comments (legacy and threaded) and a picture Sheet1 shows too */
  async function workbook(): Promise<Blob> {
    const png = new Uint8Array([137, 80, 78, 71])
    return book({
      sheets: [
        { name: 'One', rows: '<row r="1"><c r="A1"><v>1</v></c></row>', tail: '<drawing r:id="rId1"/>' },
        { name: 'Two', rows: '<row r="1"><c r="A1" t="inlineStr"><is><t>x</t></is></c></row>', tail: '<legacyDrawing r:id="rId5"/><drawing r:id="rId1"/><tableParts count="1"><tablePart r:id="rId2"/></tableParts>' },
      ],
      types:
        `<Default Extension="png" ContentType="image/png"/><Default Extension="bin" ContentType="application/octet-stream"/><Default Extension="xlsx" ContentType="${OO}spreadsheetml.sheet"/><Default Extension="vml" ContentType="${OO}vmlDrawing"/>` +
        `<Override PartName="/xl/drawings/drawing1.xml" ContentType="${OO}drawing+xml"/><Override PartName="/xl/drawings/drawing2.xml" ContentType="${OO}drawing+xml"/>` +
        `<Override PartName="/xl/charts/chart1.xml" ContentType="${OO}drawingml.chart+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="${OO}spreadsheetml.table+xml"/>` +
        `<Override PartName="/xl/comments1.xml" ContentType="${OO}spreadsheetml.comments+xml"/>` +
        '<Override PartName="/xl/threadedComments/threadedComment1.xml" ContentType="application/vnd.ms-excel.threadedcomments+xml"/>' +
        '<Override PartName="/xl/persons/person.xml" ContentType="application/vnd.ms-excel.person+xml"/>',
      rels: `<Relationship Id="rIdP" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="persons/person.xml"/>`,
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels': relsXml([['rId1', `${REL}/drawing`, '../drawings/drawing1.xml']]),
        'xl/worksheets/_rels/sheet2.xml.rels': relsXml([
          ['rId1', `${REL}/drawing`, '../drawings/drawing2.xml'],
          ['rId2', `${REL}/table`, '../tables/table1.xml'],
          ['rId3', `${REL}/comments`, '../comments1.xml'],
          ['rId4', 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment', '../threadedComments/threadedComment1.xml'],
          ['rId5', `${REL}/vmlDrawing`, '../drawings/vmlDrawing1.vml'],
        ]),
        // Sheet1's drawing shows the picture Sheet2's drawing shows as well
        'xl/drawings/drawing1.xml': xml(`<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}"><a:blip r:embed="rId1"/></xdr:wsDr>`),
        'xl/drawings/_rels/drawing1.xml.rels': relsXml([['rId1', `${REL}/image`, '../media/shared.png']]),
        'xl/drawings/drawing2.xml': xml(`<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}"><a:blip r:embed="rId1"/><a:blip r:embed="rId2"/><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId3"/></xdr:wsDr>`),
        'xl/drawings/_rels/drawing2.xml.rels': relsXml([
          ['rId1', `${REL}/image`, '../media/shared.png'],
          ['rId2', `${REL}/image`, '../media/only2.png'],
          ['rId3', `${REL}/chart`, '../charts/chart1.xml'],
        ]),
        'xl/charts/chart1.xml': xml(`<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${REL}"><c:externalData r:id="rId1"/></c:chartSpace>`),
        'xl/charts/_rels/chart1.xml.rels': relsXml([['rId1', `${REL}/package`, '../embeddings/Microsoft_Excel_Sheet1.xlsx']]),
        'xl/embeddings/Microsoft_Excel_Sheet1.xlsx': new Uint8Array([80, 75, 3, 4]),
        'xl/media/shared.png': png,
        'xl/media/only2.png': png,
        'xl/tables/table1.xml': xml(`<table xmlns="${W}" id="1" name="T" displayName="T" ref="A1:A1"><tableColumns count="1"><tableColumn id="1" name="c"/></tableColumns></table>`),
        'xl/comments1.xml': xml(`<comments xmlns="${W}"><authors><author>a</author></authors><commentList/></comments>`),
        'xl/threadedComments/threadedComment1.xml': xml('<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"/>'),
        'xl/persons/person.xml': xml('<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"/>'),
        'xl/drawings/vmlDrawing1.vml': '<xml/>',
        'xl/unknown/kept.bin': 'nothing points at me',
      },
    })
  }

  test('its drawings, charts, pictures, tables and comments go; what another sheet or the workbook holds stays', async () => {
    const src = await workbook()
    const was = await unzipBlob(src)
    // (the fixture itself: the stray part is out of reach, the rest is closed)
    expect(packageProblems(was)).toEqual(['xl/unknown/kept.bin is out of reach of the package root'])
    const engine = new Engine(() => {})
    await engine.open(src, {})
    await engine.call('xlsx.bookOp', [{ op: 'delete', index: 1 }])
    const blob = (await engine.call('save', [])) as Blob
    const z = await unzipBlob(blob)
    for (const p of ['xl/worksheets/sheet2.xml', 'xl/worksheets/_rels/sheet2.xml.rels', 'xl/drawings/drawing2.xml', 'xl/drawings/_rels/drawing2.xml.rels', 'xl/charts/chart1.xml', 'xl/charts/_rels/chart1.xml.rels', 'xl/embeddings/Microsoft_Excel_Sheet1.xlsx', 'xl/media/only2.png', 'xl/tables/table1.xml', 'xl/comments1.xml', 'xl/threadedComments/threadedComment1.xml', 'xl/drawings/vmlDrawing1.vml']) {
      expect(z[p], p).toBeUndefined()
    }
    for (const p of ['xl/worksheets/sheet1.xml', 'xl/drawings/drawing1.xml', 'xl/media/shared.png', 'xl/persons/person.xml', 'xl/unknown/kept.bin']) expect(z[p], p).toBeDefined()
    const ct = strFromU8(z['[Content_Types].xml'])
    for (const gone of ['drawing2', 'chart1', 'table1', 'comments1', 'threadedComment1']) expect(ct).not.toContain(gone)
    expect(packageProblems(z, was)).toEqual([])
    await assertPackageClosed(blob, src)
  })
})

// ---------------------------------------------------------------- slide zoom

describe('slide zoom', () => {
  const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
  const XFRM = '<a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="1028700"/></a:xfrm>'
  /** a zoom the way PowerPoint writes it: the zoom itself in a Choice, a picture that jumps to the slide in the Fallback; both show one thumbnail */
  const zoom = (kind: 'sldZm' | 'secZm', id: number, to: number, rSlide: string, rImg: string) =>
    `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice xmlns:pslz="http://schemas.microsoft.com/office/powerpoint/2016/slidezoom" Requires="pslz">` +
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Zoom ${id}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>` +
    `<p:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="1028700"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/powerpoint/2016/slidezoom">` +
    `<pslz:${kind}><pslz:${kind}Obj ${kind === 'sldZm' ? `sldId="${to}"` : `sectionId="{22222222-2222-2222-2222-222222222222}"`} cId="1"><pslz:zmPr id="{11111111-1111-1111-1111-11111111111${id % 10}}" returnToParent="0" transitionDur="1000">` +
    `<p166:blipFill xmlns:p166="http://schemas.microsoft.com/office/powerpoint/2016/6/main"><a:blip r:embed="${rImg}"/><a:stretch><a:fillRect/></a:stretch></p166:blipFill>` +
    `<p166:spPr xmlns:p166="http://schemas.microsoft.com/office/powerpoint/2016/6/main">${XFRM}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p166:spPr>` +
    `</pslz:zmPr></pslz:${kind}Obj></pslz:${kind}></a:graphicData></a:graphic></p:graphicFrame></mc:Choice>` +
    `<mc:Fallback><p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Zoom ${id}"><a:hlinkClick r:id="${rSlide}" action="ppaction://hlinksldjump"/></p:cNvPr><p:cNvPicPr><a:picLocks noGrp="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
    `<p:blipFill><a:blip r:embed="${rImg}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${XFRM}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></mc:Fallback></mc:AlternateContent>`

  /**
   * sample.pptx whose first slide holds two slide zooms to the second slide (sldId 257), showing one thumbnail only they
   * use; with `section`, also a section zoom (its fallback picture jumps to that slide too) with a thumbnail of its own
   */
  function zoomed(section = false): Uint8Array {
    const z = unzipSync(sample)
    const sec = section ? `<Relationship Id="rId79" Type="${REL}/image" Target="../media/zoom2.png"/>` : ''
    edit(z, 'ppt/slides/_rels/slide1.xml.rels', (s) => s.replace('</Relationships>', `<Relationship Id="rId77" Type="${REL}/slide" Target="slide2.xml"/><Relationship Id="rId78" Type="${REL}/image" Target="../media/zoom1.png"/>${sec}</Relationships>`))
    z['ppt/media/zoom1.png'] = new Uint8Array([137, 80, 78, 71, 1])
    if (section) z['ppt/media/zoom2.png'] = new Uint8Array([137, 80, 78, 71, 2])
    const zooms = zoom('sldZm', 9, 257, 'rId77', 'rId78') + zoom('sldZm', 10, 257, 'rId77', 'rId78') + (section ? zoom('secZm', 11, 0, 'rId77', 'rId79') : '')
    edit(z, 'ppt/slides/slide1.xml', (s) => s.replace('</p:spTree>', zooms + '</p:spTree>'))
    return zipSync(z)
  }

  test('deleting the target removes the zoom (and the thumbnail only it showed), not the slide it is on', async () => {
    const src = zoomed()
    await assertPackageClosed(new Blob([src as BlobPart]))
    const d = await open(src)
    await d.slides([{ op: 'delete', index: 1 }])
    const blob = await d.save()
    const z = await unzipBlob(blob)
    const s1 = strFromU8(z['ppt/slides/slide1.xml'])
    expect(s1).not.toContain('AlternateContent')
    expect(s1).not.toContain('ZmObj')
    expect(s1).not.toContain('rId77')
    expect(s1).not.toContain('rId78')
    expect(s1).toContain('office-engine')
    expect(rels(z, 'ppt/slides/_rels/slide1.xml.rels')).not.toMatch(/slide2\.xml|zoom1\.png/)
    expect(z['ppt/media/zoom1.png']).toBeUndefined()
    await assertPackageClosed(blob, src)
    // undo: the zoom and its thumbnail come back as they were
    await d.engine.call('pptx.undo', [])
    const back = await unzipBlob(await d.save())
    expect(strFromU8(back['ppt/slides/slide1.xml'])).toBe(strFromU8(unzipSync(src)['ppt/slides/slide1.xml']))
    expect(back['ppt/media/zoom1.png']).toEqual(new Uint8Array([137, 80, 78, 71, 1]))
    expect(packageProblems(back, await unzipBlob(src))).toEqual([])
  })

  test('a section zoom stays (its section does): only the jump of its fallback picture to the deleted slide goes', async () => {
    const src = zoomed(true)
    await assertPackageClosed(new Blob([src as BlobPart]))
    const d = await open(src)
    await d.slides([{ op: 'delete', index: 1 }])
    const blob = await d.save()
    const z = await unzipBlob(blob)
    const s1 = strFromU8(z['ppt/slides/slide1.xml'])
    expect(s1).not.toContain('sldZmObj')
    expect(s1).toContain('secZmObj')
    expect(s1).not.toContain('rId77')
    expect(s1).not.toContain('rId78')
    expect(s1).toContain('r:embed="rId79"')
    expect(rels(z, 'ppt/slides/_rels/slide1.xml.rels')).toContain('zoom2.png')
    expect(z['ppt/media/zoom1.png']).toBeUndefined()
    expect(z['ppt/media/zoom2.png']).toBeDefined()
    await assertPackageClosed(blob, src)
  })

  test('a zoom to a slide that stays is kept', async () => {
    const d = await open(zoomed())
    await d.slides([{ op: 'delete', index: 3 }])
    const z = await unzipBlob(await d.save())
    expect(strFromU8(z['ppt/slides/slide1.xml'])).toContain('sldZmObj')
    expect(z['ppt/media/zoom1.png']).toBeDefined()
  })

  test('a copy of the slide with the zoom has its own, correct relationships; deleting the target clears both', async () => {
    const src = zoomed()
    const d = await open(src)
    await d.slides([{ op: 'duplicate', index: 0 }])
    const blob = await d.save()
    const z = await unzipBlob(blob)
    // (the copy is slide6: the thumbnail and the target are shared, nothing a slide owns is in the zoom)
    expect(rels(z, 'ppt/slides/_rels/slide6.xml.rels')).toContain('Target="slide2.xml"')
    expect(rels(z, 'ppt/slides/_rels/slide6.xml.rels')).toContain('Target="../media/zoom1.png"')
    expect(strFromU8(z['ppt/slides/slide6.xml'])).toContain('sldId="257"')
    await assertPackageClosed(blob, src)
    // the copy (index 1, right after its original) goes: the original keeps its zoom and the thumbnail
    const copyGone = await open(new Uint8Array(await blob.arrayBuffer()))
    await copyGone.slides([{ op: 'delete', index: 1 }])
    const kept = await unzipBlob(await copyGone.save())
    expect(strFromU8(kept['ppt/slides/slide1.xml'])).toContain('sldZmObj')
    expect(kept['ppt/media/zoom1.png']).toBeDefined()
    // the target (slide2, now index 2) goes: the zooms of both go, and the thumbnail with the last of them
    const again = await open(new Uint8Array(await blob.arrayBuffer()))
    await again.slides([{ op: 'delete', index: 2 }])
    const out = await again.save()
    const zo = await unzipBlob(out)
    expect(Object.keys(zo).filter((k) => k.includes('zoom1'))).toEqual([])
    for (const s of ['slide1', 'slide6']) {
      expect(zo[`ppt/slides/${s}.xml`]).toBeDefined()
      expect(strFromU8(zo[`ppt/slides/${s}.xml`])).not.toContain('ZmObj')
    }
    await assertPackageClosed(out, src)
  })
})

// ---------------------------------------------------------------- pivot caches

describe('deleting a sheet with pivot tables', () => {
  const OO = 'application/vnd.openxmlformats-officedocument.'
  const xml = (body: string) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${body}`
  const rl = (items: [string, string, string][]) =>
    xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.map(([id, t, to]) => `<Relationship Id="${id}" Type="${t}" Target="${to}"/>`).join('')}</Relationships>`)
  const cacheDef = (sheet: string) =>
    xml(`<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${REL}" r:id="rId1" recordCount="1"><cacheSource type="worksheet"><worksheetSource ref="A1:A2" sheet="${sheet}"/></cacheSource><cacheFields count="1"><cacheField name="f"><sharedItems/></cacheField></cacheFields></pivotCacheDefinition>`)
  const table = (n: number, cache: number) =>
    xml(`<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="PT${n}" cacheId="${cache}" dataCaption="Values"><location ref="A3:B5" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="1"><pivotField showAll="0"/></pivotFields></pivotTableDefinition>`)

  /**
   * Data, P1, P2. Cache 1 is used by a table on P1 and one on P2; cache 2 by a table on P1 only; cache 3 (its source is the sheet P1)
   * by a table on P2 only.
   */
  async function workbook(): Promise<Blob> {
    const base = await book({
      sheets: [
        { name: 'Data', rows: '<row r="1"><c r="A1"><v>1</v></c></row>' },
        { name: 'P1', rows: '<row r="1"><c r="A1"><v>1</v></c></row>' },
        { name: 'P2', rows: '<row r="1"><c r="A1"><v>1</v></c></row>' },
      ],
      types:
        [1, 2, 3].map((n) => `<Override PartName="/xl/pivotCache/pivotCacheDefinition${n}.xml" ContentType="${OO}spreadsheetml.pivotCacheDefinition+xml"/><Override PartName="/xl/pivotCache/pivotCacheRecords${n}.xml" ContentType="${OO}spreadsheetml.pivotCacheRecords+xml"/>`).join('') +
        [1, 2, 3, 4].map((n) => `<Override PartName="/xl/pivotTables/pivotTable${n}.xml" ContentType="${OO}spreadsheetml.pivotTable+xml"/>`).join(''),
      rels: [1, 2, 3].map((n) => `<Relationship Id="rIdC${n}" Type="${REL}/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition${n}.xml"/>`).join(''),
      parts: {
        'xl/worksheets/_rels/sheet2.xml.rels': rl([['rId1', `${REL}/pivotTable`, '../pivotTables/pivotTable1.xml'], ['rId2', `${REL}/pivotTable`, '../pivotTables/pivotTable2.xml']]),
        'xl/worksheets/_rels/sheet3.xml.rels': rl([['rId1', `${REL}/pivotTable`, '../pivotTables/pivotTable3.xml'], ['rId2', `${REL}/pivotTable`, '../pivotTables/pivotTable4.xml']]),
        'xl/pivotTables/pivotTable1.xml': table(1, 1),
        'xl/pivotTables/pivotTable2.xml': table(2, 2),
        'xl/pivotTables/pivotTable3.xml': table(3, 1),
        'xl/pivotTables/pivotTable4.xml': table(4, 3),
        'xl/pivotTables/_rels/pivotTable1.xml.rels': rl([['rId1', `${REL}/pivotCacheDefinition`, '../pivotCache/pivotCacheDefinition1.xml']]),
        'xl/pivotTables/_rels/pivotTable2.xml.rels': rl([['rId1', `${REL}/pivotCacheDefinition`, '../pivotCache/pivotCacheDefinition2.xml']]),
        'xl/pivotTables/_rels/pivotTable3.xml.rels': rl([['rId1', `${REL}/pivotCacheDefinition`, '../pivotCache/pivotCacheDefinition1.xml']]),
        'xl/pivotTables/_rels/pivotTable4.xml.rels': rl([['rId1', `${REL}/pivotCacheDefinition`, '../pivotCache/pivotCacheDefinition3.xml']]),
        'xl/pivotCache/pivotCacheDefinition1.xml': cacheDef('Data'),
        'xl/pivotCache/pivotCacheDefinition2.xml': cacheDef('Data'),
        'xl/pivotCache/pivotCacheDefinition3.xml': cacheDef('P1'),
        ...Object.fromEntries([1, 2, 3].flatMap((n) => [
          [`xl/pivotCache/_rels/pivotCacheDefinition${n}.xml.rels`, rl([['rId1', `${REL}/pivotCacheRecords`, `pivotCacheRecords${n}.xml`]])],
          [`xl/pivotCache/pivotCacheRecords${n}.xml`, xml(`<pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0"/>`)],
        ])),
      },
    })
    const z = unzipSync(new Uint8Array(await base.arrayBuffer()))
    edit(z, 'xl/workbook.xml', (s) => s.replace('</workbook>', '<pivotCaches><pivotCache cacheId="1" r:id="rIdC1"/><pivotCache cacheId="2" r:id="rIdC2"/><pivotCache cacheId="3" r:id="rIdC3"/></pivotCaches></workbook>'))
    return new Blob([zipSync(z) as BlobPart])
  }
  const deleteSheet = async (src: Blob, ...indices: number[]) => {
    const engine = new Engine(() => {})
    await engine.open(src, {})
    for (const index of indices) await engine.call('xlsx.bookOp', [{ op: 'delete', index }])
    return (await engine.call('save', [])) as Blob
  }

  test('a cache no table uses any more goes with its records; the ones a table still uses stay (a source sheet that is gone does not matter)', async () => {
    const src = await workbook()
    await assertPackageClosed(src)
    const blob = await deleteSheet(src, 1) // P1
    const z = await unzipBlob(blob)
    const wb = strFromU8(z['xl/workbook.xml'])
    expect(wb).toContain('cacheId="1"')
    expect(wb).toContain('cacheId="3"')
    expect(wb).not.toContain('cacheId="2"')
    expect(rels(z, 'xl/_rels/workbook.xml.rels')).not.toContain('pivotCacheDefinition2')
    for (const p of ['xl/pivotCache/pivotCacheDefinition2.xml', 'xl/pivotCache/pivotCacheRecords2.xml', 'xl/pivotCache/_rels/pivotCacheDefinition2.xml.rels', 'xl/pivotTables/pivotTable1.xml', 'xl/pivotTables/pivotTable2.xml']) expect(z[p], p).toBeUndefined()
    for (const p of ['xl/pivotCache/pivotCacheDefinition1.xml', 'xl/pivotCache/pivotCacheRecords1.xml', 'xl/pivotCache/pivotCacheDefinition3.xml', 'xl/pivotCache/pivotCacheRecords3.xml', 'xl/pivotTables/pivotTable3.xml']) expect(z[p], p).toBeDefined()
    const ct = strFromU8(z['[Content_Types].xml'])
    expect(ct).not.toContain('pivotCacheDefinition2')
    expect(ct).not.toContain('pivotCacheRecords2')
    expect(ct).toContain('pivotCacheRecords3')
    await assertPackageClosed(blob, src)
  })

  test('with every table gone, the caches and the <pivotCaches> list are gone too', async () => {
    const src = await workbook()
    const blob = await deleteSheet(src, 1, 1) // P1, then P2
    const z = await unzipBlob(blob)
    expect(strFromU8(z['xl/workbook.xml'])).not.toContain('pivotCache')
    expect(Object.keys(z).filter((k) => /pivot/i.test(k))).toEqual([])
    expect(strFromU8(z['[Content_Types].xml'])).not.toMatch(/pivot/i)
    await assertPackageClosed(blob, src)
  })

  test('a workbook with an unused cache and no deletion is left as it is', async () => {
    const src = await workbook()
    const engine = new Engine(() => {})
    await engine.open(src, {})
    await engine.call('xlsx.bookOp', [{ op: 'rename', index: 0, name: 'Data2' }])
    const z = await unzipBlob((await engine.call('save', [])) as Blob)
    expect(Object.keys(z).filter((k) => /pivotCache\/pivotCacheDefinition\d\.xml$/.test(k))).toHaveLength(3)
  })
})

// ---------------------------------------------------------------- comments

describe('xlsx comments leave no part behind', () => {
  const OO = 'application/vnd.openxmlformats-officedocument.'
  const TC = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments'
  const xml = (body: string) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${body}`
  const rl = (items: [string, string, string][]) =>
    xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.map(([id, t, to]) => `<Relationship Id="${id}" Type="${t}" Target="${to}"/>`).join('')}</Relationships>`)
  const TREL = 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment'
  const note = (n: number) =>
    `<v:shape id="_x0000_s${1024 * n + 1}" type="#_x0000_t202"><x:ClientData ObjectType="Note"><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape>`

  /** the parts Excel writes for the threaded comment of one sheet (n = 1, 2); the VML has a picture of its own */
  const sheetParts = (n: number): Record<string, string | Uint8Array> => ({
    [`xl/worksheets/_rels/sheet${n}.xml.rels`]: rl([
      ['rId1', `${REL}/comments`, `../comments${n}.xml`],
      ['rId2', `${REL}/vmlDrawing`, `../drawings/vmlDrawing${n}.vml`],
      ['rId3', TREL, `../threadedComments/threadedComment${n}.xml`],
    ]),
    [`xl/comments${n}.xml`]: xml(`<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>tc={0000000${n}-0000-4000-8000-000000000000}</author></authors><commentList><comment ref="A1" authorId="0" shapeId="0"><text><t>[Threaded comment]</t></text></comment></commentList></comments>`),
    [`xl/drawings/vmlDrawing${n}.vml`]: `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"/>${note(n)}</xml>`,
    [`xl/drawings/_rels/vmlDrawing${n}.vml.rels`]: rl([['rId1', `${REL}/image`, `../media/note${n}.png`]]),
    [`xl/media/note${n}.png`]: new Uint8Array([137, 80, 78, 71, n]),
    [`xl/threadedComments/threadedComment${n}.xml`]: xml(`<ThreadedComments xmlns="${TC}"><threadedComment ref="A1" dT="2026-11-01T10:00:00.00" personId="{AAAAAAAA-0000-4000-8000-000000000000}" id="{0000000${n}-0000-4000-8000-000000000000}"><text>hello ${n}</text></threadedComment></ThreadedComments>`),
  })
  const types = (ns: number[]) =>
    `<Default Extension="png" ContentType="image/png"/><Default Extension="vml" ContentType="${OO}vmlDrawing"/>` +
    '<Override PartName="/xl/persons/person.xml" ContentType="application/vnd.ms-excel.person+xml"/>' +
    ns.map((n) => `<Override PartName="/xl/comments${n}.xml" ContentType="${OO}spreadsheetml.comments+xml"/><Override PartName="/xl/threadedComments/threadedComment${n}.xml" ContentType="application/vnd.ms-excel.threadedcomments+xml"/>`).join('')

  /** sheets S1 (and S2 when `two`) with a threaded comment each, and a sheet Plain without; one persons part */
  function workbook(two: boolean): Promise<Blob> {
    const ns = two ? [1, 2] : [1]
    return book({
      sheets: [
        ...ns.map((n) => ({ name: `S${n}`, rows: '<row r="1"><c r="A1"><v>1</v></c></row>', tail: '<legacyDrawing r:id="rId2"/>' })),
        { name: 'Plain', rows: '<row r="1"><c r="A1"><v>1</v></c></row>' },
      ],
      types: types(ns),
      rels: `<Relationship Id="rIdP" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="persons/person.xml"/>`,
      parts: {
        ...Object.assign({}, ...ns.map(sheetParts)),
        'xl/persons/person.xml': xml(`<personList xmlns="${TC}"><person displayName="Ann" id="{AAAAAAAA-0000-4000-8000-000000000000}" userId="ann" providerId="None"/></personList>`),
      },
    })
  }
  const open = async (src: Blob) => {
    const engine = new Engine(() => {})
    await engine.open(src, {})
    return engine
  }
  const dropComments = async (engine: Engine, sheetPath: string) => {
    const list = (await engine.call('comments.list', [])) as { id: string; at?: { sheet: string } }[]
    for (const c of list) if (c.at?.sheet === sheetPath) await engine.call('comments.set', [c.id, null])
  }

  test('the fixture is closed and its comments are read', async () => {
    const src = await workbook(true)
    await assertPackageClosed(src)
    expect(((await (await open(src)).call('comments.list', [])) as unknown[]).length).toBe(2)
  })

  test('the last comment of the last threaded sheet: comments, VML with its picture, threaded comments, persons, links and types all go', async () => {
    const src = await workbook(false)
    const engine = await open(src)
    await dropComments(engine, 'xl/worksheets/sheet1.xml')
    const blob = (await engine.call('save', [])) as Blob
    const z = await unzipBlob(blob)
    expect(Object.keys(z).filter((k) => /comment|persons|vml|note1/i.test(k))).toEqual([])
    expect(strFromU8(z['xl/worksheets/sheet1.xml'])).not.toContain('legacyDrawing')
    expect(rels(z, 'xl/_rels/workbook.xml.rels')).not.toContain('person')
    expect(rels(z, 'xl/worksheets/_rels/sheet1.xml.rels')).not.toMatch(/comments|vmlDrawing|threadedComment/i)
    expect(strFromU8(z['[Content_Types].xml'])).not.toMatch(/comment|person/i)
    await assertPackageClosed(blob, src)
  })

  test('persons stay while another sheet has a threaded comment', async () => {
    const src = await workbook(true)
    const engine = await open(src)
    await dropComments(engine, 'xl/worksheets/sheet1.xml')
    const blob = (await engine.call('save', [])) as Blob
    const z = await unzipBlob(blob)
    expect(z['xl/persons/person.xml']).toBeDefined()
    expect(rels(z, 'xl/_rels/workbook.xml.rels')).toContain('person')
    expect(z['xl/threadedComments/threadedComment2.xml']).toBeDefined()
    expect(z['xl/threadedComments/threadedComment1.xml']).toBeUndefined()
    expect(z['xl/media/note1.png']).toBeUndefined()
    expect(z['xl/media/note2.png']).toBeDefined()
    await assertPackageClosed(blob, src)
  })

  test('deleting the only sheet with comments takes persons along; deleting one of two keeps them', async () => {
    const one = await workbook(false)
    const a = await open(one)
    await a.call('xlsx.bookOp', [{ op: 'delete', index: 0 }])
    const za = await unzipBlob((await a.call('save', [])) as Blob)
    expect(Object.keys(za).filter((k) => /comment|persons|vml|note1/i.test(k))).toEqual([])
    expect(rels(za, 'xl/_rels/workbook.xml.rels')).not.toContain('person')
    expect(strFromU8(za['[Content_Types].xml'])).not.toMatch(/comment|person/i)
    await assertPackageClosed(new Blob([zipSync(za) as BlobPart]), one)

    const two = await workbook(true)
    const b = await open(two)
    await b.call('xlsx.bookOp', [{ op: 'delete', index: 0 }])
    const blob = (await b.call('save', [])) as Blob
    const zb = await unzipBlob(blob)
    expect(zb['xl/persons/person.xml']).toBeDefined()
    expect(zb['xl/threadedComments/threadedComment2.xml']).toBeDefined()
    expect(Object.keys(zb).filter((k) => /comment1|vmlDrawing1|note1/i.test(k))).toEqual([])
    await assertPackageClosed(blob, two)
  })
})
