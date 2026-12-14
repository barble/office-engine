import { describe, expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import { paraSpec } from '../src/core/docx/spec'
import type { Block, EditResult, Inline, Paragraph } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx } from './docx-builder'

/**
 * An edited paragraph is written again from the model: what the model does not hold of the paragraph is lost. These are
 * the paragraphs one edit (a "!" after the first text, or what `edit` does to the runs) must leave as they were.
 */
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const LINK = `<Relationship Id="rId50" Type="${R}/hyperlink" Target="https://example.com/" TargetMode="External"/>`

async function editSave(body: string, edit?: (runs: Inline[]) => Inline[], parts: { rels?: string } = { rels: LINK }) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(await bareDocx(body, parts), {})
  await engine.call('docx.start', [])
  const ps = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data as Block[]).filter((b): b is Paragraph => b.t === 'p')
  for (const p of ps) {
    const runs = edit ? edit(p.runs) : p.runs.map((r, i) => (i === 0 && r.t === 'text' ? { ...r, text: r.text + '!' } : r))
    await engine.call('docx.edit', [{ anchor: p.pid, list: [paraSpec([{ ...p, runs, edited: true }])] }])
  }
  const saved = (await engine.call('save', [])) as Blob
  const xml = await (await ZipArchive.open(new BlobSource(saved))).text('word/document.xml')
  const out = xml.slice(xml.indexOf('<w:body>'), xml.indexOf('<w:sectPr'))
  return { ps, xml: out, paras: out.split('</w:p>').filter((x) => x.includes('<w:p')).map((x) => x + '</w:p>') }
}

describe('an edited paragraph keeps what the model does not edit', () => {
  test('w:sym stays a symbol of its font, one character in the model', async () => {
    const body = '<w:p><w:r><w:t>A</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:sym w:font="Wingdings" w:char="F0E0"/></w:r><w:r><w:t>B</w:t></w:r></w:p>'
    const { ps, xml } = await editSave(body)
    expect(ps[0].runs.map((r) => r.t)).toEqual(['text', 'ref', 'text'])
    const sym = ps[0].runs[1]
    expect(sym.t === 'ref' && sym.sym).toEqual({ font: 'Wingdings', char: 'F0E0' })
    // the view shows the glyph in its font, as before
    expect(sym.t === 'ref' && sym.text).toBe('à')
    expect(sym.t === 'ref' && sym.s.font).toContain('Wingdings')
    expect(xml).toContain('<w:r><w:rPr><w:b/></w:rPr><w:sym w:font="Wingdings" w:char="F0E0"/></w:r>')
    expect(xml).not.toContain('à')
  })

  test('a symbol sharing a run with text is written back alone, once', async () => {
    const body = '<w:p><w:r><w:t>x</w:t><w:sym w:font="Symbol" w:char="F061"/><w:t>y</w:t></w:r></w:p>'
    const { xml } = await editSave(body)
    expect(xml.match(/<w:sym /g)?.length).toBe(1)
    expect(xml).toContain('<w:sym w:font="Symbol" w:char="F061"/>')
  })

  test('the paragraph mark\'s run properties are not given to the runs of the paragraph', async () => {
    const body = '<w:p><w:pPr><w:rPr><w:b/><w:sz w:val="40"/></w:rPr></w:pPr><w:r><w:t>Plain</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>own</w:t></w:r></w:p>'
    const { xml } = await editSave(body)
    expect(xml).toContain('<w:r><w:t xml:space="preserve">Plain!</w:t></w:r>')
    expect(xml).toContain('<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">own</w:t></w:r>')
    expect(xml).toContain('<w:pPr><w:rPr><w:b/><w:sz w:val="40"/></w:rPr></w:pPr>')
  })

  test('text typed in (no source run) starts from the paragraph mark\'s properties', async () => {
    const body = '<w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:t>old</w:t></w:r></w:p>'
    const { xml } = await editSave(body, (runs) => runs.map((r) => (r.t === 'text' ? { ...r, text: 'new', src: undefined } : r)))
    expect(xml).toContain('<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">new</w:t></w:r>')
  })

  test('a bookmark stays between the runs it stood between', async () => {
    const body =
      '<w:p><w:r><w:t xml:space="preserve">Pre </w:t></w:r><w:bookmarkStart w:id="7" w:name="bm1"/><w:r><w:t>marked</w:t></w:r><w:bookmarkEnd w:id="7"/><w:r><w:t xml:space="preserve"> post</w:t></w:r></w:p>'
    const { xml } = await editSave(body)
    expect(xml).toContain(
      '<w:r><w:t xml:space="preserve">Pre !</w:t></w:r><w:bookmarkStart w:id="7" w:name="bm1"/><w:r><w:t xml:space="preserve">marked</w:t></w:r><w:bookmarkEnd w:id="7"/><w:r><w:t xml:space="preserve"> post</w:t></w:r>',
    )
  })

  test('a bookmark goes on around its text when the text before it changes length, and when its own text is edited', async () => {
    const body =
      '<w:p><w:r><w:t xml:space="preserve">Pre </w:t></w:r><w:bookmarkStart w:id="7" w:name="bm1"/><w:r><w:t>marked</w:t></w:r><w:bookmarkEnd w:id="7"/><w:r><w:t xml:space="preserve"> post</w:t></w:r></w:p>'
    const { xml } = await editSave(body, (runs) => runs.map((r) => (r.t === 'text' && r.text === 'marked' ? { ...r, text: 'MARKED' } : r)))
    expect(xml).toContain('<w:bookmarkStart w:id="7" w:name="bm1"/><w:r><w:t xml:space="preserve">MARKED</w:t></w:r><w:bookmarkEnd w:id="7"/>')
    expect(xml.indexOf('Pre ')).toBeLessThan(xml.indexOf('bookmarkStart'))
  })

  test('a bookmark whose runs are all gone goes to the paragraph\'s ends, as before; one after the last run stays last', async () => {
    const body =
      '<w:p><w:r><w:t>a</w:t></w:r><w:bookmarkStart w:id="1" w:name="gone"/><w:r><w:t>b</w:t></w:r><w:bookmarkEnd w:id="1"/><w:r><w:t>c</w:t></w:r><w:bookmarkStart w:id="2" w:name="tail"/></w:p>'
    const { xml } = await editSave(body, (runs) => [{ t: 'text', text: 'retyped', s: {} }, ...runs.slice(0, 0)])
    expect(xml).toMatch(/<w:p><w:bookmarkStart w:id="1" w:name="gone"\/><w:r>.*retyped.*<\/w:r><w:bookmarkEnd w:id="1"\/><w:bookmarkStart w:id="2" w:name="tail"\/><\/w:p>/)
  })

  test('permission ranges and move ranges are points too', async () => {
    const body =
      '<w:p><w:r><w:t xml:space="preserve">a </w:t></w:r><w:permStart w:id="5" w:edGrp="everyone"/><w:r><w:t>b</w:t></w:r><w:permEnd w:id="5"/><w:r><w:t xml:space="preserve"> c</w:t></w:r></w:p>'
    const { xml } = await editSave(body)
    expect(xml).toContain('<w:permStart w:id="5" w:edGrp="everyone"/><w:r><w:t xml:space="preserve">b</w:t></w:r><w:permEnd w:id="5"/>')
  })

  test('a hyperlink keeps its tooltip, history, frame and document location', async () => {
    const body =
      '<w:p><w:r><w:t xml:space="preserve">Link: </w:t></w:r><w:hyperlink r:id="rId50" w:tooltip="Hover me" w:history="1" w:tgtFrame="_blank" w:docLocation="sec2"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>site</w:t></w:r></w:hyperlink></w:p>'
    const { xml } = await editSave(body)
    expect(xml).toContain('<w:hyperlink r:id="rId50" w:tooltip="Hover me" w:history="1" w:tgtFrame="_blank" w:docLocation="sec2"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t xml:space="preserve">site</w:t></w:r></w:hyperlink>')
  })

  test('two hyperlinks of one target stay two; an internal link keeps its anchor and attributes', async () => {
    const body =
      '<w:p><w:r><w:t>x</w:t></w:r><w:hyperlink w:anchor="top" w:tooltip="t1"><w:r><w:t>a</w:t></w:r></w:hyperlink><w:hyperlink w:anchor="top" w:tooltip="t2"><w:r><w:t>b</w:t></w:r></w:hyperlink></w:p>'
    const { xml } = await editSave(body)
    expect(xml).toContain('<w:hyperlink w:anchor="top" w:tooltip="t1"><w:r><w:t xml:space="preserve">a</w:t></w:r></w:hyperlink><w:hyperlink w:anchor="top" w:tooltip="t2"><w:r><w:t xml:space="preserve">b</w:t></w:r></w:hyperlink>')
  })

  test('text typed at the end of a link goes on in that link', async () => {
    const body = '<w:p><w:hyperlink r:id="rId50" w:tooltip="Hover me"><w:r><w:t>site</w:t></w:r></w:hyperlink></w:p>'
    const { xml } = await editSave(body, (runs) => [...runs, { ...(runs[0] as Extract<Inline, { t: 'text' }>), text: '!', src: undefined }])
    expect(xml.match(/<w:hyperlink /g)?.length).toBe(1)
    expect(xml).toContain('w:tooltip="Hover me"')
  })

  test('tracked changes keep their ids; a change split by editing, and a copy, get fresh ones', async () => {
    const body =
      '<w:p><w:ins w:id="3" w:author="Bob" w:date="2024-01-01T00:00:00Z"><w:r><w:t>inserted</w:t></w:r></w:ins><w:del w:id="4" w:author="Bob" w:date="2024-01-01T00:00:00Z"><w:r><w:delText>deleted</w:delText></w:r></w:del></w:p>'
    const kept = await editSave(body)
    expect(kept.xml).toContain('<w:ins w:id="3" w:author="Bob"')
    expect(kept.xml).toContain('<w:del w:id="4" w:author="Bob"')
    // (text typed into it, not tracked: two pieces of the change; two pieces side by side are one change again)
    const split = await editSave(body, (runs) =>
      runs.flatMap((r): Inline[] => (r.t === 'text' && r.tc?.k === 'ins' ? [{ ...r, text: 'ins' }, { t: 'text', text: ' typed ', s: r.s }, { ...r, text: 'erted' }] : [r])),
    )
    const ids = [...split.xml.matchAll(/<w:ins w:id="(\d+)"/g)].map((m) => m[1])
    expect(ids.length).toBe(2)
    expect(ids[0]).toBe('3')
    expect(new Set([...ids, '4']).size).toBe(3)
  })

  test('a non-breaking and an optional hyphen are written as the elements they were read from', async () => {
    const body = '<w:p><w:r><w:t>a</w:t><w:noBreakHyphen/><w:t>b</w:t><w:softHyphen/><w:t>c</w:t></w:r></w:p>'
    const { xml } = await editSave(body)
    expect(xml).toContain('<w:noBreakHyphen/>')
    expect(xml).toContain('<w:softHyphen/>')
    expect(xml).not.toContain('‑')
    expect(xml).not.toContain('­')
  })

  test('runs the model reads no text from stay: current page number and date elements, ruby, simple fields, smart tags, moves', async () => {
    const body =
      '<w:p><w:r><w:t>X</w:t></w:r><w:r><w:pgNum/></w:r><w:r><w:dayShort/></w:r>' +
      '<w:r><w:ruby><w:rt><w:r><w:t>rt</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>base</w:t></w:r></w:rubyBase></w:ruby></w:r>' +
      '<w:fldSimple w:instr=" MERGEFIELD x "><w:r><w:rPr><w:b/></w:rPr><w:t>val</w:t></w:r></w:fldSimple>' +
      '<w:smartTag w:uri="u" w:element="place"><w:r><w:t>Paris</w:t></w:r></w:smartTag>' +
      '<w:moveFrom w:id="2" w:author="A" w:date="2024-01-01T00:00:00Z"><w:r><w:delText>mv</w:delText></w:r></w:moveFrom>' +
      '<w:r><w:rPr><w:b/><w:rPrChange w:id="9" w:author="A" w:date="2024-01-01T00:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>fmt</w:t></w:r></w:p>'
    const { xml } = await editSave(body)
    for (const part of ['<w:pgNum/>', '<w:dayShort/>', '<w:rubyBase>', '<w:fldSimple w:instr=" MERGEFIELD x ">', '<w:smartTag w:uri="u" w:element="place">', '<w:moveFrom w:id="2"', '<w:rPrChange w:id="9"'])
      expect(xml).toContain(part)
  })
})

describe('an edited paragraph is written from what it holds, not from how the model cuts it', () => {
  test('text runs written alike, one after the other, are one run: whatever look the model shows them with', async () => {
    const body = '<w:p><w:r><w:t>One two</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> bold</w:t></w:r></w:p>'
    // the model cuts the first run in two, with a look shown differently (as one copy can, before the styles are
    // applied again): nothing of it is written. The bold text is edited: the paragraph is written from the model.
    const { xml } = await editSave(body, (runs) =>
      runs.flatMap((r, i): Inline[] => (r.t !== 'text' ? [r] : i === 0 ? [{ ...r, text: 'One ' }, { ...r, text: 'two', s: { ...r.s, sz: 26 } }] : [{ ...r, text: r.text + '!' }])),
    )
    expect(xml).toContain('<w:r><w:t xml:space="preserve">One two</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> bold!</w:t></w:r>')
  })
})

describe('tracked changes are written by what the document holds, not by how often it was written', () => {
  const body = '<w:p><w:r><w:t xml:space="preserve">Plain text</w:t></w:r></w:p><w:p><w:r><w:t>Other</w:t></w:r></w:p>'
  const mark = { k: 'ins' as const, author: 'Ann', date: '2026-12-01T10:00:00Z' }
  /** the document.xml saved after the first paragraph got a suggestion, written `times` times */
  async function suggested(times: number, cut = false) {
    const events: { event: string; data: any }[] = []
    const engine = new Engine((event, data) => events.push({ event, data }))
    await engine.open(await bareDocx(body), {})
    await engine.call('docx.start', [])
    const [p] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data as Block[]).filter((b): b is Paragraph => b.t === 'p')
    const plain = p.runs[0] as Extract<Inline, { t: 'text' }>
    // (`cut`: the model holds the suggestion as two runs, a look shown differently on one: not written)
    const added: Inline[] = cut
      ? [{ t: 'text', text: ' ad', s: plain.s, tc: mark }, { t: 'text', text: 'ded', s: { ...plain.s, sz: 26 }, tc: mark }]
      : [{ t: 'text', text: ' added', s: plain.s, tc: mark }]
    for (let i = 0; i < times; i++) await engine.call('docx.edit', [{ anchor: p.pid, list: [paraSpec([{ ...p, runs: [plain, ...added], edited: true }])] }])
    const saved = (await engine.call('save', [])) as Blob
    return (await ZipArchive.open(new BlobSource(saved))).text('word/document.xml')
  }

  test('a suggestion written once or three times is saved the same, numbered after the file’s own', async () => {
    const [once, thrice] = await Promise.all([suggested(1), suggested(3)])
    expect(thrice).toBe(once)
    expect(once).toMatch(/<w:ins w:id="\d+" w:author="Ann" w:date="2026-12-01T10:00:00Z"><w:r><w:t xml:space="preserve"> added<\/w:t><\/w:r><\/w:ins>/)
  })

  test('a suggestion converted again is still one made since the document was opened (no id of the file): typing next to it goes on with it', async () => {
    const events: { event: string; data: any }[] = []
    const engine = new Engine((event, data) => events.push({ event, data }))
    await engine.open(await bareDocx(body), {})
    await engine.call('docx.start', [])
    const [p] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data as Block[]).filter((b): b is Paragraph => b.t === 'p')
    const runs: Inline[] = [p.runs[0], { t: 'text', text: ' added', s: (p.runs[0] as { s: object }).s, tc: mark }]
    const res = (await engine.call('docx.edit', [{ anchor: p.pid, list: [paraSpec([{ ...p, runs, edited: true }])], want: true }])) as EditResult
    const back = (res.blocks[p.pid!] as Paragraph[])[0].runs.find((r) => r.t === 'text' && r.tc)
    expect(back && back.t === 'text' && back.tc).toEqual({ ...mark, id: undefined })
  })

  test('a suggestion the model holds in two runs written alike is one change', async () => {
    expect(await suggested(1, true)).toBe(await suggested(1))
  })
})

describe('lists the editor makes are numbered by their kind, not by the order they were made in', () => {
  test('a bulleted and a numbered list made in either order: the same numbering, the same paragraphs', async () => {
    const body = '<w:p><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Two</w:t></w:r></w:p>'
    const save = async (order: ('bullet' | 'number')[]) => {
      const events: { event: string; data: any }[] = []
      const engine = new Engine((event, data) => events.push({ event, data }))
      await engine.open(await bareDocx(body), {})
      await engine.call('docx.start', [])
      const ps = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data as Block[]).filter((b): b is Paragraph => b.t === 'p')
      for (const list of order) {
        const p = ps[list === 'bullet' ? 0 : 1]
        await engine.call('docx.edit', [{ anchor: p.pid, list: [paraSpec([{ ...p, pd: { list }, edited: true }])] }])
      }
      const zip = await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))
      return [await zip.text('word/document.xml'), await zip.text('word/numbering.xml')]
    }
    const [one, other] = await Promise.all([save(['bullet', 'number']), save(['number', 'bullet'])])
    expect(other).toEqual(one)
    expect(one[1]).toContain('w:numFmt w:val="bullet"')
  })
})

describe('pictures the editor puts in are numbered by where they stand, not by how often they were written', () => {
  const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))
  const body = '<w:p><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:drawing><wp:inline><wp:docPr id="9000" name="Picture 9000"/></wp:inline></w:drawing></w:r></w:p>'

  test('a picture written once or three times is saved the same, after the ids of the file’s own drawings', async () => {
    const save = async (times: number) => {
      const events: { event: string; data: any }[] = []
      const engine = new Engine((event, data) => events.push({ event, data }))
      await engine.open(await bareDocx(body), {})
      await engine.call('docx.start', [])
      const [p] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data as Block[]).filter((b): b is Paragraph => b.t === 'p')
      const { rid, path } = (await engine.call('docx.image', [PNG.slice().buffer, 'png'])) as { rid: string; path: string }
      const runs: Inline[] = [...p.runs, { t: 'img', rid, target: path, w: 10, h: 10 }]
      for (let i = 0; i < times; i++) await engine.call('docx.edit', [{ anchor: p.pid, list: [paraSpec([{ ...p, runs, edited: true }])] }])
      const zip = await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))
      return zip.text('word/document.xml')
    }
    const [once, thrice] = await Promise.all([save(1), save(3)])
    expect(thrice).toBe(once)
    expect(once).toContain('<wp:docPr id="9001" name="Picture 9001"/>')
    expect(once).toContain('<pic:cNvPr id="9001" name="Picture"/>')
  })
})

describe('runs that look alike under their style keep what is their own', () => {
  test('bold of a run of its own, in a paragraph whose style is bold, stays the run’s when the paragraph is edited', async () => {
    const styles = '<w:style w:type="paragraph" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/></w:rPr></w:style>'
    const body = '<w:p><w:pPr><w:pStyle w:val="Strong"/></w:pPr><w:r><w:t xml:space="preserve">Plain </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r><w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>'
    const events: { event: string; data: any }[] = []
    const engine = new Engine((event, data) => events.push({ event, data }))
    await engine.open(await bareDocx(body, { styles }), {})
    await engine.call('docx.start', [])
    const [p] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data as Block[]).filter((b): b is Paragraph => b.t === 'p')
    // all three look bold (the style's, the run's own): the model keeps them apart all the same
    expect(p.runs.map((r) => (r.t === 'text' ? r.text : r.t))).toEqual(['Plain ', 'bold', ' tail'])
    const runs = p.runs.map((r, i) => (i === 2 && r.t === 'text' ? { ...r, text: r.text + '!' } : r))
    await engine.call('docx.edit', [{ anchor: p.pid, list: [paraSpec([{ ...p, runs, edited: true }])] }])
    const xml = await (await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))).text('word/document.xml')
    // (with another style, or none, "bold" is still bold)
    expect(xml).toContain('<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">bold</w:t></w:r>')
  })
})

describe('a list marker looks as its paragraph mark does, however it came to be numbered', () => {
  test('the item a split makes has the marker look of the one it was split from', async () => {
    const S = `${import.meta.dir}/../playground/public/samples/sample.docx`
    const events: { event: string; data: any }[] = []
    const engine = new Engine((event, data) => events.push({ event, data }))
    await engine.open(Bun.file(S) as unknown as Blob, {})
    await engine.call('docx.start', [])
    const ps = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data as Block[]).filter((b): b is Paragraph => b.t === 'p')
    const item = ps.find((p) => p.lst === 'bullet' && p.runs.some((r) => r.t === 'text' && r.text.startsWith('Revenue grew')))!
    expect(item.marker?.s.sz).toBeDefined()
    const [left, right] = [item.runs.map((r) => (r.t === 'text' ? { ...r, text: r.text.slice(0, 7) } : r)), item.runs.map((r) => (r.t === 'text' ? { ...r, text: r.text.slice(7) } : r))]
    const next: Paragraph = { ...item, pid: 990001, from: item.pid, runs: right, edited: true }
    const res = (await engine.call('docx.edit', [{ anchor: item.pid, list: [paraSpec([{ ...item, runs: left, edited: true }]), paraSpec([next])] }])) as EditResult
    // the new item's marker, numbered here for the first time: its look is its paragraph mark's (the size included)
    expect(res.markers[990001]?.s).toEqual(item.marker!.s)
  })
})
