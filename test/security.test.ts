/**
 * What a crafted file (or a collaboration peer) must not be able to do: have the browser request an address,
 * name an inherited key where a known one is expected, announce sizes the reader then allocates, nest XML past the
 * stack, or have other clients run any worker method.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { colorOf, cssColor, cssPaint, customIndexed, drawingColor, fileHex, officeHex, sheetColor } from '../src/core/color'
import { cssFont, docxFonts, familyKey, fontFamilies, fontsFor } from '../src/core/fonts'
import type { Block } from '../src/core/docx/types'
import { getAttr, parseRaw, rootEl, serialize, setAttr, textContent } from '../src/core/raw'
import { Cfb } from '../src/core/legacy/cfb'
import { writeCfb } from './cfb-writer'
import { BlobSource, BufferSource } from '../src/core/source'
import { parseTheme } from '../src/core/theme'
import { Engine } from '../src/core/worker/engine'
import { MAX_XML_DEPTH, parseXml, type XEl } from '../src/core/xml'
import { ZIP_LIMITS, ZipArchive } from '../src/core/zip'
import { evaluateFormula, FormulaError, FormulaSyntaxError, parseFormula, type CellProvider, type Value } from '../src/core/xlsx/formula'
import { DiagramError, renderDiagrams, sniffDiagram, type DiagramLang } from '../src/core/diagram'
import { parseMermaid } from '../src/core/diagram/mermaid'
import { parsePlantUml, plantUmlBlocks } from '../src/core/diagram/plantuml'
import { labelText } from '../src/core/diagram/svg'
import { rebuildZip, writeZip } from '../src/core/zipwrite'
import { CollabHub } from '../src/collab/hub'
import { isSharedCall } from '../src/collab/docx'
import { CollabSession, type Adapter } from '../src/collab/session'
import { MemoryTransport } from '../src/collab/transport'
import { PEER_COLORS } from '../src/collab/protocol'
import { CSS_FONT_NAME, INHERITED, inheritedDocx, inheritedPptx, inheritedVisio, inheritedXlsx, PROBE_HOST, probeDocx, probeFontsDocx, probePptx, probeVisio, probeXlsx } from './probes'

const S = (n: string) => `${import.meta.dir}/../playground/public/samples/${n}`
const URL_COLOR = 'fff url(https://probe.invalid/x.png)'
const el = (n: string, a: Record<string, string> = {}, c: XEl[] = []): XEl => ({ n, a, c, t: '' })

async function open(file: Blob) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  const info = await engine.open(file, {})
  return { engine, info, events }
}

/** everything the views are given for a document: what the worker would send to the page */
async function models(file: Blob): Promise<unknown[]> {
  const { engine, info, events } = await open(file)
  const out: unknown[] = [info]
  if (info.kind === 'docx') {
    await engine.call('docx.start', [])
    expect(events.find((e) => e.event === 'docx:done')?.data).toEqual({})
    out.push(...events.filter((e) => e.event === 'docx:blocks' || e.event === 'docx:meta').map((e) => e.data))
  } else if (info.kind === 'xlsx') {
    for (let s = 0; s < info.xlsx!.sheets.length; s++) {
      await engine.call('xlsx.load', [s])
      for (let i = 0; i < 300 && !events.some((e) => e.event === 'xlsx:progress' && e.data.sheet === s && e.data.done); i++) await new Promise((r) => setTimeout(r, 10))
      out.push(await engine.call('xlsx.block', [s, 0, 200]))
    }
    out.push(...events.filter((e) => e.event === 'xlsx:progress').map((e) => e.data))
  } else {
    for (let i = 0; i < info.pptx!.count; i++) out.push(await engine.call('pptx.slide', [i]))
  }
  return out
}

describe('colors given to CSS', () => {
  test('cssColor: a color and nothing more', () => {
    for (const ok of ['#fff', '#FFFF', '#a1b2c3', '#a1b2c3d4', 'rgb(1, 2, 3)', 'rgba(1,2,3,0.5)', 'hsl(120 50% 50% / 0.5)', 'red', 'transparent', 'currentColor']) expect(cssColor(ok)).toBe(ok)
    expect(cssColor('  #fff ')).toBe('#fff')
    for (const bad of [
      '#' + URL_COLOR,
      'url(https://probe.invalid/x.png)',
      '#fff url(x)',
      'red url(x)',
      'u\\72l(x)',
      'image-set("x" 1x)',
      'rgb(1,2,3) url(x)',
      'rgb(url(x))',
      'var(--x)',
      'linear-gradient(#fff, #000)',
      '#fff;background:url(x)',
      '#ff',
      '#fffff',
      '',
      'a',
      'x'.repeat(200),
      undefined,
      null,
      7,
      {},
      () => 'red',
    ])
      expect(cssColor(bad)).toBeUndefined()
  })

  test('cssPaint: a color, or a gradient of colors the way the engine writes it', () => {
    for (const ok of ['#fff', 'linear-gradient(180deg, #ff0000 0%, rgba(1,2,3,0.5) 100%)', 'radial-gradient(circle, #ff0000 0%, #00ff00 50%, #0000ff 100%)', 'linear-gradient(135.5deg, #fff, #000)'])
      expect(cssPaint(ok)).toBe(ok)
    for (const bad of [
      'linear-gradient(180deg, #fff 0%, url(https://probe.invalid/x.png) 100%)',
      'linear-gradient(180deg, #fff 0%, #000 100%), url(https://probe.invalid/x.png)',
      'linear-gradient(180deg, #fff url(x) 0%)',
      'radial-gradient(circle, #fff) url(x)',
      'conic-gradient(#fff, #000)',
      'image-set(url(x) 1x)',
      'element(#x)',
      '#fff url(x)',
      undefined,
      {},
    ])
      expect(cssPaint(bad)).toBeUndefined()
  })

  test('fileHex / officeHex: hex digits only', () => {
    expect(fileHex('FF0000')).toBe('#ff0000')
    expect(fileHex('80FF0000')).toBe('#ff0000')
    expect(fileHex('F00')).toBe('#ff0000')
    for (const bad of [URL_COLOR, 'FF0000 ', 'GG0000', 'FF00', '', undefined, '#FF0000']) expect(fileHex(bad)).toBeUndefined()
    expect(officeHex('#ff0000')).toBe('FF0000')
    expect(officeHex('ff0000')).toBe('FF0000')
    expect(officeHex('#f00')).toBe('FF0000')
    for (const bad of ['#' + URL_COLOR, '"/><x a="', '#80ff0000', 'red', 'auto', '', null, undefined]) expect(officeHex(bad)).toBeUndefined()
  })

  test('DrawingML preset colors: the colors of CSS by name, dk / lt / med for dark / light / medium', () => {
    // (23 were known: dkBlue, ltCoral and the others were black)
    const preset = (val: string) => drawingColor(el('prstClr', { val }), {})
    expect(['dkBlue', 'ltCoral', 'medAquamarine', 'dkSlateGray', 'cornflowerBlue', 'ltGray', 'red', 'nonsense'].map(preset)).toEqual(['#00008b', '#f08080', '#66cdaa', '#2f4f4f', '#6495ed', '#d3d3d3', '#ff0000', '#000000'])
  })

  test('DrawingML colors: srgbClr, sysClr, theme and placeholder colors', () => {
    expect(drawingColor(el('srgbClr', { val: 'FF0000' }), {})).toBe('#ff0000')
    expect(drawingColor(el('srgbClr', { val: URL_COLOR }), {})).toBeUndefined()
    expect(drawingColor(el('srgbClr', { val: URL_COLOR }, [el('lumMod', { val: '50000' })]), {})).toBeUndefined()
    expect(drawingColor(el('sysClr', { val: 'window', lastClr: URL_COLOR }), {})).toBe('#ffffff')
    expect(drawingColor(el('sysClr', { val: 'windowText', lastClr: '112233' }), {})).toBe('#112233')
    // a color that reaches the resolver from elsewhere (the theme, a style's placeholder color) is checked too
    const theme = { ...parseTheme(undefined), colors: { accent1: '#' + URL_COLOR } }
    expect(drawingColor(el('schemeClr', { val: 'accent1' }), { theme })).toBeUndefined()
    expect(drawingColor(el('schemeClr', { val: 'phClr' }), { phClr: '#' + URL_COLOR })).toBeUndefined()
    expect(colorOf(el('solidFill', {}, [el('srgbClr', { val: URL_COLOR })]), {})).toBeUndefined()
  })

  test('theme colors: one that is not hex digits keeps the default', () => {
    const scheme = el('clrScheme', {}, [el('accent1', {}, [el('srgbClr', { val: URL_COLOR })]), el('accent2', {}, [el('srgbClr', { val: '00FF00' })]), el('dk1', {}, [el('sysClr', { val: 'windowText', lastClr: URL_COLOR })])])
    const theme = parseTheme(el('theme', {}, [el('themeElements', {}, [scheme])]))
    expect(theme.colors.accent1).toBe('#4472c4')
    expect(theme.colors.accent2).toBe('#00ff00')
    expect(theme.colors.dk1).toBe('#000000')
  })

  test('SpreadsheetML colors: rgb, the workbook palette', () => {
    expect(sheetColor(el('color', { rgb: 'FF4472C4' }), undefined)).toBe('#4472c4')
    expect(sheetColor(el('color', { rgb: URL_COLOR }), undefined)).toBeUndefined()
    const styles = el('styleSheet', {}, [el('colors', {}, [el('indexedColors', {}, [el('rgbColor', { rgb: URL_COLOR }), el('rgbColor', { rgb: '00112233' })])])])
    const palette = customIndexed(styles)
    expect(palette).toEqual(['#000000', '#112233'])
    expect(sheetColor(el('color', { indexed: '0' }), undefined, palette)).toBe('#000000')
  })

  test('a font name is quoted for CSS without what would end the quote', () => {
    expect(cssFont('Evil"\\ \n; background: url(x)')).toBe('"Evil ; background: url(x)", sans-serif')
    expect(cssFont('constructor')).toBe('"constructor", sans-serif')
  })

  for (const [kind, build] of [['pptx', probePptx], ['xlsx', probeXlsx], ['docx', probeDocx], ['visio', probeVisio]] as const) {
    test(`${kind}: no color of a crafted file reaches the views with a url() in it`, async () => {
      const json = JSON.stringify(await models(await build()))
      expect(json.length).toBeGreaterThan(1000)
      expect(json).not.toContain('url(')
      expect(json).not.toContain(PROBE_HOST)
    })
  }

  test('docx: the fonts a file embeds or names never reach the views as something to fetch', async () => {
    const all = await models(await probeFontsDocx())
    const json = JSON.stringify(all)
    // embedded fonts (word/fontTable.xml) are not read: neither their address nor their part is handed on
    expect(json).not.toContain('embedded-font')
    expect(json).not.toContain('odttf')
    // a name that looks like CSS is one quoted family of its stack, followed by the generic one
    const stacks = new Set<string>()
    docxFonts(all.filter(Array.isArray).flat() as Block[], stacks)
    const css = [...stacks].find((s) => s.includes('css-font'))!
    expect(css).toBe(cssFont(CSS_FONT_NAME)!)
    expect(fontFamilies(css)).toEqual([familyKey(CSS_FONT_NAME.replace(/"/g, '')), 'sans-serif'])
    expect(fontsFor([{ family: 'Probe Font', src: '/host.ttf' }], stacks)).toHaveLength(1)
  })

  test('an edit writes a color into the file only when it is one', async () => {
    const bad = '#fff"/><a:evil xmlns:a="x'
    const pptx = await open(Bun.file(S('sample.pptx')) as unknown as Blob)
    await pptx.engine.call('pptx.shapes', [0, [{ op: 'bg', color: bad }]])
    const slide = (await pptx.engine.call('pptx.slide', [0])) as { bg?: { t: string; c?: string } }
    expect(JSON.stringify(slide)).not.toContain('evil')
    await pptx.engine.call('pptx.shapes', [0, [{ op: 'bg', color: '#336699' }]])
    expect(((await pptx.engine.call('pptx.slide', [0])) as { bg?: unknown }).bg).toEqual({ t: 'solid', c: '#336699' })

    const xlsx = await open(Bun.file(S('sample.xlsx')) as unknown as Blob)
    await xlsx.engine.call('xlsx.load', [0])
    for (let i = 0; i < 300 && !xlsx.events.some((e) => e.event === 'xlsx:progress' && e.data.done); i++) await new Promise((r) => setTimeout(r, 10))
    const range = { r0: 0, c0: 0, r1: 0, c1: 0 }
    const res = (await xlsx.engine.call('xlsx.format', [0, range, { fill: '#' + URL_COLOR, color: bad, border: 'all', borderColor: bad }])) as { styles?: { css: Record<string, unknown> }[] }
    const css = JSON.stringify(res.styles ?? [])
    expect(css).not.toContain('url(')
    expect(css).not.toContain('evil')
    const saved = await ZipArchive.open(new BlobSource((await xlsx.engine.call('save', [])) as Blob))
    expect(await saved.text('xl/styles.xml')).not.toContain('probe.invalid')
  })
})

describe('keys every object inherits', () => {
  test('lookups by a name the file gives', () => {
    for (const name of INHERITED) {
      expect(drawingColor(el('prstClr', { val: name }), {})).toBe('#000000')
      expect(drawingColor(el('schemeClr', { val: name }), { theme: parseTheme(undefined), clrMap: { bg1: 'lt1' } })).toBeUndefined()
      expect(sheetColor(el('color', { theme: name }), parseTheme(undefined))).toBeUndefined()
      expect(typeof cssFont(name)).toBe('string')
      expect(cssFont(name)).not.toContain('function')
    }
  })

  for (const [kind, build] of [['pptx', inheritedPptx], ['xlsx', inheritedXlsx], ['docx', inheritedDocx], ['visio', inheritedVisio]] as const) {
    test(`${kind}: a file naming them opens, and what the views get can leave the worker`, async () => {
      for (const name of INHERITED) {
        const all = await models(await build(name))
        // a function (or anything else that can't be cloned) in a model fails the worker's answer: a blank document
        expect(() => structuredClone(all)).not.toThrow()
        expect(JSON.stringify(all)).not.toContain('[native code]')
      }
    })
  }
})

describe('ZIP reader limits', () => {
  const limits = { ...ZIP_LIMITS }
  afterEach(() => void Object.assign(ZIP_LIMITS, limits))

  const u16 = (n: number) => [n & 255, (n >> 8) & 255]
  const u32 = (n: number) => [n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255]

  /** a ZIP of stored (or as-given) entries; `size`: the unpacked size the directory announces */
  function zip(files: { name: string; raw?: number[]; data?: Uint8Array; method?: number; size?: number }[], patch?: (eocd: number[]) => void): Uint8Array {
    const enc = new TextEncoder()
    const local: number[] = []
    const central: number[] = []
    for (const f of files) {
      const name = f.raw ?? [...enc.encode(f.name)]
      const data = [...(f.data ?? new Uint8Array())]
      const size = f.size ?? data.length
      const head = [...u16(20), ...u16(0), ...u16(f.method ?? 0), ...u16(0), ...u16(0), ...u32(0), ...u32(data.length), ...u32(size), ...u16(name.length), ...u16(0)]
      central.push(...u32(0x02014b50), ...u16(20), ...head, ...u16(0), ...u16(0), ...u16(0), ...u32(0), ...u32(local.length), ...name)
      local.push(...u32(0x04034b50), ...head, ...name, ...data)
    }
    const eocd = [...u32(0x06054b50), ...u16(0), ...u16(0), ...u16(files.length), ...u16(files.length), ...u32(central.length), ...u32(local.length), ...u16(0)]
    patch?.(eocd)
    return new Uint8Array([...local, ...central, ...eocd])
  }
  const archive = (bytes: Uint8Array) => ZipArchive.open(new BufferSource(bytes))
  const deflated = async (bytes: Uint8Array) =>
    new Uint8Array(await new Response(new Blob([bytes as BlobPart]).stream().pipeThrough(new CompressionStream('deflate-raw') as unknown as TransformStream<Uint8Array, Uint8Array>)).arrayBuffer())

  test('names of an archive that does not say they are UTF-8: code page 437 when they are not UTF-8', async () => {
    // ä and ö in code page 437 (read as UTF-8, both were "�.png": the package named one part twice, and was refused)
    const z = await archive(zip([{ name: '', raw: [0x84, 0x2e, 0x70, 0x6e, 0x67], data: new Uint8Array([1]) }, { name: '', raw: [0x94, 0x2e, 0x70, 0x6e, 0x67], data: new Uint8Array([2]) }, { name: 'é.txt' }]))
    expect(z.list().map((e) => e.name)).toEqual(['ä.png', 'ö.png', 'é.txt'])
  })

  test('an end record inside the comment of the real one is text of the comment', async () => {
    const real = zip([{ name: 'real.txt', data: new TextEncoder().encode('real') }])
    // a comment that holds an end record naming an empty directory (its own comment, of 9 bytes, does not end with the file)
    const fake = [0x50, 0x4b, 0x05, 0x06, ...new Array(16).fill(0), ...u16(9), 0x78]
    const withComment = new Uint8Array([...real.subarray(0, real.length - 2), ...u16(fake.length), ...fake])
    expect((await archive(withComment)).list().map((e) => e.name)).toEqual(['real.txt'])
  })

  test('an archive written with more entries than 16 bits count is read whole', async () => {
    const files = new Map<string, string>()
    for (let i = 0; i < 70_000; i++) files.set(`f/${i}.txt`, '')
    const blob = await writeZip(files)
    const z = await ZipArchive.open(new BlobSource(blob))
    // (the count wrapped: 70,000 was written as 4,464)
    expect(z.list().length).toBe(70_000)
    expect(await z.text('f/69999.txt')).toBe('')
  }, 60_000)

  test('a well-formed archive reads as before', async () => {
    const z = await archive(zip([{ name: 'a.txt', data: new TextEncoder().encode('hello') }, { name: 'dir/b.txt', data: new TextEncoder().encode('world') }]))
    expect(await z.text('a.txt')).toBe('hello')
    expect(await z.text('DIR/B.TXT')).toBe('world')
    const packed = await archive(zip([{ name: 'a.txt', data: await deflated(new TextEncoder().encode('x'.repeat(5000))), method: 8, size: 5000 }]))
    expect((await packed.text('a.txt')).length).toBe(5000)
  })

  test('two entries of one name are refused, by case too', async () => {
    const one = new TextEncoder().encode('1')
    await expect(archive(zip([{ name: 'word/document.xml', data: one }, { name: 'word/document.xml', data: one }]))).rejects.toThrow(/two files named/)
    await expect(archive(zip([{ name: 'word/document.xml', data: one }, { name: 'Word/Document.xml', data: one }]))).rejects.toThrow(/two files named/)
    await expect(archive(zip([{ name: 'a.xml', data: one }, { name: '/a.xml', data: one }]))).rejects.toThrow(/two files named/)
  })

  test('an announced size past the limit is refused before anything is allocated', async () => {
    const z = await archive(zip([{ name: 'big.xml', data: new Uint8Array(4), method: 8, size: 0xfffffff0 }]))
    await expect(z.bytes('big.xml')).rejects.toThrow(/too large/)
    await expect(z.text('big.xml')).rejects.toThrow(/too large/)
    ZIP_LIMITS.stream = 1000
    const s = await archive(zip([{ name: 'big.xml', data: new Uint8Array(4), size: 5000 }]))
    await expect(s.stream('big.xml')).rejects.toThrow(/too large/)
  })

  test('an entry that unpacks to more than it announced stops at the limit', async () => {
    const bomb = await deflated(new Uint8Array(4 * 1024 * 1024))
    expect(bomb.length).toBeLessThan(8192)
    const z = await archive(zip([{ name: 'bomb.xml', data: bomb, method: 8, size: 10 }]))
    // within the limit: the bytes are all there, whatever the directory said
    expect((await z.bytes('bomb.xml')).length).toBe(4 * 1024 * 1024)
    ZIP_LIMITS.whole = 1024 * 1024
    await expect(z.bytes('bomb.xml')).rejects.toThrow(/too large/)
    ZIP_LIMITS.stream = 1024 * 1024
    const reader = (await z.stream('bomb.xml')).getReader()
    const drain = async () => {
      for (;;) if ((await reader.read()).done) return
    }
    await expect(drain()).rejects.toThrow(/too large/)
  })

  test('a directory or an entry outside the file, and too many entries, are refused', async () => {
    const one = new TextEncoder().encode('1')
    // central directory size and offset pointing past the end
    await expect(archive(zip([{ name: 'a', data: one }], (e) => e.splice(12, 4, ...u32(0x7fffffff))))).rejects.toThrow(/outside the file/)
    await expect(archive(zip([{ name: 'a', data: one }], (e) => e.splice(16, 4, ...u32(0x7fffffff))))).rejects.toThrow(/outside the file/)
    ZIP_LIMITS.entries = 2
    await expect(archive(zip([{ name: 'a', data: one }, { name: 'b', data: one }, { name: 'c', data: one }]))).rejects.toThrow(/Too many files/)
    Object.assign(ZIP_LIMITS, limits)
    // an entry whose data would run past the end of the file
    const bytes = zip([{ name: 'a', data: one }])
    const dv = new DataView(bytes.buffer)
    const cd = bytes.length - 22 - (46 + 1)
    dv.setUint32(cd + 20, 5000, true)
    const z = await archive(bytes)
    await expect(z.bytes('a')).rejects.toThrow(/past the end/)
  })

  test('a document with a part named twice does not open', async () => {
    const src = await ZipArchive.open(new BlobSource(new Blob([await Bun.file(S('sample.docx')).arrayBuffer()])))
    const doc = await src.bytes('word/document.xml')
    const twice = await archive(zip([{ name: '[Content_Types].xml', data: await src.bytes('[Content_Types].xml') }, { name: 'word/document.xml', data: doc }, { name: 'word/Document.xml', data: doc }]))
      .then(() => 'opened')
      .catch((e: Error) => e.message)
    expect(twice).toMatch(/two files named/)
  })
})

describe('XML nesting', () => {
  const nested = (depth: number) => '<a>'.repeat(depth) + 'x' + '</a>'.repeat(depth)

  test('as deep as the limit parses; deeper is refused by every parser', () => {
    expect(parseXml(nested(MAX_XML_DEPTH))?.n).toBe('a')
    expect(() => parseXml(nested(MAX_XML_DEPTH + 1))).toThrow(/nested deeper/)
    expect(() => parseXml(nested(200_000))).toThrow(/nested deeper/)
    expect(parseRaw(nested(MAX_XML_DEPTH)).length).toBe(1)
    expect(() => parseRaw(nested(MAX_XML_DEPTH + 1))).toThrow(/nested deeper/)
    // elements one after the other are not nesting
    expect(parseXml('<r>' + '<a><b/></a>'.repeat(50_000) + '</r>')?.c.length).toBe(50_000)
  })

  test('a compound file that says a small stream is gigabytes, and every stream small: no larger than its mini stream', () => {
    const f = writeCfb({ Small: new Uint8Array(100).fill(7) })
    const dv = new DataView(f.buffer)
    // the cutoff under which streams are small: all of them
    dv.setUint32(0x38, 0xffffffff, true)
    const name = [...'Small'].flatMap((ch) => [ch.charCodeAt(0), 0])
    let at = -1
    for (let i = 0; at < 0 && i + name.length <= f.length; i++) if (name.every((b, k) => f[i + k] === b)) at = i
    expect(at).toBeGreaterThan(0)
    dv.setUint32(at + 120, 0xf0000000, true)
    const s = Cfb.open(f).stream('Small')!
    expect(s.length).toBeLessThanOrEqual(f.length)
    expect([...s.subarray(0, 100)].every((b) => b === 7)).toBe(true)
  })

  test('a comment, CDATA or instruction with no end runs to the end of the text (it did not end)', () => {
    for (const xml of ['<a><!-- x', '<a><![CDATA[ x', '<a><?pi x', '<a><!DOCTYPE x']) {
      const t = performance.now()
      const nodes = parseRaw(xml)
      expect(performance.now() - t).toBeLessThan(1000)
      expect(JSON.stringify(nodes)).toContain(xml.slice(3))
    }
  })

  test('an attribute taken away leaves the values of the others as they were', () => {
    const root = rootEl(parseRaw('<a x="1"  title="two  spaces" y="2"/>'))!
    setAttr(root, 'x', undefined)
    setAttr(root, 'y', undefined)
    // ("two  spaces" became "two spaces")
    expect(serialize(root).replace(/\s+/, ' ')).toBe('<a title="two  spaces"/>')
    setAttr(root, 'z', 'n  m')
    setAttr(root, 'title', undefined)
    expect(getAttr(root, 'z')).toBe('n  m')
    expect(serialize(root).replace(/\s+/, ' ')).toBe('<a z="n  m"/>')
  })

  test('a character reference past the last character is left as written (it threw, and ended the edit)', () => {
    const root = rootEl(parseRaw('<a x="1&#1114112;2&#x110000;3&#65;&#x1F600;">t&#99999999999;u&#66;</a>'))!
    expect(getAttr(root, 'x')).toBe('1&#1114112;2&#x110000;3A\u{1F600}')
    expect(textContent(root)).toBe('t&#99999999999;uB')
  })

  test('a document nested past the limit fails to open with that error, not a stack overflow', async () => {
    const zip = await ZipArchive.open(new BlobSource(new Blob([await Bun.file(S('sample.docx')).arrayBuffer()])))
    const xml = await zip.text('word/document.xml')
    const deep = '<w:sdt><w:sdtContent>'.repeat(60_000) + '<w:p><w:r><w:t>deep</w:t></w:r></w:p>' + '</w:sdtContent></w:sdt>'.repeat(60_000)
    const file = await rebuildZip(zip, new Map([['word/document.xml', xml.replace('<w:body>', '<w:body>' + deep)]]))
    const { engine, events } = await open(file)
    await engine.call('docx.start', [])
    expect(events.find((e) => e.event === 'docx:done')?.data.error).toMatch(/nested deeper/)
  })
})

describe('formulas: what a file writes in one does not keep the worker', () => {
  /** column A of one sheet; C1 repeats A1 (the header of a criteria range with nothing asked) */
  const column = (values: Value[]): CellProvider => ({
    value: (_sheet, r, c) => (c === 0 ? (values[r] ?? null) : c === 2 && r === 0 ? (values[0] ?? null) : null),
    bounds: () => ({ rows: values.length, cols: 3 }),
    hasSheet: (name) => name.toLowerCase() === 'sheet1',
  })
  const ev = (text: string, values: Value[] = []) => evaluateFormula(text, { provider: column(values), sheet: 'Sheet1', r: 0, c: 5 })
  const code = (text: string, values: Value[] = []) => {
    const v = ev(text, values)
    return v instanceof FormulaError ? v.code : v
  }

  test('a pattern of many * takes the time of the text, whatever the pattern', () => {
    const long = ['a'.repeat(30000)]
    const stars = 'a*'.repeat(20)
    expect(ev(`COUNTIF(A1,"${stars}b")`, long)).toBe(0)
    expect(ev(`COUNTIF(A1,"${stars}")`, long)).toBe(1)
    expect(ev(`COUNTIF(A1,"<>${stars}b")`, long)).toBe(1)
    expect(code(`SEARCH("${stars}b",A1)`, long)).toBe('#VALUE!')
    expect(ev(`SEARCH("${stars}",A1)`, long)).toBe(1)
    expect(code(`MATCH("${stars}b",A1:A1,0)`, long)).toBe('#N/A')
    expect(code(`XLOOKUP("${stars}b",A1:A1,A1:A1,"none",2)`, long)).toBe('none')
    // what a pattern means is as before
    const words = ['Apple pie', 'apple', 'Maple', 'a*b', 'İstanbul', 'straße']
    for (const [pattern, count] of [['apple', 1], ['*APPLE*', 2], ['?aple', 1], ['a~*b', 1], ['a*b', 1], ['*', 6], ['*p*p*e*', 2], ['??????', 1], ['i*', 0], ['*SSE', 0], ['~', 0]] as const) {
      expect([pattern, ev(`COUNTIF(A1:A6,"${pattern}")`, words)]).toEqual([pattern, count])
    }
    expect(ev('SEARCH("p?e","Apple pie")', [])).toBe(3)
    expect(ev('SEARCH("*pie","Apple pie")', [])).toBe(1)
    expect(ev('SEARCH("le*i","Apple pie")', [])).toBe(4)
    expect(ev('SEARCH("e",  "Apple pie", 6)', [])).toBe(9)
    expect(code('SEARCH("p*x","Apple pie")', [])).toBe('#VALUE!')
  })

  test('a count of periods, terms or orders given as an argument: #NUM! past the limit, not 1e15 turns of a loop', () => {
    for (const f of [
      'COMBIN(1E+15,5E+14)',
      'DB(1000,1,1E+15,1E+15)',
      'DDB(1000,0,1E+15,1E+15)',
      'VDB(1000,0,1E+15,0,1E+15)',
      'CUMIPMT(0.01,1E+15,1000,1,1E+15,0)',
      'CUMPRINC(0.01,1E+15,1000,1,1E+15,0)',
      'AMORDEGRC(1E+15,1,2,0,1E+15,1E-12)',
      'HYPGEOM.DIST(1E+14,2E+14,2E+14,1E+15,TRUE)',
      'BESSELY(1E+300,1E+15)',
      'BESSELK(1E+300,1E+15)',
      'FORECAST.ETS(4,{1,2,3},{1,2,1000000000})',
    ]) {
      expect([f, code(f)]).toEqual([f, '#NUM!'])
    }
    // within the limits, as before
    expect(ev('COMBIN(10,3)')).toBe(120)
    expect(ev('COMBIN(1E+15,1)')).toBe(1e15)
    expect(ev('DDB(2400,300,10,1)')).toBe(480)
    expect(ev('VDB(2400,300,10,0,1)')).toBe(480)
    expect(ev('CUMIPMT(0.09/12,360,125000,13,24,0)') as number).toBeCloseTo(-11135.23213, 4)
    expect(ev('HYPGEOM.DIST(1,4,8,20,TRUE)') as number).toBeCloseTo(0.4654282, 6)
    expect(ev('FORECAST.ETS(5,{1,2,3,4},{1,2,3,4})') as number).toBeCloseTo(5, 6)
  })

  test('FILTERXML: a path of many // reads the document once a step, and gives an element once', () => {
    const nested = [`<r>${'<a>'.repeat(100)}<b>1</b>${'</a>'.repeat(100)}</r>`]
    expect(ev(`FILTERXML(A1,"${'//a'.repeat(12)}//b")`, nested)).toBe(1)
    // (102 elements, one inside the other: those twelve deep or more)
    expect(ev(`ROWS(FILTERXML(A1,"${'//*'.repeat(12)}"))`, nested)).toBe(91)
    expect(ev('ROWS(FILTERXML(A1,"//a//b"))', nested)).toBe(1)
    const flat = ['<r><a><a><b>1</b><b>2</b></a><b>3</b></a><c x="7"/><c x="7"/></r>']
    expect(ev('ROWS(FILTERXML(A1,"//a//b"))', flat)).toBe(3)
    expect(ev('SUM(FILTERXML(A1,"//a//b"))', flat)).toBe(6)
    // two elements with one value are two values
    expect(ev('ROWS(FILTERXML(A1,"//c/@x"))', flat)).toBe(2)
    expect(ev('ROWS(FILTERXML(A1,"//b[1]"))', flat)).toBe(2)
  })

  test('the largest of more values than a call takes arguments', () => {
    // (a column as long as a sheet is: 130 000 arguments are too many for V8, a million for JavaScriptCore)
    const many: Value[] = ['n', ...Array.from({ length: 1_040_000 }, (_, i) => i % 1000)]
    expect(ev('MAXA(A2:A1040001)', many)).toBe(999)
    expect(ev('MINA(A2:A1040001)', many)).toBe(0)
    expect(ev('DMAX(A1:A1040001,"n",C1:C2)', many)).toBe(999)
    expect(ev('DMIN(A1:A1040001,"n",C1:C2)', many)).toBe(0)
  })

  test('a formula nested or chained past what the walks of its tree stand is a syntax error', () => {
    for (const text of ['1+'.repeat(5000) + '1', '"a"&'.repeat(5000) + '"a"', '-'.repeat(5000) + '1', '1' + '%'.repeat(5000), '('.repeat(300) + '1' + ')'.repeat(300), 'ABS('.repeat(300) + '1' + ')'.repeat(300)]) {
      expect(() => parseFormula(text)).toThrow(FormulaSyntaxError)
    }
    // as long and as deep as a formula of Excel gets
    expect(ev('1+'.repeat(4000) + '1')).toBe(4001)
    expect(ev('ABS('.repeat(64) + '-1' + ')'.repeat(64))).toBe(1)
    expect(ev('('.repeat(200) + '1' + ')'.repeat(200))).toBe(1)
  })
})

describe('diagrams: what a text asks for is refused, or read once', () => {
  const refused = (lang: DiagramLang, text: string): string => {
    try {
      renderDiagrams(lang, text)
    } catch (e) {
      expect(e).toBeInstanceOf(DiagramError)
      return (e as Error).message
    }
    return ''
  }
  const ids = (prefix: string, n: number) => Array.from({ length: n }, (_, k) => prefix + k)
  /** in time: each of these took minutes, or did not end */
  const soon = <T>(f: () => T): T => {
    const t = performance.now()
    const r = f()
    expect(performance.now() - t).toBeLessThan(5000)
    return r
  }

  test('an edge from each of many nodes to each of many is given up while it is read, not after 9 000 000 are made', () => {
    expect(soon(() => refused('mermaid', `graph TD\n${`${ids('a', 250).join(' & ')} --> ${ids('b', 250).join(' & ')}\n`.repeat(100)}`))).toContain('too large to draw')
    expect(soon(() => refused('graphviz', `digraph { {${ids('a', 3000).join(' ')}} -> {${ids('b', 3000).join(' ')}} }`))).toContain('too large to draw')
    // what fits is drawn
    expect(renderDiagrams('mermaid', `graph TD\n${ids('a', 20).join(' & ')} --> ${ids('b', 20).join(' & ')}`).length).toBe(1)
    expect(renderDiagrams('graphviz', `strict digraph { {${ids('a', 20).join(' ')}} -> {${ids('b', 20).join(' ')}} }`).length).toBe(1)
  })

  test('Gantt: a span of any length has a dozen ticks; a date no calendar has is refused', () => {
    const ticks = (svg: string) => (svg.match(/<line /g) ?? []).length
    expect(ticks(soon(() => renderDiagrams('mermaid', 'gantt\n dateFormat YYYY-MM-DD\n A :a, 2024-01-01, 250000y'))[0].svg)).toBeLessThan(40)
    expect(ticks(renderDiagrams('mermaid', 'gantt\n dateFormat YYYY-MM-DD\n A :a, 2024-01-01, 30d')[0].svg)).toBeGreaterThan(3)
    expect(soon(() => refused('mermaid', 'gantt\n dateFormat YYYY-MM-DD\n A :a, 2024-01-01, 99999999999y'))).toContain('date out of range')
    expect(soon(() => refused('mermaid', `gantt\n${ids(' t', 5000).map((t) => `${t} :1d`).join('\n')}`))).toContain('too large to draw')
  })

  test('Mermaid: keys of an ER attribute two spaces apart, directives that do not end, a line of a megabyte', () => {
    // (every split of the spaces between the keys was tried: twice the time with each key)
    const er = soon(() => parseMermaid(`erDiagram\n A {\n  int id${' PK '.repeat(60)} x\n  int n PK, FK "note"\n }`))
    expect(er.t).toBe('graph')
    expect(soon(() => renderDiagrams('mermaid', `graph TD\n${'%%{\n'.repeat(100_000)}a-->b`)).length).toBe(1)
    expect(soon(() => refused('mermaid', `sequenceDiagram\nA->>B${' '.repeat(400_000)}!`))).toContain('too long to read')
    expect(soon(() => refused('mermaid', `graph TD\na["x\n${'y\n'.repeat(100_000)}`))).toContain('too long to read')
    expect(refused('mermaid', `graph TD\n${'a-->b\n'.repeat(100_000)}`)).toContain('too large to draw')
    // a line as long as lines are is read as before
    expect(renderDiagrams('mermaid', `sequenceDiagram\nA->>B: ${'word '.repeat(700)}`).length).toBe(1)
  })

  test('PlantUML: blocks that do not end, definitions that multiply, a line of a megabyte', () => {
    expect(soon(() => plantUmlBlocks('@startuml\n'.repeat(40_000))).length).toBe(1)
    // a block is of the longest beginning of its word that an @end below names, as it was
    expect(plantUmlBlocks('@startumlx\nA -> B\n@enduml\n@startmindmap\n* a\n@endmindmap x\n@startwbs\n').map((b) => [b.kind, b.lines])).toEqual([
      ['uml', ['A -> B', '']],
      ['mindmap', ['* a', '']],
    ])
    // four names, each four hundred of the next: 400^4 characters from four lines
    const grows = `@startuml\n${['A', 'B', 'C', 'D'].map((n, k, all) => `!define ${n} ${`${all[k + 1] ?? 'x'} `.repeat(400)}`).join('\n')}\nA -> A\n@enduml`
    expect(soon(() => refused('plantuml', grows))).toContain('too large to draw')
    expect(soon(() => refused('plantuml', `@startuml\nA -> B${' '.repeat(400_000)}!\n@enduml`))).toContain('too long to read')
    expect(soon(() => refused('plantuml', `@startmindmap\n* :a\n${'b\n'.repeat(100_000)}@endmindmap`))).toContain('too long to read')
    // a run of spaces or dashes shared out between the parts of a statement: 800 of them took half a minute
    for (const line of [`class A${' '.repeat(3900)}!`, `package A${' '.repeat(3900)}!`, `${'-'.repeat(3900)}!`, `A -> B${' '.repeat(3900)}!`]) {
      soon(() => refused('plantuml', `@startuml\nclass Z\n${line}\n@enduml`))
    }
    soon(() => refused('plantuml', `@startuml\n[*] --> S\n${'.'.repeat(3900)}!\n@enduml`))
    soon(() => refused('plantuml', `@startuml\nstart\npartition A${' '.repeat(3900)}!\n@enduml`))
    // the dashes and dots between two names are the line's
    const ends = (text: string) => {
      const m = parsePlantUml(`@startuml\n${text}\n@enduml`)[0]
      return m.t === 'graph' ? m.graph.edges.map((e) => `${e.from}>${e.to}`) : []
    }
    expect(ends('class Z\nA--B\na-b-->c.d\nE ..> F\nG "1" *-- "n" H : has')).toEqual(['A>B', 'a-b>c.d', 'E>F', 'G>H'])
    expect(ends('[*] --> S\nS..>T\nT --> U : go')).toEqual(['__start>S', 'S>T', 'T>U'])
    // DOT in a PlantUML file is on one line as often as not
    expect(renderDiagrams('plantuml', `@startdot\ndigraph { ${ids('n', 900).map((n, k) => `${n} -> n${(k + 1) % 900}`).join('; ')} }\n@enddot`).length).toBe(1)
  })

  test('what is looked at before a text is known to be a diagram, and labels', () => {
    expect(soon(() => sniffDiagram('%%{\n'.repeat(300_000)))).toBe(null)
    expect(soon(() => sniffDiagram('/*\n'.repeat(300_000)))).toBe(null)
    expect(soon(() => sniffDiagram(`graph\n${'\n'.repeat(1_000_000)}x`))).toBe('mermaid')
    expect(sniffDiagram('%%{init: {}}%%\ngraph TD\n a-->b')).toBe('mermaid')
    expect(sniffDiagram('/* a */\ndigraph\n \t{ a -> b }')).toBe('graphviz')
    const tags = '<a'.repeat(500_000)
    expect(soon(() => labelText(tags))).toBe(tags)
    expect(labelText('a<br/>b <b>c</b> <i x="1">d</i> 1 < 2 <e')).toBe('a\nb c d 1 < 2 <e')
  })
})

describe('collaboration: what a peer may ask for', () => {
  test('a `call` op names a shared document edit, with arguments of its shape', () => {
    expect(isSharedCall('docx.style', ['h1'])).toBe(true)
    expect(isSharedCall('docx.styleSet', ['Heading1', { b: true, color: '#ff0000', sz: 14, font: null, line: 1.5, lineRule: 'exact' }])).toBe(true)
    expect(isSharedCall('docx.page', [{ w: 612, h: 792, cols: 2 }])).toBe(true)
    expect(isSharedCall('docx.hf', [{ parts: { header: [{ text: 'Page {PAGE}', align: 'center', b: true, sz: 10 }] }, titlePg: true }])).toBe(true)
    expect(isSharedCall('docx.hf', [{ raw: { footer: '<w:ftr/>' } }])).toBe(true)

    for (const method of ['open', 'save', 'part', 'docx.start', 'docx.edit', 'docx.table', 'docx.image', 'docx.link', 'docx.convert', 'xlsx.import', 'xlsx.set', 'pptx.shapes', 'collab.xlsx.apply', 'comments.set', 'constructor', '__proto__', 'toString', ''])
      expect(isSharedCall(method, ['https://probe.invalid/x'])).toBe(false)
    expect(isSharedCall(undefined, [])).toBe(false)
    expect(isSharedCall({ toString: () => 'docx.page' }, [{}])).toBe(false)
    expect(isSharedCall('docx.style', 'h1')).toBe(false)
    expect(isSharedCall('docx.style', ['constructor'])).toBe(false)
    expect(isSharedCall('docx.style', ['h1', 'h2'])).toBe(false)
    expect(isSharedCall('docx.styleSet', ['Heading1', { b: true, evil: 1 }])).toBe(false)
    expect(isSharedCall('docx.styleSet', ['Heading1', { color: { toString: () => '#fff' } }])).toBe(false)
    expect(isSharedCall('docx.styleSet', [{ id: 'x' }, {}])).toBe(false)
    expect(isSharedCall('docx.page', [{ w: '612' }])).toBe(false)
    expect(isSharedCall('docx.page', [{ w: 612, __proto__: null, src: 'x' }])).toBe(false)
    expect(isSharedCall('docx.page', [[612]])).toBe(false)
    expect(isSharedCall('docx.hf', [{ parts: { body: [] } }])).toBe(false)
    expect(isSharedCall('docx.hf', [{ parts: { header: [{ text: 5 }] } }])).toBe(false)
    expect(isSharedCall('docx.hf', [{ raw: { header: { xml: '<x/>' } } }])).toBe(false)
  })

  test('a `call` from a peer naming another method is not run by the clients that receive it', async () => {
    const { DocumentClient } = await import('../src/core/worker/client')
    const { startCollab } = await import('../src/collab')
    const { registerHost } = await import('../src/collab/hosts')
    const { DocxEditor } = await import('../src/react/docx/DocxEditor')
    const hub = new CollabHub()
    const join = async (name: string) => {
      const client = await DocumentClient.open(Bun.file(S('sample.docx')) as unknown as Blob, { worker: false })
      const st = { blocks: [] as any[], heights: new WeakMap(), dirty: new Set<number>(), frontier: 0 }
      client.on('docx:blocks', (b) => st.blocks.push(...b))
      const done = new Promise<void>((r) => client.on('docx:done', () => r()))
      void client.call('docx.start')
      await done
      registerHost(client, 'docx', { editor: new DocxEditor(client, st as any, () => {}), st: st as any })
      const calls: string[] = []
      const direct = client.direct.bind(client) as (m: string, ...a: unknown[]) => Promise<unknown>
      client.direct = ((m: string, ...a: unknown[]) => (calls.push(m), direct(m, ...a))) as typeof client.direct
      const transport = new MemoryTransport(hub, () => 1)
      const collab = startCollab(client, { transport, room: 'r', user: { name } })
      return { client, collab, transport, calls }
    }
    const a = await join('Ann')
    const b = await join('Bob')
    const settle = async () => {
      for (let i = 0; i < 300; i++) {
        await new Promise((r) => setTimeout(r, 10))
        await Promise.all([a, b].map((c) => c.collab.session.idle()))
        if ([a, b].every((c) => c.collab.pending === 0 && c.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
      }
      throw new Error('did not settle')
    }
    await settle()
    const errors: string[] = []
    b.collab.session.on('error', (e) => errors.push(e.message))
    const quiet = console.error
    console.error = () => {}
    try {
      // what a modified client would send: any worker method, with its arguments
      a.transport.send({ t: 'ops', id: 'evil-1', base: a.collab.session.rev, ops: [{ t: 'call', method: 'open', args: ['https://probe.invalid/doc.docx', {}] }] })
      a.transport.send({ t: 'ops', id: 'evil-2', base: a.collab.session.rev, ops: [{ t: 'call', method: 'save', args: [] }] })
      a.transport.send({ t: 'ops', id: 'evil-3', base: a.collab.session.rev, ops: [{ t: 'call', method: 'docx.page', args: [{ w: 400, evil: 1 }] }] })
      for (let i = 0; i < 100 && b.collab.session.rev < 3; i++) await new Promise((r) => setTimeout(r, 10))
      await b.collab.session.idle()
    } finally {
      console.error = quiet
    }
    expect(b.collab.session.rev).toBe(3)
    expect(b.calls).not.toContain('open')
    expect(b.calls).not.toContain('save')
    expect(b.calls).not.toContain('docx.page')
    expect(errors.length).toBe(3)
    expect(errors[0]).toMatch(/refused/)
    // the room goes on: a page setup one client asks for reaches the other
    b.calls.length = 0
    await b.client.call('docx.page', { w: 500 })
    for (let i = 0; i < 100 && !a.calls.includes('docx.page'); i++) await new Promise((r) => setTimeout(r, 10))
    expect(a.calls).toContain('docx.page')
    expect(b.calls).toContain('docx.page')
    a.collab.close()
    b.collab.close()
  })

  test('the color of a peer is a color for everyone in the room', async () => {
    const hub = new CollabHub()
    const adapter: Adapter<unknown> = { transform: (op) => op, apply: () => ({}), revert: () => {} }
    const bad = '#fff url(https://probe.invalid/peer.png)'
    const evil = new CollabSession(new MemoryTransport(hub, () => 1), adapter, { room: 'c', user: { name: 'Eve', color: bad } })
    const ann = new CollabSession(new MemoryTransport(hub, () => 1), adapter, { room: 'c', user: { name: 'Ann', color: 'teal' } })
    for (let i = 0; i < 200 && !(ann.peers.size === 1 && evil.peers.size === 1); i++) await new Promise((r) => setTimeout(r, 5))
    const seen = [...ann.peers.values()][0]
    expect(seen.name).toBe('Eve')
    expect(PEER_COLORS).toContain(seen.color)
    expect([...evil.peers.values()][0].color).toBe('teal')

    // a hub that relays what it is given (another implementation, an older one): the client checks as well
    const relay = new CollabSession(
      {
        connect() {
          this.onStatus?.('open')
          queueMicrotask(() => this.onMessage?.({ t: 'welcome', site: 1, seq: 0, from: 0, log: [], peers: [{ site: 2, name: 'Eve', color: bad }] }))
          queueMicrotask(() => this.onMessage?.({ t: 'join', peer: { site: 3, name: 'Mal', color: 'red;background:url(x)' } }))
        },
        send() {},
        close() {},
      } as ConstructorParameters<typeof CollabSession>[0],
      adapter,
      { room: 'c', user: { name: 'Ann' } },
    )
    for (let i = 0; i < 200 && relay.peers.size < 2; i++) await new Promise((r) => setTimeout(r, 5))
    for (const p of relay.peers.values()) expect(PEER_COLORS).toContain(p.color)
    evil.close()
    ann.close()
    relay.close()
  })
})
