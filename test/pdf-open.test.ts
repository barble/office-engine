import { describe, expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import { isPdf, namedPdf } from '../src/core/filetype'
import { importFile, OPEN_ACCEPT } from '../src/react/file/importFile'
import { pdfAssets, workerBeside } from '../src/react/pdf/pdfjs'
import { failure } from '../src/react/pdf/PdfView'
import { de } from '../src/react/strings/de'
import { en } from '../src/react/strings/en'
import { zhCn } from '../src/react/strings/zh-cn'
import { convert } from '../packages/convert/src/convert'
import { longPdf, samplePdf } from './pdf-builder'

const enc = (s: string) => new TextEncoder().encode(s)

async function open(src: Blob | Uint8Array, name?: string) {
  const engine = new Engine(() => {})
  const info = await engine.open(src instanceof Uint8Array ? new Blob([src as Uint8Array<ArrayBuffer>]) : src, name ? { name } : {})
  return { engine, info }
}

describe('PDF files open as they are', () => {
  test('the kind, name and size; nothing read past the first bytes', async () => {
    const bytes = await samplePdf()
    const { info } = await open(bytes, 'report.pdf')
    expect(info).toEqual({ kind: 'pdf', name: 'report.pdf', size: bytes.length })
  })

  test('its bytes are read as pdf.js asks for them: any range, cut to the file', async () => {
    const bytes = await longPdf(40)
    const { engine } = await open(bytes, 'long.pdf')
    const read = (a: number, b: number) => engine.call('pdf.read', [a, b]) as Promise<Uint8Array>
    expect(await read(0, 8)).toEqual(bytes.subarray(0, 8))
    expect(await read(1000, 70000)).toEqual(bytes.subarray(1000, 70000))
    expect(await read(bytes.length - 10, bytes.length + 500)).toEqual(bytes.subarray(bytes.length - 10))
    expect((await read(bytes.length + 5, bytes.length + 9)).length).toBe(0)
    expect((await read(-20, 4)).length).toBe(4)
    await expect(read(NaN, 4)).rejects.toThrow('Invalid range')
  })

  test('saved, it is the file as it was; never unsaved; the methods of documents are refused', async () => {
    const bytes = await samplePdf()
    const { engine } = await open(new File([bytes as Uint8Array<ArrayBuffer>], 'x.pdf', { type: 'application/pdf' }))
    const saved = (await engine.call('save', [])) as Blob
    expect(saved.type).toBe('application/pdf')
    expect(new Uint8Array(await saved.arrayBuffer())).toEqual(new Uint8Array(bytes))
    expect(await engine.call('dirty', [])).toBe(false)
    await expect(engine.call('docx.start', [])).rejects.toThrow('Operation not available for pdf')
    await expect(engine.call('part', ['docProps/core.xml'])).rejects.toThrow('Operation not available for pdf')
  })

  test('the header first, or within the first 1,024 bytes of a file its name or type calls a PDF', async () => {
    const late = enc('\r\n\r\n%PDF-1.4\n1 0 obj << >> endobj\n')
    expect(isPdf(late)).toBe(false)
    expect(isPdf(late, true)).toBe(true)
    expect(isPdf(enc(' '.repeat(1100) + '%PDF-1.4'), true)).toBe(false)
    expect(namedPdf('Scan.PDF', undefined)).toBe(true)
    expect(namedPdf(undefined, 'application/pdf')).toBe(true)
    expect(namedPdf('notes.md', 'text/markdown')).toBe(false)
    expect((await open(late, 'scan.pdf')).info.kind).toBe('pdf')
    // a text that only mentions the header is text
    const { info } = await open(enc('How to tell a PDF: it starts with %PDF-1.7 and ends with %%EOF.\n'), 'notes.txt')
    expect(info).toMatchObject({ kind: 'docx', imported: 'text' })
  })
})

describe('File → Open', () => {
  test('takes PDF files, by name or by their bytes', async () => {
    expect(OPEN_ACCEPT.split(',')).toContain('.pdf')
    const bytes = await samplePdf()
    const named = await importFile(new File([bytes as Uint8Array<ArrayBuffer>], 'a.pdf'), () => 'refused')
    expect(named).toMatchObject({ name: 'a.pdf', converted: false })
    const unnamed = await importFile(new File([bytes as Uint8Array<ArrayBuffer>], 'download'), () => 'refused')
    expect(unnamed.converted).toBe(false)
  })
})

describe('pdf.js given by its address', () => {
  test('its worker and assets are found beside its module file', () => {
    expect(workerBeside('https://cdn.example/pdfjs-dist@5/build/pdf.min.mjs')).toBe('https://cdn.example/pdfjs-dist@5/build/pdf.worker.min.mjs')
    expect(workerBeside('https://cdn.example/pdfjs/build/pdf.mjs?v=2')).toBe('https://cdn.example/pdfjs/build/pdf.worker.mjs?v=2')
    expect(workerBeside('https://cdn.example/viewer.js')).toBeNull()
    expect(pdfAssets('https://cdn.example/pdfjs-dist@5/build/pdf.min.mjs')).toEqual({
      cMapUrl: 'https://cdn.example/pdfjs-dist@5/cmaps/',
      cMapPacked: true,
      standardFontDataUrl: 'https://cdn.example/pdfjs-dist@5/standard_fonts/',
      wasmUrl: 'https://cdn.example/pdfjs-dist@5/wasm/',
    })
    expect(pdfAssets({ module: () => Promise.resolve({}), assets: 'https://files.example/pdfjs' }).cMapUrl).toBe('https://files.example/pdfjs/cmaps/')
    // imported by the host's bundler: where its files are is not known
    expect(pdfAssets(() => Promise.resolve({}))).toEqual({})
  })
})

describe('a PDF that does not open says what went wrong', () => {
  const raised = (name: string, message: string) => Object.assign(new Error(message), { name })
  test('a pdf.js the engine cannot parse is told apart from a damaged file', () => {
    // an engine without `class … static {}` (Chrome before 94) throws this on the pdf.js build itself
    expect(failure(raised('SyntaxError', "Unexpected token '{'"), en)).toBe(en.pdf.engineTooOld)
    // also when the failure is wrapped in another error type, only the wording left
    expect(failure(raised('TypeError', "Unexpected token '{'"), en)).toBe(en.pdf.engineTooOld)
    expect(failure(raised('InvalidPDFException', 'Invalid PDF structure'), en)).toBe(en.pdf.damaged)
    expect(failure(raised('PasswordException', 'No password given'), en)).toBe(en.pdf.password)
    // anything else is shown as it was raised
    expect(failure(new Error('Range: bad request'), en)).toBe('Range: bad request')
    // every table has the wording, not only English
    expect(failure(raised('SyntaxError', 'x'), zhCn)).toBe(zhCn.pdf.engineTooOld)
    expect(failure(raised('SyntaxError', 'x'), de)).toBe(de.pdf.engineTooOld)
  })
})

describe('conversion', () => {
  test('a PDF file is not converted, and says so', async () => {
    await expect(convert(await samplePdf(), { name: 'a.pdf', to: 'docx' })).rejects.toMatchObject({ code: 'unsupported' })
  })
})
