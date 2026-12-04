/**
 * PDF files for the PDF view's tests and the playground, written by the engine's own PDF writer in the fonts every PDF
 * reader has (Helvetica: no font file embedded, nothing licensed): the sample (portrait pages and a landscape one, a
 * link, an outline) and long files of numbered pages.
 */
import { FontBook } from '../src/core/font/book'
import { layoutParagraphs, type ParaSpec, type RunStyle } from '../src/core/draw/text'
import type { DrawItem, Page, Rgba } from '../src/core/draw/types'
import { writePdf } from '../src/core/pdf/writer'

const INK: Rgba = { r: 32, g: 33, b: 36, a: 1 }
const ACCENT: Rgba = { r: 26, g: 115, b: 232, a: 1 }
/** Letter, in px */
const W = 816
const H = 1056
const MARGIN = 96

const style = (size: number, over: Partial<RunStyle> = {}): RunStyle => ({ font: 'Helvetica', size, color: INK, ...over })
const para = (runs: ParaSpec['runs'], over: Partial<ParaSpec> = {}): ParaSpec => ({ runs, align: 'left', marL: 0, indent: 0, before: 0, after: 12, emptySize: 14, lineMult: 1.35, ...over })
const text = (s: string, size = 14, over: Partial<RunStyle> = {}) => ({ text: s, style: style(size, over) })

async function page(paras: ParaSpec[], title: string, w = W, h = H): Promise<Page> {
  const book = new FontBook([])
  const out = await layoutParagraphs(book, paras, w - MARGIN * 2)
  const items: DrawItem[] = [{ t: 'group', transform: [1, 0, 0, 1, MARGIN, MARGIN], items: out.items }]
  return { w, h, items, title }
}

/** the playground's sample.pdf: three Letter pages and a landscape one, a link, an outline of the pages' titles */
export async function samplePdf(): Promise<Uint8Array> {
  const pages = [
    await page(
      [
        para([text('office-engine', 34, { bold: true })], { after: 6 }),
        para([text('A PDF file, shown as it is', 18, { color: { r: 95, g: 99, b: 104, a: 1 } })], { after: 28 }),
        para([text('The pages of a PDF file are drawn by pdf.js, and its text is laid over them: select it with the mouse, copy it, find it.')]),
        para([text('The quick brown fox jumps over the lazy dog.')]),
        para([text('Read more on '), text('p10node.github.io/office-engine', 14, { color: ACCENT, underline: true, href: 'https://p10node.github.io/office-engine/' }), text('.')]),
      ],
      'office-engine',
    ),
    await page(
      [
        para([text('Quarterly numbers', 24, { bold: true })], { after: 16 }),
        para([text('Revenue grew 24% over the quarter, units 18%, and the margin held at 31%.')]),
        para([text('North led the regions; East and West followed within two points of each other.')]),
      ],
      'Quarterly numbers',
    ),
    await page(
      [
        para([text('Pages and zoom', 24, { bold: true })], { after: 16 }),
        para([text('Only the pages near the view are drawn: a long file opens at once and scrolls smoothly.')]),
        para([text('Zoom in and out, or fit the width of the page to the view.')]),
      ],
      'Pages and zoom',
    ),
    await page(
      [
        para([text('A landscape page', 24, { bold: true })], { after: 16 }),
        para([text('Pages of a file need not share a size: this one is turned on its side.')]),
      ],
      'A landscape page',
      H,
      W,
    ),
  ]
  return writePdf(pages, { title: 'office-engine sample', author: 'office-engine' })
}

/** a file of `count` Letter pages, each saying its number ("Page 12 of 300") */
export async function longPdf(count: number): Promise<Uint8Array> {
  const pages: Page[] = []
  for (let i = 1; i <= count; i++) pages.push(await page([para([text(`Page ${i} of ${count}`, 28, { bold: true })]), para([text(`Text of page ${i}.`)])], `Page ${i}`))
  return writePdf(pages, { title: `${count} pages` })
}
