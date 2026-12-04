/**
 * pdf.js, which reads and draws PDF files for the viewer: the host's own (the library ships none and depends on none),
 * loaded when a PDF file is first shown. pdf.js parses in a worker of its own, which the host sets up as pdf.js asks
 * (`GlobalWorkerOptions.workerSrc` or `workerPort`), or which is found next to a module given by its address.
 */
import type * as PdfJsLib from 'pdfjs-dist'
import type { PdfJsModule, PdfJsOptions, PdfJsSource } from './source'

export type PdfJs = typeof PdfJsLib

/** the page's address, which relative addresses are read from (none without a DOM: then they must be whole) */
const pageBase = () => (typeof document === 'undefined' ? undefined : document.baseURI)

const byUrl = new Map<string, Promise<PdfJs>>()
const byRef = new WeakMap<object, Promise<PdfJs>>()

/** the module a source gives, its default export when it is one (a CommonJS build); an error when it is not pdf.js */
function checked(m: unknown): PdfJs {
  const lib = (m as { getDocument?: unknown; default?: unknown })?.getDocument ? m : (m as { default?: unknown })?.default
  if (typeof (lib as { getDocument?: unknown })?.getDocument !== 'function' || typeof (lib as { TextLayer?: unknown }).TextLayer !== 'function') {
    throw new Error('The pdfjs option is not pdf.js (pdfjs-dist 4 or later)')
  }
  return lib as PdfJs
}

/** the worker beside a pdf.js module file: pdf.mjs → pdf.worker.mjs, pdf.min.mjs → pdf.worker.min.mjs */
export function workerBeside(url: string): string | null {
  const u = new URL(url)
  const m = /\/pdf(\.min)?\.mjs$/.exec(u.pathname)
  if (!m) return null
  u.pathname = u.pathname.slice(0, m.index) + `/pdf.worker${m[1] ?? ''}.mjs`
  return u.href
}

const isOptions = (src: PdfJsSource): src is PdfJsOptions => typeof src === 'object' && src !== null && 'module' in src && !('getDocument' in src)

/** the folder pdfjs-dist serves its assets from, as `assets` or beside a module given by its address */
function assetsOf(src: PdfJsSource): string | null {
  if (isOptions(src) && src.assets) return new URL(src.assets.endsWith('/') ? src.assets : src.assets + '/', pageBase()).href
  const mod = isOptions(src) ? src.module : src
  if (typeof mod !== 'string') return null
  const url = new URL(mod, pageBase())
  // pdfjs-dist's own layout: build/pdf.min.mjs, cmaps/, standard_fonts/, wasm/
  return /\/build\/pdf(\.min)?\.mjs$/.test(url.pathname) ? new URL('../', url).href : null
}

/** what pdf.js is told of its assets when opening a file */
export function pdfAssets(src: PdfJsSource): { cMapUrl?: string; cMapPacked?: boolean; standardFontDataUrl?: string; wasmUrl?: string } {
  const base = assetsOf(src)
  return base ? { cMapUrl: base + 'cmaps/', cMapPacked: true, standardFontDataUrl: base + 'standard_fonts/', wasmUrl: base + 'wasm/' } : {}
}

/** pdf.js from what the host gave, loaded once per module or address */
export function loadPdfJs(source: PdfJsSource): Promise<PdfJs> {
  const src: PdfJsModule = isOptions(source) ? source.module : source
  if (typeof src === 'string') {
    const url = new URL(src, pageBase()).href
    let p = byUrl.get(url)
    if (!p) {
      // (an address known only when the page runs: bundlers leave the import to the browser)
      p = import(/* @vite-ignore */ /* webpackIgnore: true */ url).then((m) => {
        const lib = checked(m)
        const opts = lib.GlobalWorkerOptions
        const worker = workerBeside(url)
        if (!opts.workerSrc && !opts.workerPort && worker) opts.workerSrc = worker
        return lib
      })
      // a failed load is tried again the next time
      p.catch(() => byUrl.delete(url))
      byUrl.set(url, p)
    }
    return p
  }
  let p = byRef.get(src)
  if (!p) {
    p = typeof src === 'function' ? src().then(checked) : Promise.resolve().then(() => checked(src))
    p.catch(() => byRef.delete(src))
    byRef.set(src, p)
  }
  return p
}
