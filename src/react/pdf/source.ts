/**
 * pdf.js (pdfjs-dist 4 or later), which the viewer shows PDF files with: the module, a function that imports it
 * (`() => import('pdfjs-dist')`), or the address of its module file (`pdf.min.mjs` on the host's server or a CDN), whose
 * worker (`pdf.worker.min.mjs` beside it) is used when the host has set none.
 */
export type PdfJsModule = string | (() => Promise<unknown>) | { getDocument: unknown }

export interface PdfJsOptions {
  module: PdfJsModule
  /**
   * Where pdfjs-dist's `cmaps/`, `standard_fonts/` and `wasm/` folders are served (an address ending in `/`): the
   * character maps of Chinese, Japanese and Korean fonts a file does not embed, the standard fonts it does not embed,
   * the JPEG 2000 and JBIG2 image decoders. Default: beside a module given by its address (`…/build/pdf.min.mjs` →
   * `…/`); else pdf.js does without them (such text in a font of the system, such pictures left out).
   */
  assets?: string
}

/**
 * pdf.js for PDF files: the module (or how to get it), or that with the address of its assets. Kept apart from the code
 * that uses pdf.js: the declarations of the viewer's props do not need pdfjs-dist installed.
 */
export type PdfJsSource = PdfJsModule | PdfJsOptions
