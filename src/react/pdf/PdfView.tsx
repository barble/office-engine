/**
 * A PDF file, shown as it is: its pages drawn by pdf.js (the host's, see `pdfjs`) on canvases, its text in a layer of
 * its own over each page (selected, copied and found as text), its links followed. View only. The file's bytes are
 * read from the worker as pdf.js asks for them, so a large file on a server that serves ranges is not downloaded
 * whole before its first page shows. Only the pages near the view are drawn; the others are boxes of their size.
 */
import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react'
import type { PDFDocumentLoadingTask, PDFDocumentProxy, PDFPageProxy, RenderTask, TextLayer } from 'pdfjs-dist'
import type { DocumentClient } from '../../core/worker/client'
import { PromptDialog, type PromptSpec } from '../common/Dialog'
import { useLatest, useScroll, useSize } from '../common/hooks'
import { useFileOps, useSelectAll, useViewer } from '../common/Slots'
import { Status } from '../common/Status'
import { ZoomControl, type Zoom } from '../common/ZoomControl'
import { useControllerObserved, useViewCommands, type OutlineItem } from '../controller'
import { formatNumber, useStrings, type Strings } from '../strings'
import { loadPdfJs, pdfAssets, type PdfJs } from './pdfjs'
import { printPdf } from './print'
import { selectable } from './select'
import type { PdfJsSource } from './source'

const PAD = 24
const GAP = 16
/** CSS pixels per PDF point at 100 % (a point is 1/72 in, a CSS pixel 1/96 in) */
const PX = 96 / 72
/** pixels a page's canvas may hold: past them a page is drawn at a lower resolution (browsers refuse larger canvases) */
const MAX_PIXELS = 4096 * 4096
/** pages drawn past the view, in view heights, above and below */
const AHEAD = 1
/** bytes pdf.js asks for at a time */
const CHUNK = 256 * 1024
/** a new zoom is drawn once it has stopped changing for this long (ms): the pages are stretched until then */
const REDRAW_MS = 150

interface Size {
  /** at 100 %, in points (times the page's user unit) */
  w: number
  h: number
}

interface Open {
  lib: PdfJs
  doc: PDFDocumentProxy
  /** the first page's size: every page's until its own is known */
  first: Size
}

/** a destination in the file: an explicit one (`[page, /XYZ, left, top, zoom]`) or a name that stands for one */
type Dest = string | unknown[]

interface Link {
  /** box on the page at 100 %, in percent of its width and height */
  box: [number, number, number, number]
  url?: string
  dest?: Dest
  /** a named action (NextPage, PrevPage, FirstPage, LastPage) */
  action?: string
}

interface Bookmark {
  title: string
  level: number
  dest?: Dest | null
  url?: string | null
  /** the page its place is on, once read (-1: none) */
  page?: number
}

export interface PdfViewProps {
  client: DocumentClient
  /** pdf.js, which reads and draws the file: without it the view says it cannot show PDF files */
  pdfjs?: PdfJsSource
  initialZoom?: Zoom
  onStatus?: (s: string) => void
}

/** the text a failed opening is shown with: what pdf.js raised, named where the viewer has a wording for it */
export function failure(e: unknown, t: Strings): string {
  const { name, message } = (e ?? {}) as { name?: string; message?: string }
  if (name === 'PasswordException') return t.pdf.password
  if (name === 'InvalidPDFException') return t.pdf.damaged
  // the pdf.js a host gave cannot be parsed at all: current builds use `class … static {}` and
  // `Promise.withResolvers`, and the engine says "Unexpected token '{'", which tells a reader nothing
  if (name === 'SyntaxError' || /^Unexpected (?:token|end of input)/.test(message ?? '')) return t.pdf.engineTooOld
  return message || String(e)
}

const SAFE_URL = /^(?:https?|mailto|tel):/i

/** the links of a page's annotations: web addresses, places in the file, page steps */
function linksOf(annotations: Record<string, unknown>[], page: PDFPageProxy): Link[] {
  const vp = page.getViewport({ scale: 1 })
  const out: Link[] = []
  for (const a of annotations) {
    if (a.subtype !== 'Link' || !Array.isArray(a.rect)) continue
    const url = typeof a.url === 'string' && SAFE_URL.test(a.url) ? a.url : undefined
    const dest = typeof a.dest === 'string' || Array.isArray(a.dest) ? (a.dest as Dest) : undefined
    const action = typeof a.action === 'string' ? a.action : undefined
    if (!url && !dest && !action) continue
    const [x1, y1, x2, y2] = vp.convertToViewportRectangle(a.rect as number[])
    const l = (Math.min(x1, x2) / vp.width) * 100
    const t = (Math.min(y1, y2) / vp.height) * 100
    out.push({ box: [l, t, (Math.abs(x2 - x1) / vp.width) * 100, (Math.abs(y2 - y1) / vp.height) * 100], url, dest, action })
  }
  return out
}

/** the text of a page as lines */
async function pageText(page: PDFPageProxy): Promise<string> {
  const tc = await page.getTextContent()
  let s = ''
  for (const it of tc.items) if ('str' in it) s += it.str + (it.hasEOL ? '\n' : '')
  return s.trimEnd()
}

export function PdfView({ client, pdfjs, initialZoom = 'fit', onStatus }: PdfViewProps) {
  const t = useStrings()
  const [open, setOpen] = useState<Open | null>(null)
  const [error, setError] = useState<string | null>(null)
  const [prompt, setPrompt] = useState<PromptSpec | null>(null)
  // (a host's inline `() => import('pdfjs-dist')` is a new function with every render: the file is opened once)
  const pdfjsRef = useLatest(pdfjs)
  const hasPdfjs = !!pdfjs
  const tRef = useLatest(t)

  useEffect(() => {
    const src = pdfjsRef.current
    if (!src) {
      setError(tRef.current.pdf.noReader)
      return
    }
    let live = true
    let task: PDFDocumentLoadingTask | null = null
    let doc: PDFDocumentProxy | null = null
    setError(null)
    void (async () => {
      const lib = await loadPdfJs(src)
      if (!live) return
      const size = client.size
      const head = (await client.call('pdf.read', 0, Math.min(size, CHUNK))) as Uint8Array
      if (!live) return
      // the file's bytes as pdf.js asks for them, from the worker (which reads a URL by ranges, a Blob by slices)
      const range = new lib.PDFDataRangeTransport(size, head)
      range.requestDataRange = (begin: number, end: number) => {
        client.call('pdf.read', begin, end).then(
          (bytes) => live && range.onDataRange(begin, bytes as Uint8Array),
          // (pdf.js waits for the range: a closed document ends with its load)
          () => {},
        )
      }
      task = lib.getDocument({
        range,
        length: size,
        rangeChunkSize: CHUNK,
        // what pdf.js would compile with new Function() it draws without (a page's CSP may refuse eval)
        isEvalSupported: false,
        ...pdfAssets(src),
      })
      task.onPassword = (update: (password: string) => void, reason: number) => {
        if (!live) return
        const tt = tRef.current
        setPrompt({
          title: reason === lib.PasswordResponses.INCORRECT_PASSWORD ? tt.pdf.wrongPassword : tt.pdf.password,
          label: tt.pdf.passwordLabel,
          ok: tt.pdf.unlock,
          secret: true,
          onOk: (pw) => update(pw),
          onCancel: () => {
            if (!live) return
            setError(tt.pdf.password)
            void task?.destroy()
          },
        })
      }
      doc = await task.promise
      if (!live) return
      const vp = (await doc.getPage(1)).getViewport({ scale: 1 })
      if (!live) return
      setOpen({ lib, doc, first: { w: vp.width, h: vp.height } })
    })().catch((e) => {
      if (live) setError(failure(e, tRef.current))
    })
    return () => {
      live = false
      setOpen(null)
      setPrompt(null)
      // (ends the document's reading and frees what its pages hold)
      void (task ?? doc)?.destroy()
    }
  }, [client, hasPdfjs, pdfjsRef, tRef])

  if (error)
    return (
      <div className="de-center">
        <div className="de-error" role="alert">
          <strong>{t.pdf.notShown}</strong>
          <div>{error}</div>
        </div>
      </div>
    )
  if (!open)
    return (
      <div className="de-center">
        <div className="de-spinner" />
        {prompt && <PromptDialog spec={prompt} onClose={() => setPrompt(null)} />}
      </div>
    )
  return <PdfPages key={open.doc.fingerprints[0] ?? ''} open={open} client={client} initialZoom={initialZoom} onStatus={onStatus} />
}

function PdfPages({ open, client, initialZoom, onStatus }: { open: Open; client: DocumentClient; initialZoom: Zoom; onStatus?: (s: string) => void }) {
  const t = useStrings()
  const viewer = useViewer()
  const { ctl, headless } = viewer
  const { doc, lib, first } = open
  const count = doc.numPages
  const [zoom, setZoom] = useState<Zoom>(initialZoom)
  const [scrollRef, size] = useSize<HTMLDivElement>()
  const scroll = useScroll(scrollRef)
  const pagesRef = useRef<HTMLDivElement>(null)

  // ---- page sizes: the first page's for every page until a page's own is read ----
  const sizes = useRef<(Size | undefined)[]>([])
  const [sizesVer, setSizesVer] = useState(0)
  const onSize = useCallback((i: number, w: number, h: number) => {
    const was = sizes.current[i] ?? first
    sizes.current[i] = { w, h }
    if (Math.abs(was.w - w) > 0.01 || Math.abs(was.h - h) > 0.01) setSizesVer((v) => v + 1)
  }, [first])
  const sizeOf = (i: number) => sizes.current[i] ?? first

  // ---- layout ----
  const fit = size.w ? Math.max(0.2, Math.min(2, (size.w - PAD * 2) / (first.w * PX))) : 1
  const z = zoom === 'fit' ? Math.min(fit, 1.25) : zoom
  const s = z * PX
  const layout = useMemo(() => {
    const tops = new Float64Array(count + 1)
    let y = PAD
    let maxW = 0
    for (let i = 0; i < count; i++) {
      const sz = sizes.current[i] ?? first
      tops[i] = y
      y += sz.h * s + GAP
      maxW = Math.max(maxW, sz.w)
    }
    tops[count] = y - GAP + PAD
    return { tops, maxW, total: tops[count] }
  }, [count, s, first, sizesVer]) // eslint-disable-line react-hooks/exhaustive-deps
  const contentW = Math.max(size.w, layout.maxW * s + PAD * 2)
  /** the last page whose top is at or above `y` (0 when none is) */
  const pageAt = useCallback(
    (y: number) => {
      let lo = 0
      let hi = count - 1
      while (lo < hi) {
        const mid = (lo + hi + 1) >> 1
        if (layout.tops[mid] <= y) lo = mid
        else hi = mid - 1
      }
      return lo
    },
    [layout, count],
  )

  // the page in view: the one across the middle of the view, the last one at the end
  const atEnd = size.h > 0 && scroll.y + size.h >= layout.total - 2
  const current = count ? (atEnd ? count - 1 : pageAt(scroll.y + size.h / 2)) : 0
  const from = pageAt(scroll.y - AHEAD * size.h)
  const to = pageAt(scroll.y + size.h * (1 + AHEAD))

  // ---- the place in view, kept when the layout changes (zoom, a page's own size) ----
  const anchor = useRef<{ index: number; frac: number } | null>(null)
  const layoutRef = useLatest({ layout, pageAt, s })
  useEffect(() => {
    const el = scrollRef.current
    if (!el) return
    const on = () => {
      const { layout, pageAt, s } = layoutRef.current
      const i = pageAt(el.scrollTop)
      const h = (sizes.current[i] ?? first).h * s + GAP
      anchor.current = { index: i, frac: (el.scrollTop - layout.tops[i]) / h }
    }
    el.addEventListener('scroll', on, { passive: true })
    return () => el.removeEventListener('scroll', on)
  }, [scrollRef, layoutRef, first])
  useLayoutEffect(() => {
    const el = scrollRef.current
    const a = anchor.current
    if (!el || !a) return
    const h = sizeOf(a.index).h * s + GAP
    el.scrollTop = layout.tops[a.index] + a.frac * h
  }, [layout]) // eslint-disable-line react-hooks/exhaustive-deps

  // ---- going to a page, a place in the file ----
  /** the page a destination is on, -1 when it is on none */
  const destPage = useCallback(
    async (d: Dest | null | undefined): Promise<{ index: number; dest: unknown[] } | null> => {
      const dest = typeof d === 'string' ? await doc.getDestination(d) : d
      if (!Array.isArray(dest) || !dest.length) return null
      const ref = dest[0]
      const index = typeof ref === 'number' ? ref : ref && typeof ref === 'object' ? await doc.getPageIndex(ref as Parameters<PDFDocumentProxy['getPageIndex']>[0]) : -1
      return index >= 0 && index < count ? { index, dest } : null
    },
    [doc, count],
  )
  const goPage = useCallback(
    (i: number, y = 0) => {
      const el = scrollRef.current
      if (!el || !count) return
      const k = Math.max(0, Math.min(count - 1, i))
      el.scrollTop = layout.tops[k] - PAD + y
    },
    [scrollRef, count, layout],
  )
  const goDest = useCallback(
    async (d: Dest | null | undefined) => {
      const at = await destPage(d).catch(() => null)
      if (!at) return
      const { index, dest } = at
      // /XYZ left top zoom: the top of the place, else the top of the page
      const kind = (dest[1] as { name?: string } | undefined)?.name
      const top = kind === 'XYZ' ? dest[3] : kind === 'FitH' || kind === 'FitBH' ? dest[2] : null
      let y = 0
      if (typeof top === 'number') {
        const page = await doc.getPage(index + 1)
        y = Math.max(0, page.getViewport({ scale: layoutRef.current.s }).convertToViewportPoint(0, top)[1] - 8)
      }
      goPage(index, y)
    },
    [doc, destPage, goPage, layoutRef],
  )
  const runAction = useCallback(
    (action: string) => {
      if (action === 'NextPage') goPage(current + 1)
      else if (action === 'PrevPage') goPage(current - 1)
      else if (action === 'FirstPage') goPage(0)
      else if (action === 'LastPage') goPage(count - 1)
    },
    [goPage, current, count],
  )

  // ---- the file's bookmarks, read while a host reads the controller ----
  const observed = useControllerObserved(ctl)
  const [bookmarks, setBookmarks] = useState<Bookmark[] | null>(null)
  useEffect(() => {
    if (!observed) return
    let live = true
    doc.getOutline().then(
      (tree) => {
        const out: Bookmark[] = []
        const walk = (items: typeof tree, level: number) => {
          for (const it of items ?? []) {
            out.push({ title: it.title, level, dest: it.dest as Dest | null, url: it.url })
            walk(it.items, level + 1)
          }
        }
        walk(tree, 0)
        if (!live) return
        setBookmarks(out)
        // the pages they are on, for the one in view
        void Promise.all(out.map((b) => (b.dest ? destPage(b.dest).then((at) => at?.index ?? -1, () => -1) : -1))).then((pages) => {
          if (live) setBookmarks(out.map((b, i) => ({ ...b, page: pages[i] })))
        })
      },
      () => live && setBookmarks([]),
    )
    return () => {
      live = false
    }
  }, [observed, doc, destPage])

  // ---- controller ----
  useEffect(() => {
    ctl?.update({ zoom: { value: zoom, effective: z } })
  }, [ctl, zoom, z])
  useEffect(() => {
    ctl?.update({ page: { current: current + 1, count } })
  }, [ctl, current, count])
  // the bookmark in view: the last one on a page at or before the page in view
  let inView = -1
  if (bookmarks) for (let i = 0; i < bookmarks.length; i++) if ((bookmarks[i].page ?? -1) >= 0 && bookmarks[i].page! <= current) inView = i
  useEffect(() => {
    if (!bookmarks?.length) return void ctl?.update({ outline: null })
    ctl?.update({
      outline: { kind: 'headings', items: bookmarks.map((b, i): OutlineItem => ({ id: String(i), title: b.title, level: b.level, current: i === inView })) },
    })
  }, [ctl, bookmarks, inView])
  useViewCommands(ctl, {
    setZoom,
    gotoPage: (n) => goPage(n - 1),
    goto: (id) => {
      const b = bookmarks?.[Number(id)]
      if (b?.dest) void goDest(b.dest)
      else if (b?.url && SAFE_URL.test(b.url)) window.open(b.url, '_blank', 'noopener,noreferrer')
    },
  })

  // ---- File menu: the file itself, its text, its details; Ctrl/⌘+A ----
  const [info, setInfo] = useState<Record<string, unknown> | null>(null)
  useEffect(() => {
    let live = true
    doc.getMetadata().then(
      (m) => live && setInfo((m.info ?? {}) as Record<string, unknown>),
      () => {},
    )
    return () => {
      live = false
    }
  }, [doc])
  useFileOps({
    print: async () => printPdf((await client.call('save')) as Blob),
    text: async () => {
      const parts: string[] = []
      for (let i = 1; i <= count; i++) parts.push(await pageText(await doc.getPage(i)))
      return parts.join('\n\n') + '\n'
    },
    stats: () => {
      const str = (k: string) => (typeof info?.[k] === 'string' && (info[k] as string).trim()) || ''
      const rows: [string, string][] = []
      const add = (label: string, v: string) => v && rows.push([label, v])
      add(t.details.core.title, str('Title'))
      add(t.details.core.creator, str('Author'))
      add(t.details.core.subject, str('Subject'))
      rows.push([t.pdf.pages, formatNumber(t, count)])
      rows.push([t.pdf.pageSize, t.format.inches(formatNumber(t, +(first.w / 72).toFixed(2)), formatNumber(t, +(first.h / 72).toFixed(2)))])
      add(t.pdf.version, str('PDFFormatVersion'))
      add(t.pdf.application, str('Creator'))
      add(t.pdf.producer, str('Producer'))
      return rows
    },
  })
  useSelectAll(() => {
    const el = pagesRef.current
    const sel = el?.ownerDocument.getSelection()
    if (!el || !sel) return
    const range = el.ownerDocument.createRange()
    range.selectNodeContents(el)
    sel.removeAllRanges()
    sel.addRange(range)
  })

  const pages: React.ReactNode[] = []
  if (size.h > 0)
    for (let i = from; i <= to && i < count; i++) {
      const sz = sizeOf(i)
      const w = sz.w * s
      pages.push(
        <PdfPage
          key={i}
          doc={doc}
          lib={lib}
          index={i}
          s={s}
          top={layout.tops[i]}
          left={Math.max(PAD, (contentW - w) / 2)}
          size={sz}
          label={t.pdf.page(i + 1, t.locale)}
          onSize={onSize}
          onDest={goDest}
          onAction={runAction}
        />,
      )
    }

  return (
    <div style={{ position: 'relative', flex: 1, minWidth: 0, display: 'flex' }}>
      <div ref={scrollRef} className="de-scroll de-pdf" tabIndex={0} style={{ outline: 'none' }} data-testid="de-pdf">
        <div ref={pagesRef} className="de-pdf-pages" style={{ position: 'relative', height: layout.total, width: contentW }}>
          {pages}
        </div>
      </div>
      {!headless && <ZoomControl zoom={zoom} effective={z} onChange={setZoom} />}
      <Status text={count ? t.pdf.status(current + 1, count, t.locale) : ''} onStatus={onStatus} />
    </div>
  )
}

interface PdfPageProps {
  doc: PDFDocumentProxy
  lib: PdfJs
  index: number
  /** CSS pixels per point */
  s: number
  top: number
  left: number
  size: Size
  label: string
  onSize: (i: number, w: number, h: number) => void
  onDest: (d: Dest) => void
  onAction: (a: string) => void
}

function PdfPage({ doc, lib, index, s, top, left, size, label, onSize, onDest, onAction }: PdfPageProps) {
  const boxRef = useRef<HTMLDivElement>(null)
  const textRef = useRef<HTMLDivElement>(null)
  const [page, setPage] = useState<PDFPageProxy | null>(null)
  const [links, setLinks] = useState<Link[]>([])
  const drawn = useRef(false)

  useEffect(() => {
    let live = true
    doc.getPage(index + 1).then(
      (p) => {
        if (!live) return
        const vp = p.getViewport({ scale: 1 })
        onSize(index, vp.width, vp.height)
        setPage(p)
        p.getAnnotations({ intent: 'display' }).then(
          (a) => live && setLinks(linksOf(a as Record<string, unknown>[], p)),
          () => {},
        )
      },
      () => {},
    )
    return () => {
      live = false
    }
  }, [doc, index, onSize])

  // ---- the picture: drawn again once a new zoom stops changing (stretched until then) ----
  useEffect(() => {
    const box = boxRef.current
    if (!page || !box) return
    let task: RenderTask | null = null
    let canvas: HTMLCanvasElement | null = null
    const timer = setTimeout(
      () => {
        const vp = page.getViewport({ scale: s })
        const dpr = box.ownerDocument.defaultView?.devicePixelRatio || 1
        const out = Math.min(dpr, Math.sqrt(MAX_PIXELS / Math.max(1, vp.width * vp.height)))
        const c = (canvas = box.ownerDocument.createElement('canvas'))
        c.width = Math.max(1, Math.floor(vp.width * out))
        c.height = Math.max(1, Math.floor(vp.height * out))
        c.className = 'de-pdf-canvas'
        c.setAttribute('aria-hidden', 'true')
        const ctx = c.getContext('2d')
        if (!ctx) return
        task = page.render({ canvas: c, canvasContext: ctx, viewport: page.getViewport({ scale: s * out }) })
        task.promise.then(
          () => {
            // the new picture replaces the old one once it is drawn: no blank page while it draws
            const old = box.querySelector<HTMLCanvasElement>('canvas.de-pdf-canvas')
            if (old && old !== c) {
              old.width = old.height = 0
              old.remove()
            }
            box.prepend(c)
            canvas = null
            drawn.current = true
          },
          () => {},
        )
      },
      drawn.current ? REDRAW_MS : 0,
    )
    return () => {
      clearTimeout(timer)
      task?.cancel()
      // a canvas never shown gives its memory back at once
      if (canvas) canvas.width = canvas.height = 0
    }
  }, [page, s])
  // (the shown canvas goes with the page; its pixels are freed at once, as some browsers keep them a while)
  useEffect(
    () => () => {
      for (const c of boxRef.current?.querySelectorAll('canvas') ?? []) c.width = c.height = 0
    },
    [],
  )

  // ---- the text: a layer of transparent runs over the picture, laid out again for a new zoom ----
  const textLayer = useRef<TextLayer | null>(null)
  const sRef = useLatest(s)
  useEffect(() => {
    const el = textRef.current
    if (!page || !el) return
    const layer = new lib.TextLayer({ textContentSource: page.streamTextContent(), container: el, viewport: page.getViewport({ scale: sRef.current }) })
    textLayer.current = layer
    let undo: (() => void) | null = null
    layer.render().then(
      () => {
        if (textLayer.current === layer) undo = selectable(el)
      },
      () => {},
    )
    return () => {
      layer.cancel()
      textLayer.current = null
      undo?.()
      // (replaceChildren is Chrome 86: the text layer is emptied the long way instead)
      while (el.firstChild) el.removeChild(el.firstChild)
    }
  }, [page, lib, sRef])
  useEffect(() => {
    if (!page) return
    const timer = setTimeout(() => textLayer.current?.update({ viewport: page.getViewport({ scale: s }) }), REDRAW_MS)
    return () => clearTimeout(timer)
  }, [page, s])

  useEffect(() => () => void page?.cleanup(), [page])

  return (
    <div
      ref={boxRef}
      className="de-pdf-page"
      role="region"
      aria-label={label}
      data-page={index + 1}
      style={{ top, left, width: size.w * s, height: size.h * s, ['--scale-factor' as string]: s, ['--user-unit' as string]: page?.userUnit ?? 1 }}
    >
      <div ref={textRef} className="textLayer" />
      {links.length > 0 && (
        <div className="de-pdf-links">
          {links.map((l, i) => (
            <a
              key={i}
              style={{ left: `${l.box[0]}%`, top: `${l.box[1]}%`, width: `${l.box[2]}%`, height: `${l.box[3]}%` }}
              {...(l.url
                ? { href: l.url, target: '_blank', rel: 'noopener noreferrer nofollow', title: l.url }
                : {
                    href: '#',
                    onClick: (e: React.MouseEvent) => {
                      e.preventDefault()
                      if (l.dest) onDest(l.dest)
                      else if (l.action) onAction(l.action)
                    },
                  })}
            />
          ))}
        </div>
      )}
    </div>
  )
}
