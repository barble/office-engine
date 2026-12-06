/**
 * Selecting text drawn by pdf.js with the mouse. A page's text is a layer of transparent runs over its picture, with
 * gaps between the runs: dragged over a gap, the browser would extend the selection to whatever it finds there (the
 * start of the page, the next page). While a selection is made in a layer, an empty block behind its runs fills the
 * layer (`.selecting .endOfContent`, as pdf.js's stylesheet calls them), so the browser leaves the selection alone over
 * the gaps, and the selection is taken to where a reader of the page expects it: to the end of the line the pointer is
 * beside, the end of the last line above it, or the start of the first line on the page.
 */

const layers = new Set<HTMLElement>()
let dragging = false
let attached: Document | null = null
let frame = 0
let last: { x: number; y: number } | null = null

function release() {
  dragging = false
  last = null
  cancelAnimationFrame(frame)
  frame = 0
  for (const l of layers) l.classList.remove('selecting')
}

/** while the pointer is down, every layer the selection reaches is being selected in */
function follow() {
  if (!dragging || !attached) return
  const sel = attached.getSelection()
  const range = sel && sel.rangeCount ? sel.getRangeAt(0) : null
  for (const l of layers) if (range?.intersectsNode(l)) l.classList.add('selecting')
}

function down(e: PointerEvent) {
  if (e.button !== 0) return
  const target = e.composedPath()[0] as Node | undefined
  dragging = [...layers].some((l) => target && l.contains(target))
}

/** the runs of text of a layer, with their boxes */
function runs(layer: HTMLElement): { text: Text; r: DOMRect }[] {
  const out: { text: Text; r: DOMRect }[] = []
  for (const span of layer.querySelectorAll('span')) {
    const t = span.firstChild
    if (t?.nodeType === Node.TEXT_NODE && (t as Text).length && span.childNodes.length === 1) out.push({ text: t as Text, r: span.getBoundingClientRect() })
  }
  return out
}

/** where the selection goes for a pointer at x, y over a gap of the layer (or past its text) */
function placeAt(layer: HTMLElement, x: number, y: number): [Text, number] | null {
  const all = runs(layer)
  if (!all.length) return null
  // beside runs on the pointer's line: the end of the last one to its left, else the start of the first
  const line = all.filter(({ r }) => r.top <= y && y <= r.bottom)
  if (line.length) {
    const left = line.filter(({ r }) => r.left <= x)
    if (left.length) {
      const run = left.reduce((a, b) => (b.r.right > a.r.right ? b : a))
      return [run.text, run.text.length]
    }
    const first = line.reduce((a, b) => (b.r.left < a.r.left ? b : a))
    return [first.text, 0]
  }
  // between lines, or below them: the end of the line above
  const above = all.filter(({ r }) => r.bottom <= y)
  if (above.length) {
    const bottom = Math.max(...above.map(({ r }) => r.bottom))
    const row = above.filter(({ r }) => bottom - r.bottom < Math.max(2, r.height / 2))
    const run = row.reduce((a, b) => (b.r.right > a.r.right ? b : a))
    return [run.text, run.text.length]
  }
  // above the first line: its start
  const first = all.reduce((a, b) => (b.r.top < a.r.top - 1 || (Math.abs(b.r.top - a.r.top) <= 1 && b.r.left < a.r.left) ? b : a))
  return [first.text, 0]
}

/** the layer under the point, else the nearest page above it (between pages), else the first one below */
function layerAt(x: number, y: number): HTMLElement | null {
  let above: { l: HTMLElement; bottom: number } | null = null
  let below: { l: HTMLElement; top: number } | null = null
  for (const l of layers) {
    const r = l.getBoundingClientRect()
    if (y >= r.top && y <= r.bottom && x >= r.left - 200 && x <= r.right + 200) return l
    if (r.bottom < y && (!above || r.bottom > above.bottom)) above = { l, bottom: r.bottom }
    if (r.top > y && (!below || r.top < below.top)) below = { l, top: r.top }
  }
  return above?.l ?? below?.l ?? null
}

function steer() {
  frame = 0
  if (!dragging || !attached || !last) return
  const { x, y } = last
  const layer = layerAt(x, y)
  if (!layer) return
  // (in a shadow root, the document would only name its host)
  const hit = (layer.getRootNode() as Document | ShadowRoot).elementFromPoint(x, y)
  // over a run of text the browser places the selection itself
  if (hit?.tagName === 'SPAN' && hit.parentElement?.closest('.textLayer') && !hit.classList.contains('markedContent')) return
  const sel = attached.getSelection()
  if (!sel || !sel.rangeCount) return
  const at = placeAt(layer, x, y)
  if (!at) return
  if (sel.focusNode === at[0] && sel.focusOffset === at[1]) return
  try {
    sel.extend(at[0], at[1])
  } catch {
    // (a selection the page cannot extend there: the browser's own stands)
  }
}

function move(e: PointerEvent) {
  if (!dragging) return
  last = { x: e.clientX, y: e.clientY }
  if (!frame) frame = requestAnimationFrame(steer)
}

function attach(doc: Document) {
  if (attached === doc) return
  detach()
  attached = doc
  doc.addEventListener('pointerdown', down, true)
  doc.addEventListener('pointermove', move, true)
  doc.addEventListener('pointerup', release, true)
  doc.addEventListener('selectionchange', follow)
  doc.defaultView?.addEventListener('blur', release)
}

function detach() {
  if (!attached) return
  attached.removeEventListener('pointerdown', down, true)
  attached.removeEventListener('pointermove', move, true)
  attached.removeEventListener('pointerup', release, true)
  attached.removeEventListener('selectionchange', follow)
  attached.defaultView?.removeEventListener('blur', release)
  attached = null
  release()
}

/** makes a pdf.js text layer selectable with the mouse; returns what undoes it */
export function selectable(layer: HTMLElement): () => void {
  const end = layer.ownerDocument.createElement('div')
  end.className = 'endOfContent'
  layer.append(end)
  const start = () => layer.classList.add('selecting')
  layer.addEventListener('mousedown', start)
  layers.add(layer)
  attach(layer.ownerDocument)
  return () => {
    layer.removeEventListener('mousedown', start)
    layer.classList.remove('selecting')
    end.remove()
    layers.delete(layer)
    if (!layers.size) detach()
  }
}
