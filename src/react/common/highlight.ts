/**
 * CSS Custom Highlight API, when this runtime has one that works: `Highlight` plus `CSS.highlights`.
 *
 * The API is stable from Chrome / Edge 105, Safari 17.2 and Firefox 140. Chromium builds before that ship an
 * early registry that is still called `HighlightRegistry` but whose `delete` does not take a name, so a
 * presence check alone is not enough: the registry is probed once (see `PROBE`). Highlights are decoration
 * only — search marks and the text a comment covers — so a runtime without them marks nothing and every
 * other feature keeps working. It also must never throw: these calls are made from layout effects, where an
 * exception unmounts the whole view.
 */

/** name no highlight uses, deleted once to tell a usable registry from an early one */
const PROBE = 'de-probe'

type HighlightApi = { H: new (...r: Range[]) => unknown; reg: Map<string, unknown> }

/** result of the probe, redone when the registry or the constructor is replaced (a test stub, another realm) */
let probed: { H: unknown; reg: unknown; ok: boolean } | null = null

/** `{ H, reg }` when highlights can be registered here, else `null`. */
export function highlightApi(): HighlightApi | null {
  const H = (globalThis as unknown as { Highlight?: HighlightApi['H'] }).Highlight
  // `CSS` is a window global: a runtime without a DOM (a worker, a test) has neither it nor the API
  const reg = (globalThis as unknown as { CSS?: { highlights?: Map<string, unknown> } }).CSS?.highlights
  if (!H || !reg) return null
  if (!probed || probed.H !== H || probed.reg !== reg) {
    let ok = true
    try {
      reg.delete(PROBE)
    } catch {
      ok = false // an early Chromium registry: names are not what its delete takes
    }
    probed = { H, reg, ok }
  }
  return probed.ok ? { H, reg } : null
}

/** Marks `ranges` under `name`, or removes that name when there is nothing to mark. */
export function setHighlight(name: string, ranges: readonly Range[]): void {
  const api = highlightApi()
  if (!api) return
  try {
    if (ranges.length) api.reg.set(name, new api.H(...ranges))
    else api.reg.delete(name)
  } catch {
    // decoration only: a range the engine refuses must not break the document
  }
}

/** Removes the highlight registered under `name`, if any. */
export function dropHighlight(name: string): void {
  const api = highlightApi()
  if (!api) return
  try {
    api.reg.delete(name)
  } catch {
    // decoration only
  }
}
