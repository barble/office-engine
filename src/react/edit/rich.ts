/**
 * Pure run-level text operations shared by the DOCX and PPTX editors.
 * A run is either text ({ t: 'text', text }) or an atomic object counting as one character.
 */
import { sameRecord } from '../../core/same'

export interface RRun {
  t: string
  text?: string
  s?: object
  d?: object
  src?: unknown
  href?: string
  lk?: string
  /** comment threads covering the run (DOCX) */
  cm?: string[]
  /** tracked change the run belongs to (DOCX) */
  tc?: object
  /** source run properties beyond the style (DOCX): runs that differ in it stay apart */
  rp?: string
}

export interface Pos {
  /** paragraph address (container path; last segment = index in container) */
  pa: string
  o: number
}

export interface Sel {
  a: Pos
  f: Pos
}

export const rlen = (r: RRun) => (r.t === 'text' ? r.text!.length : 1)
export const plen = (runs: RRun[]) => runs.reduce((n, r) => n + rlen(r), 0)
export const collapsed = (s: Sel) => s.a.pa === s.f.pa && s.a.o === s.f.o
export const shiftPa = (pa: string, d: number) => pa.replace(/(\d+)$/, (n) => String(Number(n) + d))

export function runsText(runs: RRun[]): string {
  return runs.map((r) => (r.t === 'text' ? r.text : '\uFFFC')).join('')
}

export const sameMarks = (a: string[] | undefined, b: string[] | undefined) => (a?.length ?? 0) === (b?.length ?? 0) && (!a || a.every((x, i) => b![i] === x))

const sameText = (a: RRun, b: RRun) =>
  a.t === 'text' && b.t === 'text' && a.href === b.href && a.lk === b.lk && sameRecord(a.s, b.s) && sameRecord(a.d, b.d) && sameMarks(a.cm, b.cm) && sameRecord(a.tc, b.tc) && a.rp === b.rp

/**
 * Comment threads text inserted at `o` joins: those covering both the character before and the one after (typing at
 * the edge of a commented range does not extend it).
 */
export function marksAt(runs: RRun[], o: number): string[] | undefined {
  let before: string[] | undefined
  let after: string[] | undefined
  let pos = 0
  for (const r of runs) {
    const n = rlen(r)
    if (pos < o && o <= pos + n) before = r.cm
    if (pos <= o && o < pos + n) {
      after = r.cm
      break
    }
    pos += n
  }
  const both = before?.filter((id) => after?.includes(id))
  return both?.length ? both : undefined
}

/** `run` covered by exactly the comment threads `cm` */
export function withMarks<R extends RRun>(run: R, cm: string[] | undefined): R {
  if (sameMarks(run.cm, cm)) return run
  const out = { ...run }
  if (cm?.length) out.cm = cm
  else delete out.cm
  return out
}

/** Merges adjacent identical text runs and drops empty ones. */
export function normalize<R extends RRun>(runs: R[]): R[] {
  const out: R[] = []
  for (const r of runs) {
    if (r.t === 'text' && !r.text) continue
    const last = out[out.length - 1]
    if (last && sameText(last, r)) out[out.length - 1] = { ...last, text: last.text! + r.text! }
    else out.push(r)
  }
  return out
}

/** Splits runs at offset o (text runs are cut). */
export function splitRuns<R extends RRun>(runs: R[], o: number): [R[], R[]] {
  const left: R[] = []
  const right: R[] = []
  let pos = 0
  for (const r of runs) {
    const n = rlen(r)
    if (pos + n <= o) left.push(r)
    else if (pos >= o) right.push(r)
    else {
      const cut = o - pos
      left.push({ ...r, text: r.text!.slice(0, cut) })
      right.push({ ...r, text: r.text!.slice(cut) })
    }
    pos += n
  }
  return [left, right]
}

export function sliceRuns<R extends RRun>(runs: R[], a: number, b: number): R[] {
  return splitRuns(splitRuns(runs, b)[0], a)[1]
}

/** the one range of `a` replaced to give `b` (what both start and end with left out), null when they are the same */
export function textDiff(a: string, b: string): { at: number; del: number; ins: number } | null {
  if (a === b) return null
  let pre = 0
  while (pre < a.length && pre < b.length && a[pre] === b[pre]) pre++
  let suf = 0
  while (suf < a.length - pre && suf < b.length - pre && a[a.length - 1 - suf] === b[b.length - 1 - suf]) suf++
  return { at: pre, del: a.length - pre - suf, ins: b.length - pre - suf }
}

/**
 * The change of text `from` → `to` made in `cur`, which is `from` with someone else's change in it: what `to` replaced
 * is replaced in `cur` where it stands now, their text left as it is. `at`: where the replaced text ends in the result.
 * Null when the two changes are of the same characters, or when `from` → `to` changed no text (a look only): the change
 * cannot be told from theirs then.
 */
export function rebaseRuns<R extends RRun>(cur: R[], from: R[], to: R[]): { runs: R[]; at: number } | null {
  const base = runsText(from)
  const mine = textDiff(base, runsText(to))
  if (!mine) return null
  const theirs = textDiff(base, runsText(cur))
  let at = mine.at
  if (theirs) {
    if (theirs.at + theirs.del <= mine.at) at = mine.at - theirs.del + theirs.ins
    else if (theirs.at < mine.at + mine.del) return null
  }
  const [left, rest] = splitRuns(cur, at)
  const [, right] = splitRuns(rest, mine.del)
  return { runs: normalize([...left, ...sliceRuns(to, mine.at, mine.at + mine.ins), ...right]), at: at + mine.ins }
}

/** Text run whose style applies at offset o (left affinity). */
export function runAt<R extends RRun>(runs: R[], o: number): R | undefined {
  const [l, r] = splitRuns(runs, o)
  for (let i = l.length - 1; i >= 0; i--) if (l[i].t === 'text') return l[i]
  return r.find((x) => x.t === 'text')
}

/**
 * [start, end) of the link a caret at `o` is in: the text run it follows (or the first one at 0) and the runs around it
 * with the same target; null when that run is no link.
 */
export function linkSpan(runs: RRun[], o: number): [number, number] | null {
  let pos = 0
  const at: { a: number; b: number; href?: string }[] = []
  for (const r of runs) {
    const n = rlen(r)
    at.push({ a: pos, b: pos + n, href: r.t === 'text' ? r.href : undefined })
    pos += n
  }
  let k = runs.findIndex((r, i) => r.t === 'text' && at[i].a < o && o <= at[i].b)
  if (k < 0) k = runs.findIndex((r) => r.t === 'text')
  const href = k >= 0 ? at[k].href : undefined
  if (!href || (o < at[k].a || o > at[k].b)) return null
  let i = k
  let j = k
  while (i > 0 && at[i - 1].href === href) i--
  while (j < at.length - 1 && at[j + 1].href === href) j++
  return [at[i].a, at[j].b]
}

export function insertText<R extends RRun>(runs: R[], o: number, text: string, style?: Partial<R>, fallback?: Partial<R>): R[] {
  if (!text) return runs
  const [l, r] = splitRuns(runs, o)
  const base = runAt(runs, o)
  let run = { t: 'text', ...(base ?? fallback ?? {}), ...(style ?? {}), text } as R
  // the look of the neighbouring run, not its tracked change: tracking marks new text itself
  if (!style?.tc) delete run.tc
  if (style?.s && base?.s) run.s = { ...base.s, ...style.s }
  if (style?.d || base?.d) run.d = { ...(base?.d ?? {}), ...(style?.d ?? {}) }
  if (run.d && !Object.keys(run.d).length) delete run.d
  run = withMarks(run, marksAt(runs, o))
  return normalize([...l, run, ...r])
}

export function deleteRange<R extends RRun>(runs: R[], a: number, b: number): R[] {
  if (b <= a) return runs
  return normalize([...splitRuns(runs, a)[0], ...splitRuns(runs, b)[1]])
}

/** runs [a, b) join (`on`) or leave comment thread `id` */
export function markRange<R extends RRun>(runs: R[], a: number, b: number, id: string, on: boolean): R[] {
  const [l, rest] = splitRuns(runs, a)
  const [mid, r] = splitRuns(rest, b - a)
  const marked = mid.map((x) => {
    if (x.t !== 'text' && x.t !== 'img') return x
    const has = !!x.cm?.includes(id)
    if (has === on) return x
    return withMarks(x, on ? [...(x.cm ?? []), id] : x.cm!.filter((c) => c !== id))
  })
  return normalize([...l, ...marked, ...r])
}

export function formatRange<R extends RRun>(runs: R[], a: number, b: number, s: object, d: object): R[] {
  const [l, rest] = splitRuns(runs, a)
  const [mid, r] = splitRuns(rest, b - a)
  const fmt = mid.map((x) => (x.t === 'text' ? { ...x, s: { ...(x.s ?? {}), ...s }, d: { ...(x.d ?? {}), ...d } } : x))
  return normalize([...l, ...fmt, ...r])
}

/** Previous grapheme boundary (surrogate pairs + combining marks). */
export function prevBoundary(text: string, o: number): number {
  if (o <= 0) return 0
  type Seg = { segment(s: string): Iterable<{ index: number }> }
  const Segmenter = (Intl as unknown as { Segmenter?: new (l?: string, o?: object) => Seg }).Segmenter
  if (Segmenter) {
    let last = 0
    for (const s of new Segmenter(undefined, { granularity: 'grapheme' }).segment(text.slice(0, o))) last = s.index
    return last
  }
  const c = text.charCodeAt(o - 1)
  return c >= 0xdc00 && c <= 0xdfff && o >= 2 ? o - 2 : o - 1
}

export function nextBoundary(text: string, o: number): number {
  if (o >= text.length) return text.length
  type Seg = { segment(s: string): Iterable<{ index: number; segment: string }> }
  const Segmenter = (Intl as unknown as { Segmenter?: new (l?: string, o?: object) => Seg }).Segmenter
  if (Segmenter) {
    for (const s of new Segmenter(undefined, { granularity: 'grapheme' }).segment(text.slice(o))) return o + s.segment.length
  }
  const c = text.charCodeAt(o)
  return c >= 0xd800 && c <= 0xdbff ? o + 2 : o + 1
}
