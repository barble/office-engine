/**
 * The layout of a sheet (merges, column and row sizes, panes, gridlines, filter) as a change records it: a delta of
 * the keys the change touched, each with its value before and after.
 *
 * A change used to keep the whole layout before and after. Undoing it (a rollback in a room, a shared undo) then put
 * back every merge, width and hidden row as it was at that moment, taking away what others did to other keys since:
 * a pending column width rolled back erased the merge a collaborator made meanwhile, for good (the two documents
 * stayed apart). A delta puts back what the change changed and nothing else.
 */
import type { ColInfo, Merge, RowAttrs } from './types'
import type { FilterCol, SheetData } from './workbook'

export interface LayoutState {
  merges?: Merge[]
  colInfo?: ColInfo[]
  rowAttrs?: [number, RowAttrs][]
  frozen?: { rows: number; cols: number }
  gridLines?: boolean
  /** the sheet's filter: its cells and the criteria of its columns (null: none) */
  filter?: { range: Merge; cols: [number, FilterCol][] } | null
}

/** what a `<col>` says apart from the columns it covers */
export type ColProps = Omit<ColInfo, 'min' | 'max'>

type FilterState = NonNullable<LayoutState['filter']> | null

export interface LayoutDelta {
  /** merges that were taken away (`gone`) and made (`made`) */
  merges?: { gone: Merge[]; made: Merge[] }
  /** runs of columns whose `<col>` changed (null: the columns have none) */
  cols?: { min: number; max: number; before: ColProps | null; after: ColProps | null }[]
  /** rows whose attributes changed (null: the row has none) */
  rows?: { r: number; before: RowAttrs | null; after: RowAttrs | null }[]
  frozen?: { before: { rows: number; cols: number }; after: { rows: number; cols: number } }
  grid?: { before: boolean; after: boolean }
  filter?: { before: FilterState; after: FilterState }
}

export function filterState(d: SheetData): FilterState {
  // (the columns in their order, not in the order their criteria were set: two copies that hold the same filter say
  // the same state, whichever way they came by it)
  return d.filter ? { range: { r0: d.filter.r0, c0: d.filter.c0, r1: d.filter.r1, c1: d.filter.c1 }, cols: [...d.filterCols].sort((a, b) => a[0] - b[0]) } : null
}

export function layoutState(d: SheetData): LayoutState {
  return {
    merges: d.merges.map((m) => ({ ...m })),
    colInfo: d.colInfo.map((c) => ({ ...c })),
    rowAttrs: [...d.rowAttrs].map(([k, v]) => [k, { ...v }]),
    frozen: { ...d.frozen },
    gridLines: d.gridLines,
    filter: filterState(d),
  }
}

// ---------------------------------------------------------------- equality (by content, whatever the key order)

const stable = (x?: Record<string, string>) => (x ? Object.entries(x).sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0)) : undefined)

/** a key that is the same for two `<col>`s that say the same of their columns */
export function colKey(p: ColProps | null): string {
  return p ? JSON.stringify([p.w, p.prevW, stable(p.x)]) : ''
}

export function rowKey(a: RowAttrs | null | undefined): string {
  return a ? JSON.stringify([a.ht, a.auto, a.hidden, stable(a.x)]) : ''
}

const mergeKey = (m: Merge) => `${m.r0},${m.c0},${m.r1},${m.c1}`

const props = (c: ColInfo): ColProps => {
  const { min: _a, max: _b, ...rest } = c
  return rest
}

const cloneProps = (p: ColProps | null): ColProps | null => (p ? { ...p, ...(p.x ? { x: { ...p.x } } : {}) } : null)
const cloneRow = (a: RowAttrs | null): RowAttrs | null => (a ? { ...a, ...(a.x ? { x: { ...a.x } } : {}) } : null)

/** the `<col>` of each run of columns between the boundaries of `list` and `other`: [min, max, props of list] */
function runs(list: ColInfo[], at: number[]): { min: number; max: number; p: ColProps | null }[] {
  const out: { min: number; max: number; p: ColProps | null }[] = []
  let k = 0
  for (let i = 0; i + 1 < at.length; i++) {
    const [min, max] = [at[i], at[i + 1] - 1]
    while (k < list.length && list[k].max < min) k++
    const ci = list[k]
    out.push({ min, max, p: ci && ci.min <= min && ci.max >= max ? props(ci) : null })
  }
  return out
}

/** the sorted boundaries (first column of each run) the entries of the lists make */
function bounds(...lists: ColInfo[][]): number[] {
  const s = new Set<number>()
  for (const l of lists) for (const c of l) (s.add(c.min), s.add(c.max + 1))
  return [...s].sort((a, b) => a - b)
}

const sorted = (l: ColInfo[]) => (l.every((c, i) => !i || l[i - 1].min <= c.min) ? l : [...l].sort((a, b) => a.min - b.min))

// ---------------------------------------------------------------- delta

/**
 * What changed between two states, key by key. Only the keys both states have are compared (a state of rows alone,
 * as a cell edit that grew a row makes). Undefined: nothing changed.
 */
export function layoutDelta(before: LayoutState, after: LayoutState): LayoutDelta | undefined {
  const out: LayoutDelta = {}
  if (before.merges && after.merges) {
    const was = new Set(before.merges.map(mergeKey))
    const is = new Set(after.merges.map(mergeKey))
    const gone = before.merges.filter((m) => !is.has(mergeKey(m))).map((m) => ({ ...m }))
    const made = after.merges.filter((m) => !was.has(mergeKey(m))).map((m) => ({ ...m }))
    if (gone.length || made.length) out.merges = { gone, made }
  }
  if (before.colInfo && after.colInfo) {
    const [a, b] = [sorted(before.colInfo), sorted(after.colInfo)]
    const at = bounds(a, b)
    const [ra, rb] = [runs(a, at), runs(b, at)]
    const cols: NonNullable<LayoutDelta['cols']> = []
    for (let i = 0; i < ra.length; i++) {
      if (colKey(ra[i].p) === colKey(rb[i].p)) continue
      const last = cols[cols.length - 1]
      // (runs next to each other that changed alike are one)
      if (last && last.max + 1 === ra[i].min && colKey(last.before) === colKey(ra[i].p) && colKey(last.after) === colKey(rb[i].p)) last.max = ra[i].max
      else cols.push({ min: ra[i].min, max: ra[i].max, before: cloneProps(ra[i].p), after: cloneProps(rb[i].p) })
    }
    if (cols.length) out.cols = cols
  }
  if (before.rowAttrs && after.rowAttrs) {
    const was = new Map(before.rowAttrs)
    const is = new Map(after.rowAttrs)
    const rows: NonNullable<LayoutDelta['rows']> = []
    for (const [r, a] of was) {
      const b = is.get(r)
      if (rowKey(a) !== rowKey(b)) rows.push({ r, before: cloneRow(a), after: cloneRow(b ?? null) })
    }
    for (const [r, b] of is) if (!was.has(r)) rows.push({ r, before: null, after: cloneRow(b) })
    if (rows.length) out.rows = rows
  }
  if (before.frozen && after.frozen && (before.frozen.rows !== after.frozen.rows || before.frozen.cols !== after.frozen.cols)) out.frozen = { before: { ...before.frozen }, after: { ...after.frozen } }
  if (before.gridLines !== undefined && after.gridLines !== undefined && before.gridLines !== after.gridLines) out.grid = { before: before.gridLines, after: after.gridLines }
  if (before.filter !== undefined && after.filter !== undefined && JSON.stringify(before.filter) !== JSON.stringify(after.filter)) out.filter = { before: before.filter, after: after.filter }
  return Object.keys(out).length ? out : undefined
}

/** gives the columns min..max the `<col>` `p` says (null: none), the others as they are */
function setCols(list: ColInfo[], min: number, max: number, p: ColProps | null): ColInfo[] {
  const out: ColInfo[] = []
  for (const ci of list) {
    if (ci.max < min || ci.min > max) out.push(ci)
    else {
      if (ci.min < min) out.push({ ...ci, max: min - 1 })
      if (ci.max > max) out.push({ ...ci, min: max + 1 })
    }
  }
  if (p) out.push({ ...(cloneProps(p) as ColProps), min, max })
  return out.sort((a, b) => a.min - b.min)
}

/** neighbours that say the same are one `<col>` again (what a change undone leaves split) */
function joined(list: ColInfo[]): ColInfo[] {
  const out: ColInfo[] = []
  for (const ci of list) {
    const last = out[out.length - 1]
    if (last && last.max + 1 === ci.min && colKey(props(last)) === colKey(props(ci))) out[out.length - 1] = { ...last, max: ci.max }
    else out.push(ci)
  }
  return out
}

/** sets what `delta` touched to its state `which` (`prev`: before, `next`: after); the rest of the layout stays */
export function applyDelta(d: SheetData, delta: LayoutDelta, which: 'prev' | 'next') {
  const next = which === 'next'
  if (delta.merges) {
    const [drop, add] = next ? [delta.merges.gone, delta.merges.made] : [delta.merges.made, delta.merges.gone]
    const dropped = new Set(drop.map(mergeKey))
    const merges = d.merges.filter((m) => !dropped.has(mergeKey(m)))
    const have = new Set(merges.map(mergeKey))
    for (const m of add) if (!have.has(mergeKey(m))) merges.push({ ...m })
    d.merges = merges
    d.dirtyMerges = true
  }
  if (delta.cols) {
    let list = d.colInfo
    for (const c of delta.cols) list = setCols(list, c.min, c.max, next ? c.after : c.before)
    d.colInfo = joinCols(list)
    d.dirtyCols = true
  }
  if (delta.rows) {
    for (const { r, before, after } of delta.rows) {
      const to = next ? after : before
      if (to) d.rowAttrs.set(r, cloneRow(to)!)
      else d.rowAttrs.delete(r)
      d.dirtyRows.add(r)
    }
  }
  if (delta.frozen) {
    d.frozen = { ...(next ? delta.frozen.after : delta.frozen.before) }
    d.dirtyView = true
  }
  if (delta.grid) {
    d.gridLines = next ? delta.grid.after : delta.grid.before
    d.dirtyView = true
  }
  if (delta.filter) {
    const to = next ? delta.filter.after : delta.filter.before
    d.filter = to ? { ...to.range } : undefined
    d.filterCols = new Map(to?.cols)
    d.dirtyFilter = true
  }
}

/**
 * The delta that sets what `delta` touched to its state `which` from the state the sheet is in now: only the keys
 * that still hold what the change left in them. A key somebody else changed since is theirs (as a cell somebody
 * typed over is, see `restoreRecord`); a merge that cannot come back because another one covers its cells stays out.
 */
export function restoreDelta(d: SheetData, delta: LayoutDelta, which: 'prev' | 'next'): LayoutDelta | undefined {
  const next = which === 'next'
  const out: LayoutDelta = {}
  if (delta.merges) {
    // undone: the merges the change made go, those it took away come back (redone: the other way)
    const [remove, bring] = next ? [delta.merges.gone, delta.merges.made] : [delta.merges.made, delta.merges.gone]
    const have = new Set(d.merges.map(mergeKey))
    const gone = remove.filter((m) => have.has(mergeKey(m)))
    const goneKeys = new Set(gone.map(mergeKey))
    const rest = d.merges.filter((m) => !goneKeys.has(mergeKey(m)))
    const meets = (a: Merge, b: Merge) => a.r1 >= b.r0 && a.r0 <= b.r1 && a.c1 >= b.c0 && a.c0 <= b.c1
    const made: Merge[] = []
    for (const m of bring) {
      if (have.has(mergeKey(m)) && !goneKeys.has(mergeKey(m))) continue
      if (rest.some((x) => meets(x, m)) || made.some((x) => meets(x, m))) continue
      made.push({ ...m })
    }
    if (gone.length || made.length) out.merges = { gone: gone.map((m) => ({ ...m })), made }
  }
  if (delta.cols) {
    const cols: NonNullable<LayoutDelta['cols']> = []
    for (const c of delta.cols) {
      const [left, to] = next ? [c.before, c.after] : [c.after, c.before]
      // (the run as it is now, piece by piece: part of it may be somebody else's by now)
      const here = d.colInfo.filter((ci) => ci.max >= c.min && ci.min <= c.max)
      const at = [...new Set([c.min, c.max + 1, ...here.flatMap((ci) => [Math.max(ci.min, c.min), Math.min(ci.max, c.max) + 1])])].sort((a, b) => a - b)
      for (const run of runs(sorted(here), at)) {
        if (run.max < c.min || run.min > c.max || colKey(run.p) !== colKey(left)) continue
        if (colKey(run.p) === colKey(to)) continue
        cols.push({ min: run.min, max: run.max, before: cloneProps(run.p), after: cloneProps(to) })
      }
    }
    if (cols.length) out.cols = cols
  }
  if (delta.rows) {
    const rows: NonNullable<LayoutDelta['rows']> = []
    for (const { r, before, after } of delta.rows) {
      const [left, to] = next ? [before, after] : [after, before]
      const cur = d.rowAttrs.get(r) ?? null
      if (rowKey(cur) === rowKey(left) && rowKey(cur) !== rowKey(to)) rows.push({ r, before: cloneRow(cur), after: cloneRow(to) })
    }
    if (rows.length) out.rows = rows
  }
  if (delta.frozen) {
    const [left, to] = next ? [delta.frozen.before, delta.frozen.after] : [delta.frozen.after, delta.frozen.before]
    if (d.frozen.rows === left.rows && d.frozen.cols === left.cols && (left.rows !== to.rows || left.cols !== to.cols)) out.frozen = { before: { ...d.frozen }, after: { ...to } }
  }
  if (delta.grid) {
    const [left, to] = next ? [delta.grid.before, delta.grid.after] : [delta.grid.after, delta.grid.before]
    if (d.gridLines === left && left !== to) out.grid = { before: d.gridLines, after: to }
  }
  if (delta.filter) {
    const [left, to] = next ? [delta.filter.before, delta.filter.after] : [delta.filter.after, delta.filter.before]
    const cur = filterState(d)
    if (JSON.stringify(cur) === JSON.stringify(left) && JSON.stringify(left) !== JSON.stringify(to)) out.filter = { before: cur, after: to }
  }
  return Object.keys(out).length ? out : undefined
}

/**
 * The columns of a sheet in their one form: in order, neighbours that say the same joined. The model holds them so from
 * the time the sheet is read, after every edit: what an edit does may depend on where a run of alike columns ends (columns
 * inserted inside a run are of it, those inserted where two runs meet are of neither; a format of whole rows makes cells
 * where a short run of formatted columns crosses them), and the same columns cut in other runs by the edits that made
 * them (a rollback joins what it puts back) would then come out otherwise on two replicas.
 */
export function joinCols(list: ColInfo[]): ColInfo[] {
  const s = sorted(list)
  // (elements of a file may overlap: a column is what the last one over it says, as Excel reads them)
  if (s.every((c, i) => !i || c.min > s[i - 1].max)) return joined(s)
  return joined(resolved(list))
}

/**
 * The columns `list` says, each as the last element over it has it, as runs that do not overlap (in order). From the
 * last element back, each gives the columns no later one took: as many runs as there are, however many elements cover
 * the whole sheet.
 */
function resolved(list: ColInfo[]): ColInfo[] {
  // the columns taken so far: runs in order, apart
  const taken: { min: number; max: number }[] = []
  const out: ColInfo[] = []
  for (let i = list.length - 1; i >= 0; i--) {
    const ci = list[i]
    if (ci.max < ci.min) continue
    // the first run taken that ends at or after the element's first column
    let lo = 0
    let hi = taken.length
    while (lo < hi) {
      const m = (lo + hi) >> 1
      if (taken[m].max < ci.min) lo = m + 1
      else hi = m
    }
    let at = ci.min
    let j = lo
    for (; j < taken.length && taken[j].min <= ci.max; j++) {
      if (taken[j].min > at) out.push({ ...ci, min: at, max: taken[j].min - 1 })
      at = Math.max(at, taken[j].max + 1)
    }
    if (at <= ci.max) out.push({ ...ci, min: at, max: ci.max })
    // the runs it meets are one with it now (and so are runs it touches)
    let a = lo
    if (a > 0 && taken[a - 1].max + 1 === ci.min) a--
    let b = j
    if (b < taken.length && taken[b].min === ci.max + 1) b++
    const min = Math.min(ci.min, a < taken.length ? taken[a].min : ci.min)
    const max = Math.max(ci.max, b > a ? taken[b - 1].max : ci.max)
    taken.splice(a, b - a, { min, max })
  }
  return out.sort((x, y) => x.min - y.min)
}

/** the `<col>`s of a sheet in their one canonical form (see `joinCols`), for a digest */
export function canonCols(list: ColInfo[]): { min: number; max: number; p: ColProps }[] {
  return joinCols(list).map((c) => ({ min: c.min, max: c.max, p: props(c) }))
}
