/**
 * What else in a workbook points at the cells of a sheet, besides formulas: filters, links, validations, conditional
 * formats and page breaks of the sheet itself (and, on the other sheets, the formulas of their conditional formats and
 * validations and the locations of their links, which may name it); the ones Excel 2010 and later keep in a sheet's
 * extension list (x14 validations, conditional formats, sparklines); defined names (named ranges, print areas),
 * tables, pivot tables and the source of their cache, the anchors of pictures and charts, the cells a chart draws, the
 * cells form controls and shapes are linked to. All of it follows the cells when rows / columns are inserted or
 * deleted, and names the sheet as it is called when it is renamed.
 *
 * Left as the file has it, on purpose: the references of other workbooks (`xl/externalLinks`: they name cells of
 * files we do not hold), scenarios' `inputCells` and consolidation `dataRef`s (rare, and a deleted cell cannot be
 * told from a moved one without the scenario's own sheet), and a reference to this sheet written in a form control
 * or a shape of ANOTHER sheet (it names the sheet; only the references a sheet's own controls make are followed).
 */
import type { OpcPackage } from '../opc'
import { escAttr, escText, getAttr, isNode, kidOf, kidsOf, local, parseRaw, prefixOf, rootEl, serialize, setAttr, textContent, el, type RChild, type RNode } from '../raw'
import { renameSheetInFormula, shiftFormula } from './formula'
import { colName, MAX_COL, MAX_ROWS, parseRef } from './workbook'

/** rows or columns inserted (delta > 0) or deleted (delta < 0) at `at` */
export interface Shift {
  axis: 'row' | 'col'
  at: number
  delta: number
}

/** a part rewritten by an edit: its text before and after (undoing puts the first back) */
export interface PartEdit {
  path: string
  prev: string
  next: string
}

/** index after the shift; null when it is among those deleted */
function shiftIndex(x: number, s: Shift): number | null {
  if (s.delta >= 0) return x >= s.at ? x + s.delta : x
  return x < s.at ? x : x < s.at - s.delta ? null : x + s.delta
}

/** inclusive span after the shift (an insert inside it widens it, a delete narrows it); null when all of it is deleted */
function shiftSpan(a: number, b: number, s: Shift, max: number): [number, number] | null {
  if (s.delta >= 0) {
    if (a >= s.at) a += s.delta
    if (b >= s.at) b += s.delta
    return a > max ? null : [a, Math.min(b, max)]
  }
  const end = s.at - s.delta
  if (b < s.at) return [a, b]
  if (a >= end) return [a + s.delta, b + s.delta]
  const na = a < s.at ? a : s.at
  const nb = b < end ? s.at - 1 : b + s.delta
  return nb < na ? null : [na, nb]
}

const RANGE = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})(?::\$?([A-Za-z]{1,3})\$?(\d{1,7}))?$/

/** One range of a list (`A1`, `B2:C9`) after the shift; null when deleted; the text itself when it is not a range. */
function shiftRange(text: string, s: Shift): string | null {
  const m = RANGE.exec(text)
  if (!m) return text
  const [r0, c0] = parseRef(`${m[1].toUpperCase()}${m[2]}`)
  const [r1, c1] = m[3] ? parseRef(`${m[3].toUpperCase()}${m[4]}`) : [r0, c0]
  const rows = s.axis === 'row' ? shiftSpan(r0, r1, s, MAX_ROWS - 1) : ([r0, r1] as [number, number])
  const cols = s.axis === 'col' ? shiftSpan(c0, c1, s, MAX_COL - 1) : ([c0, c1] as [number, number])
  if (!rows || !cols) return null
  const a = `${colName(cols[0])}${rows[0] + 1}`
  const b = `${colName(cols[1])}${rows[1] + 1}`
  return m[3] || a !== b ? `${a}:${b}` : a
}

/** A list of ranges (`sqref`, `ref`: space separated) after the shifts; null when none is left. */
export function shiftSqref(text: string, shifts: Shift[]): string | null {
  let parts = text.trim().split(/\s+/)
  for (const s of shifts) parts = parts.flatMap((p) => shiftRange(p, s) ?? [])
  return parts.length ? parts.join(' ') : null
}

/** elements naming the cells they apply to, by the attribute that does */
const REF_ATTR: Record<string, string> = {
  autoFilter: 'ref', sortState: 'ref', sortCondition: 'ref', hyperlink: 'ref', dataValidation: 'sqref', conditionalFormatting: 'sqref', protectedRange: 'sqref',
  ignoredError: 'sqref', cellWatch: 'r',
}
/**
 * lists that go when their last entry does (a list without one is not valid), and the attribute counting the entries.
 * (`conditionalFormattings`, `sparklines` and `sparklineGroups` are those of the extension list: x14.)
 */
const LISTS: Record<string, string | undefined> = {
  hyperlinks: undefined, dataValidations: 'count', protectedRanges: undefined, ignoredErrors: undefined, rowBreaks: 'count', colBreaks: 'count',
  cellWatches: undefined, conditionalFormattings: undefined, sparklines: undefined, sparklineGroups: undefined,
}
/**
 * elements whose text is a formula. In the extension list (x14) a formula is `<xm:f>`, also inside `<x14:formula1>` and
 * `<x14:cfvo>`: an element that holds elements is not the formula, its `<xm:f>` is.
 */
const FORMULAS = new Set(['formula', 'formula1', 'formula2', 'f'])

/** a sheet whose rows / columns moved, named as the sheet that holds the part is NOT it (see `followNodes`) */
export interface ForeignShift {
  /** the sheet whose rows / columns moved (as it is called when the part is written) */
  sheet: string
  shift: Shift
}

/**
 * What follows `</sheetData>` in a sheet (up to and without `</worksheet>`), after rows / columns moved (`shifts`,
 * in the order they were made) and sheets were renamed (`renames`: [old, new]).
 */
export function followSheetTail(xml: string, shifts: Shift[], renames: [string, string][], sheetName: string, foreign: ForeignShift[] = []): string {
  if (!shifts.length && !renames.length && !foreign.length) return xml
  // the tail ends with the tag that closes the sheet: not part of what is parsed
  const end = xml.lastIndexOf('</')
  if (end < 0) return xml
  let nodes: RChild[]
  try {
    nodes = parseRaw(xml.slice(0, end))
  } catch {
    return xml
  }
  return serialize(followNodes(nodes, shifts, renames, sheetName, foreign)) + xml.slice(end)
}

/**
 * Elements of a sheet's tail, with the rows / columns that moved and the sheets that were renamed: see `followSheetTail`.
 * `foreign`: rows / columns that moved in the OTHER sheets; what this sheet's formulas read of them follows (the
 * ranges the elements apply to are this sheet's own: only `shifts` move those).
 */
export function followNodes(nodes: RChild[], shifts: Shift[], renames: [string, string][], sheetName: string, foreign: ForeignShift[] = []): RChild[] {
  const formula = (text: string) => {
    for (const [from, to] of renames) text = renameSheetInFormula(text, from, to)
    for (const s of shifts) text = shiftFormula(text, { sheet: sheetName, formulaSheet: sheetName, ...s })
    for (const f of foreign) text = shiftFormula(text, { sheet: f.sheet, formulaSheet: sheetName, ...f.shift })
    return text
  }
  const walk = (list: RChild[]): RChild[] => {
    const out: RChild[] = []
    for (const n of list) {
      if (!isNode(n)) {
        out.push(n)
        continue
      }
      const name = local(n.q)
      const attr = REF_ATTR[name]
      // x14 (extension list): the cells are an element, `<xm:sqref>`, not an attribute; with its cells gone the element is
      const sq = shifts.length ? n.c.find((k): k is RNode => isNode(k) && local(k.q) === 'sqref') : undefined
      if (sq) {
        const ref = textContent(sq)
        const next = shiftSqref(ref, shifts)
        if (next === null) continue
        if (next !== ref) sq.c = [escText(next)]
      }
      if (attr && shifts.length) {
        const ref = getAttr(n, attr)
        if (ref !== undefined) {
          const next = shiftSqref(ref, shifts)
          // its cells are gone: so is it
          if (next === null) continue
          if (next !== ref) setAttr(n, attr, next)
        }
      }
      if (name === 'hyperlink') {
        // a link to a place in the workbook names its sheet
        const to = getAttr(n, 'location')
        const next = to === undefined ? undefined : formula(to)
        if (next !== undefined && next !== to) setAttr(n, 'location', next)
      }
      // a value of a conditional format that is a formula (`<cfvo type="formula" val="$A$1"/>`)
      if (name === 'cfvo' && getAttr(n, 'type') === 'formula') {
        const val = getAttr(n, 'val')
        const next = val === undefined ? undefined : formula(val)
        if (next !== undefined && next !== val) setAttr(n, 'val', next)
      }
      if (FORMULAS.has(name) && n.c.length && !n.c.some(isNode)) {
        const text = textContent(n)
        const next = formula(text)
        if (next !== text) n.c = [escText(next)]
      } else {
        const held = n.c.some(isNode)
        n.c = walk(n.c)
        // an extension (or the list of them) whose content all went with its cells
        if (held && (name === 'ext' || name === 'extLst') && !n.c.some(isNode)) continue
        // a group of sparklines without one
        if (name === 'sparklineGroup' && !kidOf(n, 'sparklines')) continue
      }
      if (name === 'rowBreaks' || name === 'colBreaks') {
        // a page break is above a row / left of a column (`id`, 0-based): it goes with it, or to the one that takes its place
        const axis = name === 'rowBreaks' ? 'row' : 'col'
        for (const b of kidsOf(n, 'brk')) {
          let id = Number(getAttr(b, 'id'))
          if (!Number.isInteger(id)) continue
          for (const s of shifts) if (s.axis === axis) id = shiftIndex(id, s) ?? s.at
          setAttr(b, 'id', String(id))
        }
        if (getAttr(n, 'manualBreakCount') !== undefined) setAttr(n, 'manualBreakCount', String(kidsOf(n, 'brk').length))
      }
      if (name in LISTS || name === 'sortState') {
        const kids = kidsOf(n)
        if (name !== 'sortState' && !kids.length) continue
        const count = LISTS[name]
        if (count && getAttr(n, count) !== undefined) setAttr(n, count, String(kids.length))
      }
      out.push(n)
    }
    return out
  }
  return walk(nodes)
}

/** rewrites the text of every `<c:f>` (the cells a chart draws) of a chart part */
const chartFormulas = (xml: string, fn: (f: string) => string) =>
  xml.replace(/(<(?:[\w.-]+:)?f>)([^<]*)(<\/(?:[\w.-]+:)?f>)/g, (all, open: string, text: string, close: string) => {
    const f = textContent(text)
    const g = fn(f)
    return g === f ? all : open + escText(g) + close
  })

const isChart = (path: string) => /^xl\/charts\/[^/]+\.xml$/i.test(path)
const isPivotCache = (path: string) => /^xl\/pivotCache\/pivotCacheDefinition[^/]*\.xml$/i.test(path)
const isCtrlProp = (path: string) => /^xl\/ctrlProps\/[^/]+\.xml$/i.test(path)
const isDrawing = (path: string) => /^xl\/drawings\/[^/]+\.xml$/i.test(path)

/** the attributes of a form control (`<formControlPr>`) that name the cells it is linked to */
const CONTROL_LINKS = ['fmlaLink', 'fmlaRange', 'fmlaGroup', 'fmlaTxbx']

/** the attributes `attrs` of the elements `tag` (a regular expression source, without prefix) of `xml`, their values passed through `fn` */
function mapAttrs(xml: string, tag: string, attrs: string[], fn: (value: string) => string): string {
  const open = new RegExp(`<(?:[\\w.-]+:)?${tag}\\b(?:[^>"']|"[^"]*"|'[^']*')*>`, 'g')
  return xml.replace(open, (el) =>
    el.replace(new RegExp(`(\\s(?:${attrs.join('|')})=)(?:"([^"]*)"|'([^']*)')`, 'g'), (all, pre: string, a: string | undefined, b: string | undefined) => {
      const v = textContent(a ?? b ?? '')
      const w = fn(v)
      return w === v ? all : `${pre}"${escAttr(w)}"`
    }),
  )
}

/** A sheet was renamed in the cells a form control or a shape of a drawing is linked to. */
const renameLinks = (from: string, to: string) => (xml: string, path: string) =>
  isCtrlProp(path) ? mapAttrs(xml, 'formControlPr', CONTROL_LINKS, (f) => renameSheetInFormula(f, from, to)) : mapAttrs(xml, '(?:sp|graphicFrame|cxnSp)', ['textlink'], (f) => renameSheetInFormula(f, from, to))

/** A pivot cache whose data is cells of a sheet: `<worksheetSource ref sheet>`, by `fn` (text of `ref`, called for the ones of `sheet`). */
function cacheSources(xml: string, sheet: string, fn: (ref: string) => string | null): string {
  if (!xml.includes('worksheetSource')) return xml
  const nodes = parseRaw(xml)
  let changed = false
  const walk = (list: RChild[]) => {
    for (const n of list) {
      if (!isNode(n)) continue
      if (local(n.q) === 'worksheetSource') {
        const ref = getAttr(n, 'ref')
        const on = getAttr(n, 'sheet')
        if (ref !== undefined && on !== undefined && on.toLowerCase() === sheet.toLowerCase()) {
          const next = fn(ref)
          if (next !== null && next !== ref) {
            setAttr(n, 'ref', next)
            changed = true
          }
        }
      } else walk(n.c)
    }
  }
  walk(nodes)
  return changed ? serialize(nodes) : xml
}

/** `fn` over the text of each part of `paths` that the package has: the parts it changed */
async function editParts(pkg: OpcPackage, paths: Iterable<string>, fn: (xml: string, path: string) => string): Promise<PartEdit[]> {
  const out: PartEdit[] = []
  for (const path of new Set(paths)) {
    if (!pkg.has(path)) continue
    let prev: string
    try {
      prev = await pkg.text(path)
    } catch {
      continue
    }
    const next = fn(prev, path)
    if (next === prev) continue
    pkg.setPart(path, next)
    out.push({ path, prev, next })
  }
  return out
}

/** the defined names of the workbook part, each rewritten by `fn` */
function definedNames(xml: string, fn: (f: string) => string): string {
  if (!xml.includes('definedName')) return xml
  const nodes = parseRaw(xml)
  let changed = false
  for (const n of kidsOf(kidOf(rootEl(nodes), 'definedNames'), 'definedName')) {
    const f = textContent(n)
    const g = fn(f)
    if (g === f) continue
    n.c = [escText(g)]
    changed = true
  }
  return changed ? serialize(nodes) : xml
}

/**
 * A sheet was renamed: the defined names are done with the list of sheets; here the charts that draw its cells, the
 * pivot caches that read them, and the form controls and shapes linked to them.
 * (The validations and conditional formats of the sheets follow when they are written: `followSheetTail`.)
 */
export async function renameInCharts(pkg: OpcPackage, from: string, to: string): Promise<PartEdit[]> {
  const parts = await editParts(pkg, pkg.paths().filter(isChart), (xml) => chartFormulas(xml, (f) => renameSheetInFormula(f, from, to)))
  // (the name of the sheet a pivot cache reads: `sheet`, not a formula)
  parts.push(...(await editParts(pkg, pkg.paths().filter(isPivotCache), (xml) => renameCacheSheet(xml, from, to))))
  parts.push(...(await editParts(pkg, pkg.paths().filter((p) => isCtrlProp(p) || isDrawing(p)), renameLinks(from, to))))
  return parts
}

/** the pivot cache of `xml` reads `to` where it read the sheet `from` */
function renameCacheSheet(xml: string, from: string, to: string): string {
  if (!xml.includes('worksheetSource')) return xml
  const nodes = parseRaw(xml)
  let changed = false
  const walk = (list: RChild[]) => {
    for (const n of list) {
      if (!isNode(n)) continue
      if (local(n.q) === 'worksheetSource' && getAttr(n, 'sheet')?.toLowerCase() === from.toLowerCase()) {
        setAttr(n, 'sheet', to)
        changed = true
      } else walk(n.c)
    }
  }
  walk(nodes)
  return changed ? serialize(nodes) : xml
}

/** a header cell to write: a table got a column */
export interface NewHeader {
  r: number
  c: number
  text: string
}

/**
 * Rows / columns of sheet `sheetPath` (called `sheetName`) moved: the defined names, the tables of the sheet, the
 * anchors of its pictures and charts, and the cells any chart draws of it, follow. Returns the parts rewritten,
 * and the header cells of the columns tables got (a table names each of its columns in its first row).
 */
export async function followParts(pkg: OpcPackage, mainPath: string, sheetPath: string, sheetName: string, s: Shift): Promise<{ parts: PartEdit[]; headers: NewHeader[] }> {
  const parts: PartEdit[] = []
  const headers: NewHeader[] = []
  const formula = (f: string) => shiftFormula(f, { sheet: sheetName, ...s })
  parts.push(...(await editParts(pkg, [mainPath], (xml) => definedNames(xml, formula))))
  parts.push(...(await editParts(pkg, pkg.paths().filter(isChart), (xml) => chartFormulas(xml, formula))))
  const rels = await pkg.rels(sheetPath).catch(() => undefined)
  const of = (type: string) => [...(rels?.values() ?? [])].filter((r) => r.type.endsWith('/' + type) && !r.external).map((r) => r.target)
  parts.push(...(await editParts(pkg, of('table'), (xml) => followTable(xml, s, headers))))
  parts.push(...(await editParts(pkg, of('drawing'), (xml) => followDrawing(xml, s))))
  // the pivot tables of the sheet (where they are) and the pivot caches that read it (what they read)
  parts.push(...(await editParts(pkg, of('pivotTable'), (xml) => followPivotLocation(xml, s))))
  parts.push(...(await editParts(pkg, pkg.paths().filter(isPivotCache), (xml) => cacheSources(xml, sheetName, (ref) => shiftSqref(ref, [s])))))
  // the cells the sheet's own form controls and shapes are linked to
  const own = (f: string) => shiftFormula(f, { sheet: sheetName, formulaSheet: sheetName, ...s })
  parts.push(...(await editParts(pkg, of('ctrlProp'), (xml) => mapAttrs(xml, 'formControlPr', CONTROL_LINKS, own))))
  parts.push(...(await editParts(pkg, of('drawing'), (xml) => mapAttrs(xml, '(?:sp|graphicFrame|cxnSp)', ['textlink'], own))))
  return { parts, headers }
}

/** A table after the shift: its range and filter moved; columns inserted in it or deleted from it are its own. */
function followTable(xml: string, s: Shift, headers: NewHeader[]): string {
  const nodes = parseRaw(xml)
  const table = rootEl(nodes)
  const ref = table && getAttr(table, 'ref')
  const m = ref ? RANGE.exec(ref) : null
  if (!table || !m || !m[3]) return xml
  const next = shiftSqref(ref!, [s])
  // all its cells deleted: left as it is (taking a table out of a workbook is more than its part)
  if (next === null) return xml
  const [r0, c0] = parseRef(`${m[1].toUpperCase()}${m[2]}`)
  const c1 = parseRef(`${m[3].toUpperCase()}${m[4]}`)[1]
  const list = kidOf(table, 'tableColumns')
  const cols = kidsOf(list, 'tableColumn')
  if (s.axis === 'col' && list && cols.length === c1 - c0 + 1) {
    const P = prefixOf(table.q)
    if (s.delta > 0 && s.at > c0 && s.at <= c1) {
      // columns inserted inside: each is a column of the table, named in its header row
      const names = new Set(cols.map((c) => (getAttr(c, 'name') ?? '').toLowerCase()))
      let id = Math.max(0, ...cols.map((c) => Number(getAttr(c, 'id')) || 0))
      const added: RNode[] = []
      const hasHeader = getAttr(table, 'headerRowCount') !== '0'
      for (let k = 0, n = cols.length + 1; k < s.delta; k++) {
        while (names.has(`column${n}`)) n++
        const name = `Column${n}`
        names.add(name.toLowerCase())
        added.push(el(P + 'tableColumn', { id: String(++id), name }))
        // (the sheet's own row, where the table moved to if rows moved before)
        if (hasHeader) headers.push({ r: r0, c: s.at + k, text: name })
      }
      list.c.splice(list.c.indexOf(cols[s.at - c0]), 0, ...added)
    } else if (s.delta < 0) {
      const gone = new Set<RChild>(cols.filter((_, i) => c0 + i >= s.at && c0 + i < s.at - s.delta))
      if (gone.size) list.c = list.c.filter((c) => !gone.has(c))
    }
    if (getAttr(list, 'count') !== undefined) setAttr(list, 'count', String(kidsOf(list, 'tableColumn').length))
  }
  setAttr(table, 'ref', next)
  const filter = kidOf(table, 'autoFilter')
  const fref = filter && getAttr(filter, 'ref')
  if (filter && fref) {
    const f = shiftSqref(fref, [s])
    if (f) setAttr(filter, 'ref', f)
    for (const st of kidsOf(filter, 'sortState')) {
      const sr = getAttr(st, 'ref')
      const moved = sr ? shiftSqref(sr, [s]) : null
      if (moved) setAttr(st, 'ref', moved)
    }
  }
  return serialize(nodes)
}

/** A pivot table after the shift: the cells it fills (`<location ref>`; the offsets of its header and data are relative to it). */
function followPivotLocation(xml: string, s: Shift): string {
  if (!xml.includes('location')) return xml
  const nodes = parseRaw(xml)
  const loc = kidOf(rootEl(nodes), 'location')
  const ref = loc && getAttr(loc, 'ref')
  if (!loc || !ref) return xml
  const next = shiftSqref(ref, [s])
  // all its cells deleted: left as it is (taking a pivot table out of a workbook is more than its part)
  if (next === null || next === ref) return xml
  setAttr(loc, 'ref', next)
  return serialize(nodes)
}

/** A drawing after the shift: the cells its pictures and charts are anchored to moved. */
function followDrawing(xml: string, s: Shift): string {
  const tag = s.axis === 'row' ? 'row' : 'col'
  const max = (s.axis === 'row' ? MAX_ROWS : MAX_COL) - 1
  // <xdr:row>12</xdr:row> inside <xdr:from> / <xdr:to>: a corner in a deleted row / column lands on the first one after
  return xml.replace(new RegExp(`(<((?:[\\w.-]+:)?)${tag}>)\\s*(\\d+)\\s*(</\\2${tag}>)`, 'g'), (all, open: string, _p: string, v: string, close: string) => {
    const x = Number(v)
    const y = Math.min(max, shiftIndex(x, s) ?? s.at)
    return y === x ? all : `${open}${y}${close}`
  })
}

/**
 * The text of a sheet part from the end of its rows on (the filters, validations, conditional formats… after
 * `</sheetData>`), read without holding the rows.
 */
export async function sheetTail(pkg: OpcPackage, path: string): Promise<string> {
  const reader = (await pkg.stream(path)).getReader()
  const dec = new TextDecoder()
  let tail = ''
  let found = false
  for (;;) {
    const { done, value } = await reader.read()
    const text = done ? dec.decode() : dec.decode(value, { stream: true })
    if (found) tail += text
    else {
      // (the closing tag may straddle two reads: the end of the last one is kept)
      const s = tail + text
      const m = /<\/(?:[\w.-]+:)?sheetData>|<(?:[\w.-]+:)?sheetData\s*\/>/.exec(s)
      if (m) {
        found = true
        tail = s.slice(m.index + m[0].length)
      } else tail = s.slice(-32)
    }
    if (done) break
  }
  return found ? tail : ''
}
