/**
 * What a cell of a file holds that the model has no place for, and that a cell written again from the model must not
 * lose: the metadata of a rich value (`vm`: a picture in a cell, a linked data type), the runs and the phonetic
 * guides of an inline string, a what-if data table (`<f t="dataTable">`), and the flags of a formula that ask to be
 * computed on every pass (`ca`, `aca`, `bx`). They are read with the cell (`SheetHandler`) and written back with it
 * (`cellXml`), for the cells that were not given another value.
 */
import { escAttr } from '../raw'
import { shiftSqref, type Shift } from './follow'

/** what a cell of a file holds besides its value, format and formula (see the file's comment) */
export interface CellXtra {
  /** the cell as it was read: the value (type, value) all of the below belongs to */
  t: number
  v: unknown
  /** attributes of `<c>` that go with the value: ` vm="1"`, ` ph="1"` */
  c?: string
  /** the content of `<is>` (runs, phonetic guides) with element names without a prefix; only for an inline string */
  is?: string
  /** attributes of `<f>` the model does not have: ` ca="1"`, ` aca="1"`, ` bx="1"` */
  f?: string
  /** the attributes of `<f t="dataTable" …/>`: the cell is a what-if data table, its formula has no text */
  dt?: Record<string, string>
}

/** attributes of `<c>` kept with the value: the metadata record of a rich value, and whether the phonetic guides show */
export const CELL_KEEP = ['vm', 'ph']
/** attributes of `<f>` kept: always calculated (also arrays, and the formula that names a value in a macro sheet) */
export const FORMULA_KEEP = ['ca', 'aca', 'bx']

/** the attributes `names` of `a` as written: ` vm="1"` */
export function attrsOf(a: Record<string, string>, names: string[]): string {
  let out = ''
  for (const n of names) if (a[n] !== undefined) out += ` ${n}="${escAttr(a[n])}"`
  return out
}

/** the extras of the cell, when its value is the one they were read with (a value that was replaced keeps none of what described the old one) */
export function xtraOf(map: Map<number, CellXtra>, key: number, t: number, v: unknown): CellXtra | undefined {
  const x = map.get(key)
  return x && x.t === t && x.v === v ? x : undefined
}

/** the content of `<is>` as the file had it, in the prefix of the sheet it is written to */
export function isXml(raw: string, P: string): string {
  return P ? raw.replace(/<(\/?)(?=[A-Za-z])/g, `<$1${P}`) : raw
}

/**
 * `<f t="dataTable" …/>` of a cell, where the rows / columns that moved since the file was read (`shifts`) put it: the
 * cells of the table (`ref`) and its input cells (`r1`, `r2`) follow them. '' when one of them was deleted (what a
 * table has lost an input cell of is not a table: the cell keeps its value).
 */
export function dataTableXml(dt: Record<string, string>, shifts: Shift[], P: string): string {
  let attrs = ''
  for (const [k, v] of Object.entries(dt)) {
    let value = v
    if (shifts.length && (k === 'ref' || k === 'r1' || k === 'r2')) {
      const moved = shiftSqref(v, shifts)
      if (moved === null) return ''
      value = moved
    }
    attrs += ` ${k}="${escAttr(value)}"`
  }
  return `<${P}f${attrs}/>`
}

/** a piece of the content of `<is>` as the reader meets it, for `SheetHandler`: an element's start tag */
export function openTag(name: string, a: Record<string, string>, self = false): string {
  let attrs = ''
  // (the reader drops the prefix of an attribute: the only one `<t>` has is `xml:space`)
  for (const k in a) attrs += ` ${k === 'space' ? 'xml:space' : k}="${escAttr(a[k])}"`
  return `<${name}${attrs}${self ? '/' : ''}>`
}
