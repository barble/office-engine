/**
 * PlantUML: sequence, class / object, use case, component / deployment, state and activity diagrams, mind maps and
 * work breakdown structures; @startdot hands over to the Graphviz reader. A file may hold several diagrams.
 * https://plantuml.com
 */
import type { TreeNode } from './charts'
import { parseDot } from './dot'
import { GraphBuilder, type GEdge, type Head, type Rendered, type Section, type Shape } from './graph'
import { renderModel, type Model } from './model'
import { SequenceBuilder, type MsgHead, type PKind } from './sequence'
import { color, DiagramError, labelText, withoutTags } from './svg'
import { dict } from '../dict'

/** the diagrams of a file: the text of each @startX … @endX block (the whole text when there is none) */
export function plantUmlBlocks(src: string): { kind: string; lines: string[] }[] {
  const text = src.replace(/^﻿/, '').replace(/\r\n?/g, '\n')
  const out: { kind: string; lines: string[] }[] = []
  const lines = text.split('\n')
  // Read line by line: the pattern `@start(\w+)…[\s\S]*?@end\1` reads on to the end of the text from every
  // @start that no @end closes (20 000 of them took seconds, 200 000 would take minutes). As it did, a block is of
  // the longest beginning of its word that an @end below names (`@startumlx … @enduml` is a block of uml).
  const ends = new Map<string, number[]>()
  for (const [k, l] of lines.entries()) {
    const word = /^[ \t]*@end(\w+)/.exec(l)?.[1]
    if (!word) continue
    const at = ends.get(word)
    if (at) at.push(k)
    else ends.set(word, [k])
  }
  const lengths = [...new Set([...ends.keys()].map((w) => w.length))].sort((a, b) => b - a)
  /** the first of the lines (in order) after line `i` */
  const after = (at: number[] | undefined, i: number): number => {
    if (!at || at[at.length - 1] <= i) return -1
    let lo = 0
    let hi = at.length - 1
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (at[mid] > i) hi = mid
      else lo = mid + 1
    }
    return at[lo]
  }
  for (let i = 0; i + 1 < lines.length; i++) {
    const word = /^[ \t]*@start(\w+)/.exec(lines[i])?.[1]
    if (!word) continue
    for (const len of lengths) {
      if (len > word.length) continue
      const end = after(ends.get(word.slice(0, len)), i)
      if (end < 0) continue
      // (as the text between the two lines splits: an empty line after its last)
      out.push({ kind: word.slice(0, len).toLowerCase(), lines: [...lines.slice(i + 1, end), ''] })
      i = end
      break
    }
  }
  if (!out.length) out.push({ kind: 'uml', lines: text.split('\n') })
  return out
}

export function parsePlantUml(src: string): Model[] {
  const blocks = plantUmlBlocks(src)
  let size = 0
  for (const b of blocks) if (b.kind !== 'dot') for (const l of b.lines) size += l.length + 1
  if (size > MAX_TEXT) throw new DiagramError('The diagram is too large to draw')
  return blocks.map(({ kind, lines }) => parseBlock(kind, lines))
}

export const renderPlantUml = (src: string): Rendered[] => parsePlantUml(src).map(renderModel)

/**
 * How long a PlantUML text, and one line of it, may be. The lines are read with patterns, many of which take the
 * square of a long run of spaces or dashes to say it is not theirs: a megabyte on one line kept the worker for hours.
 */
const MAX_TEXT = 500_000
const MAX_LINE = 4000
const tooLong = (line: string) => new DiagramError(`PlantUML: a line is too long to read (${line.length} characters, ${MAX_LINE} at most): “${line.trim().slice(0, 40)}…”`)
const checked = (lines: string[]): string[] => {
  for (const l of lines) if (l.length > MAX_LINE) throw tooLong(l)
  return lines
}

function parseBlock(kind: string, raw: string[]): Model {
  // (DOT is read character by character, and written on one line as often as not)
  if (kind === 'dot') return { t: 'graph', graph: parseDot(raw.join('\n'))[0] }
  const { lines, title, dir } = clean(checked(preprocess(checked(raw))))
  // kinds PlantUML writes inside @startuml: they would otherwise be read as a description diagram and come out empty or bogus
  const inner =
    lines.find((l) => /^(nwdiag|blockdiag|actdiag|packetdiag|rackdiag|seqdiag)\s*\{/.test(l))?.match(/^\w+/)?.[0] ??
    (lines.some((l) => /^(robust|concise|clock|binary|analog)\s+("|\w+\s+(as|with)\b)/.test(l)) ? 'timing' : '')
  if (kind === 'uml' && inner) throw new DiagramError(`PlantUML “${inner}” diagrams are not supported yet`)
  switch (kind) {
    case 'uml':
      break
    case 'mindmap':
    case 'wbs':
      return { t: 'tree', root: tree(lines, kind === 'wbs'), title }
    default:
      throw new DiagramError(`PlantUML “${kind}” diagrams are not supported yet`)
  }
  switch (umlKind(lines)) {
    case 'activity':
      return { t: 'graph', graph: { ...activity(lines), title } }
    case 'sequence':
      return { t: 'sequence', seq: { ...sequence(lines), title } }
    case 'state':
      return { t: 'graph', graph: { ...state(lines, dir), title } }
    default:
      return { t: 'graph', graph: { ...description(lines, dir), title } }
  }
}

/** a quoted / bracketed text without its delimiters */
const unwrap = (s: string) => s.trim().replace(/^"(.*)"$/s, '$1').replace(/^\((.*)\)$|^\[(.*)\]$|^:(.*):$/s, '$1$2$3')

/**
 * `Guest as g`, `"Guest User" as g`, `g as "Guest User"`, `(Use) as UC`: the quoted / bracketed side is the name; with two plain
 * words the first is the name and the last the alias (as in the official examples). Alone, the text is both.
 */
function nameAlias(rest: string): { id: string; label: string } {
  const m = /^("[^"]*"|\([^)]*\)|\[[^\]]*\]|:[^:]*:|\S+)\s+as\s+(.+)$/.exec(rest.trim())
  if (!m) {
    const v = unwrap(rest)
    return { id: v, label: v }
  }
  const [x, y] = [m[1], m[2].trim()]
  if (y.startsWith('"') && !/^["([:]/.test(x)) return { id: unwrap(x), label: unwrap(y) }
  return { id: unwrap(y), label: unwrap(x) }
}

const esc = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')

/** characters the definitions of a text may put into it, in all */
const MAX_EXPANDED = 2_000_000

/** `!define`, `!$var`, `!undef`, `!if` / `!ifdef` / `!ifndef` / `!else` / `!endif`: expanded in place (other `!` lines are left for `clean`) */
function preprocess(raw: string[]): string[] {
  if (!raw.some((l) => l.trimStart().startsWith('!'))) return raw
  const defs = new Map<string, { params?: string[]; body: string }>()
  const stack: { on: boolean; taken: boolean }[] = []
  const out: string[] = []
  const unq = (v: string) => v.trim().replace(/^(["'])(.*)\1$/, '$2')
  // the names defined, as one pattern: made again after a definition, not for every line
  let names: RegExp | null = null
  const define = (name: string, d: { params?: string[]; body: string }) => {
    defs.set(name, d)
    names = null
  }
  // What the definitions put into the text, in all: a name that stands for a thousand of another, four deep, is a
  // text of 10^12 characters from a few lines.
  let made = 0
  const put = (text: string) => {
    made += text.length
    if (made > MAX_EXPANDED) throw new DiagramError('PlantUML: the text its definitions make is too large to draw')
    return text
  }
  const expand = (t: string): string => {
    for (let pass = 0; pass < 4 && defs.size; pass++) {
      names ??= new RegExp(`(?<![\\w$])(${[...defs.keys()].sort((a, b) => b.length - a.length).map(esc).join('|')})(?![\\w])(\\([^)]*\\))?`, 'g')
      const before = t
      t = t.replace(names, (all, name: string, args?: string) => {
        const d = defs.get(name)!
        if (!d.params) return put(d.body + (args ?? ''))
        if (!args) return all
        const vals = args.slice(1, -1).split(',').map((x) => unq(x))
        return put(d.params.reduce((b, p, k) => b.replace(new RegExp(`(?<![\\w$])${esc(p)}(?!\\w)`, 'g'), () => vals[k] ?? ''), d.body))
      })
      if (t === before) break
    }
    return t
  }
  const truthy = (e: string) => {
    const x = expand(e).trim()
    let m: RegExpExecArray | null
    if ((m = /^(.*?)\s*(==|!=|<=|>=|<|>)\s*(.*)$/.exec(x))) {
      const [a, b] = [unq(m[1]), unq(m[3])]
      const [na, nb] = [Number(a), Number(b)]
      const num = a !== '' && b !== '' && !Number.isNaN(na) && !Number.isNaN(nb)
      switch (m[2]) {
        case '==': return a === b
        case '!=': return a !== b
        case '<': return num && na < nb
        case '>': return num && na > nb
        case '<=': return num && na <= nb
        default: return num && na >= nb
      }
    }
    const v = unq(x).toLowerCase()
    return !!v && v !== '0' && v !== 'false' && v !== '%false()'
  }
  const on = () => stack.every((f) => f.on)
  for (const line of raw) {
    const t = line.trim()
    let m: RegExpExecArray | null
    if (!t.startsWith('!')) {
      if (on()) out.push(expand(line))
      continue
    }
    if ((m = /^!(ifdef|ifndef)\s+(\S+)/i.exec(t))) {
      const c = defs.has(m[2]) === (m[1].toLowerCase() === 'ifdef')
      stack.push({ on: c, taken: c })
    } else if ((m = /^!if\s+(.*)$/i.exec(t))) {
      const c = truthy(m[1])
      stack.push({ on: c, taken: c })
    } else if ((m = /^!elseif\s+(.*)$/i.exec(t)) && stack.length) {
      const f = stack[stack.length - 1]
      f.on = !f.taken && truthy(m[1])
      f.taken ||= f.on
    } else if (/^!else\b/i.test(t) && stack.length) {
      const f = stack[stack.length - 1]
      f.on = !f.taken
      f.taken = true
    } else if (/^!endif\b/i.test(t)) stack.pop()
    else if (!on()) continue
    else if ((m = /^!(\$[\w]+)\s*(\?)?=\s*(.*)$/.exec(t))) {
      if (!m[2] || !defs.has(m[1])) define(m[1], { body: unq(expand(m[3])) })
    } else if ((m = /^!define\s+(\w+)\(([^)]*)\)\s*(.*)$/i.exec(t))) define(m[1], { params: m[2].split(',').map((x) => x.trim()).filter(Boolean), body: m[3] })
    else if ((m = /^!define\s+(\w+)\s*(.*)$/i.exec(t))) define(m[1], { body: m[2] })
    else if ((m = /^!undef\s+(\S+)/i.exec(t))) {
      defs.delete(m[1])
      names = null
    }
    else out.push(line)
  }
  return out
}

const CREOLE_TAG = /^<\/?(?:b|i|u|s|font|color|size|back|code|plain|strike|w|sub|sup)\b/i

/** creole / HTML markup out of a label */
export function pText(s: string): string {
  const text = withoutTags(
    s
      .trim()
      .replace(/^"(.*)"$/s, '$1')
      .replace(/\*\*(.+?)\*\*|\/\/(.+?)\/\/|""(.+?)""|__(.+?)__|~~(.+?)~~|--(.+?)--/g, (...m) => m.slice(1, 7).find((x) => x !== undefined) ?? ''),
    CREOLE_TAG,
  )
  return labelText(text.replace(/<&[\w-]+>/g, '').replace(/\\t/g, '  '))
}

/** comments, skinparams, legends, headers out; the title and the direction */
function clean(raw: string[]): { lines: string[]; title?: string; dir?: 'LR' | 'TB' } {
  const lines: string[] = []
  let title: string | undefined
  let dir: 'LR' | 'TB' | undefined
  let skip: RegExp | null = null
  let titleLines: string[] | null = null
  let inComment = false
  for (let l of raw) {
    if (inComment) {
      const e = l.indexOf("'/")
      if (e < 0) continue
      l = l.slice(e + 2)
      inComment = false
    }
    l = l.replace(/\/'.*?'\//g, '')
    const c = l.indexOf("/'")
    if (c >= 0) {
      l = l.slice(0, c)
      inComment = true
    }
    const t = l.trim()
    if (skip) {
      if (skip.test(t)) skip = null
      continue
    }
    if (titleLines) {
      if (/^end\s*title$/i.test(t)) {
        title = pText(titleLines.join('\n'))
        titleLines = null
      } else titleLines.push(t)
      continue
    }
    if (!t || t.startsWith("'")) continue
    let m: RegExpExecArray | null
    if (/^skinparam\b.*\{$/i.test(t) || /^(legend|header|footer)\b(?!.*:)/i.test(t) && !/^(header|footer)\s+\S/i.test(t)) {
      skip = /^(\}|end\s*legend|endlegend|end\s*header|endheader|end\s*footer|endfooter)$/i
      continue
    }
    if (/^(skinparam|!|hide|show|scale|caption|header|footer|newpage|allowmixing|autoactivate|set\s+namespaceSeparator|page|mainframe|sprite|remove|restore|together|left\s+header|right\s+footer)\b/i.test(t)) continue
    if ((m = /^title\s*:?\s*(.*)$/i.exec(t))) {
      if (m[1]) title = pText(m[1])
      else titleLines = []
      continue
    }
    if (/^left\s+to\s+right\s+direction$/i.test(t)) {
      dir = 'LR'
      continue
    }
    if (/^top\s+to\s+bottom\s+direction$/i.test(t)) {
      dir = 'TB'
      continue
    }
    lines.push(t)
  }
  return { lines, title, dir }
}

function umlKind(lines: string[]): 'activity' | 'sequence' | 'state' | 'description' {
  const has = (re: RegExp) => lines.some((l) => re.test(l))
  // `:Main Admin: as Admin` or `:Admin: --> (Use)` is an actor, not an action (actions run on to a closing `;`)
  const actor = /^:[^:;]+:(?:\s+as\s|\s*[-.=<o*]{1,3}[->|]|\s*$)/
  if (has(/^(start|stop)$/) || has(/^:[\s\S]*[;|<>/\]}]$/) || lines.some((l) => l.startsWith(':') && !actor.test(l)) || has(/^(if\s*\(.*\)\s*then|while\s*\(|repeat\b|fork$|endif$)/)) return 'activity'
  if (has(/\[\*\]/) || has(/^state\s/)) return 'state'
  if (has(/^(participant|autonumber|activate|deactivate|alt|loop|return|ref\s+over)\b/) || has(/^(==.*==|\.\.\.|\|\|\d*\|\|)$/)) return 'sequence'
  if (has(/^(abstract|class|interface|enum|annotation|struct|protocol|object|map|json|usecase|component|node|cloud|package|namespace|folder|frame|rectangle|artifact|storage|card|file|agent|person|hexagon|together)\b/)) return 'description'
  // actor / database / boundary… with plain messages and no shorthand or UML link: a sequence (they also exist in deployment diagrams, but those have the keywords above)
  if (has(/^(actor|database|entity|boundary|control|queue|collections)\b/) && !has(/^[(\[:]|<\|--|--\|>|\*--|\bo--|\.\.>/)) return 'sequence'
  if (has(/\([^)]*\)|\[[^\]*]+\]|<\|--|--\|>|\*--|o--|\.\.>/)) return 'description'
  if (has(/^(actor|database|entity|boundary|control|queue|collections)\b/) || has(/^\S+\s*<?-{1,2}>?>?\s*\S+\s*:/)) return 'sequence'
  return 'description'
}

// ---------------------------------------------------------------- sequence

const KIND: Record<string, PKind> = dict({ participant: 'participant', actor: 'actor', boundary: 'boundary', control: 'control', entity: 'entity', database: 'database', collections: 'collections', queue: 'queue' })

function sequence(lines: string[]) {
  const b = new SequenceBuilder()
  const calls: { from: string; to: string }[] = []
  let noteLines: string[] | null = null
  let note: { pos: 'left' | 'right' | 'over'; who: string[] } | null = null
  let last: { from: string; to: string } | null = null
  const id = (s: string) => {
    const t = s.trim().replace(/^"(.*)"$/, '$1')
    return t
  }
  for (const l of lines) {
    if (noteLines) {
      if (/^end\s*(note|ref|rnote|hnote)$/i.test(l)) {
        if (note && note.who.length) b.push({ t: 'note', pos: note.pos, who: note.who, text: pText(noteLines.join('\n')) })
        noteLines = null
      } else noteLines.push(l)
      continue
    }
    let m: RegExpExecArray | null
    if ((m = /^(?:create\s+)?(participant|actor|boundary|control|entity|database|collections|queue)\s+(.+)$/.exec(l))) {
      let rest = m[2].replace(/\s+order\s+-?\d+/, '').trim()
      const col = /\s+(#\w+)\s*$/.exec(rest)
      if (col) rest = rest.slice(0, col.index).trim()
      rest = rest.replace(/<<[^>]*>>/g, '').trim()
      const { id: pid, label } = nameAlias(rest)
      b.participant(pid, { kind: KIND[m[1].toLowerCase()], label: pText(label), fill: col ? color(col[1].slice(1)) ?? color(col[1]) : undefined })
      continue
    }
    if (/^hide\s+footbox$/i.test(l)) {
      b.s.footer = false
      continue
    }
    if (/^autonumber\b/i.test(l)) {
      b.s.autonumber = !/\bstop\b/i.test(l)
      continue
    }
    if ((m = /^(activate|deactivate|destroy)\s+(\S+)/i.exec(l))) {
      const who = id(m[2])
      if (m[1].toLowerCase() === 'destroy') b.push({ t: 'destroy', who })
      else b.push({ t: 'act', who, on: m[1].toLowerCase() === 'activate' })
      continue
    }
    if ((m = /^return\b\s*(.*)$/i.exec(l))) {
      const c = calls.pop() ?? (last ? { from: last.from, to: last.to } : null)
      if (c) b.push({ t: 'msg', from: c.to, to: c.from, text: pText(m[1]), dashed: true, head: 'filled', deactivate: true })
      continue
    }
    if ((m = /^[rh]?note\s+(left|right|over)(?:\s+of)?\s*([^:]*?)\s*(?:#\w+)?\s*(?::\s*(.*))?$/i.exec(l)) || (m = /^ref\s+over\s+()([^:]+?)\s*(?::\s*(.*))?$/i.exec(l))) {
      const pos = (m[1] || 'over').toLowerCase() as 'left' | 'right' | 'over'
      let who = m[2] ? m[2].split(',').map(id).filter(Boolean) : []
      if (!who.length && last) who = [pos === 'left' ? last.from : last.to]
      if (!who.length && b.s.participants.length) who = [b.s.participants[0].id]
      if (m[3] !== undefined) {
        if (who.length) b.push({ t: 'note', pos, who, text: pText(m[3]) })
      } else {
        noteLines = []
        note = { pos, who }
      }
      continue
    }
    if ((m = /^note\s+across\s*:\s*(.*)$/i.exec(l))) {
      const ps = b.s.participants
      if (ps.length) b.push({ t: 'note', pos: 'over', who: [ps[0].id, ps[ps.length - 1].id], text: pText(m[1]) })
      continue
    }
    if ((m = /^(alt|opt|loop|par|break|critical|group)\b\s*(.*)$/i.exec(l))) {
      const kind = m[1].toLowerCase()
      b.push({ t: 'block', kind: kind === 'group' ? pText(m[2]) || 'group' : kind, label: kind === 'group' ? '' : pText(m[2]) })
      continue
    }
    if ((m = /^else\b\s*(.*)$/i.exec(l))) {
      b.push({ t: 'else', label: pText(m[1]) })
      continue
    }
    if (/^end$/i.test(l)) {
      b.push({ t: 'end' })
      continue
    }
    if (/^(box\b|end\s*box)/i.test(l)) continue
    if ((m = /^==\s*(.*?)\s*==$/.exec(l))) {
      b.push({ t: 'divider', text: pText(m[1]) })
      continue
    }
    if ((m = /^\.\.\.\s*(.*?)\s*(?:\.\.\.)?$/.exec(l))) {
      b.push({ t: 'delay', text: pText(m[1]) })
      continue
    }
    if ((m = /^\|\|(\d*)\|\|$/.exec(l)) || l === '|||') {
      b.push({ t: 'space', h: m?.[1] ? Math.min(400, Number(m[1])) : 20 })
      continue
    }
    const msg = seqMessage(l)
    if (msg) {
      const { from, to, dashed, head, both, act, text } = msg
      b.push({ t: 'msg', from, to, text, dashed, head, both, activate: act === '++', deactivate: act === '--' })
      last = { from, to }
      if (act === '++') calls.push({ from, to })
      if (act === '--' && calls.length) calls.pop()
      if (act === '**') b.participant(to)
      if (act === '!!') b.push({ t: 'destroy', who: to })
    }
  }
  return b.s
}

// In the patterns of this file, a part that may be absent takes the white space before it: `(?:\s*x)?(?:\s*y)?\s*$`,
// not `\s*(x)?\s*(y)?$`. Written the second way, a run of spaces is shared out between the `\s*` in every way there
// is before the line is given up: with five of them, a line of 800 spaces took half a minute.
const ARROW = /^(\[|\]|[\w.$À-￿]+|"[^"]+")?\s*(<<?|[\\/]{1,2})?(-{1,2}|\.{1,2})(?:\[[^\]]*\])?(-?)(>>?|[\\/]{1,2})?(?:\s*([ox]))?(?:\s*(\[|\]|[\w.$À-￿]+|"[^"]+"))?(?:\s*(\+\+|--|\*\*|!!))?(?:\s*:\s*(.*))?\s*$/u

function seqMessage(l: string) {
  // "o->", "x<-": lost / found markers before the arrow
  const m = ARROW.exec(l.replace(/^(\S+)\s*([ox])(?=<|-)/, '$1 '))
  if (!m) return null
  const [, a, left, line, , right, , z, act, text] = m
  if (!left && !right) return null
  if (!a || !z) return null
  const clean = (s: string) => s.replace(/^"(.*)"$/, '$1')
  let from = clean(a)
  let to = clean(z)
  if (from === '[' || from === ']' || to === '[' || to === ']') return null
  const dashed = line === '--' || line.startsWith('.')
  const headOf = (s: string | undefined): MsgHead => (!s ? 'none' : s === '>>' || s === '<<' ? 'open' : s.length && /[\\/]/.test(s) ? 'half' : 'filled')
  let head: MsgHead
  let both = false
  if (left && right) {
    head = headOf(right)
    both = true
  } else if (left) {
    ;[from, to] = [to, from]
    head = headOf(left)
  } else head = headOf(right)
  if (/x\s*$/.test(l.split(':')[0].replace(z, '').trim()) && !left) head = 'cross'
  return { from, to, dashed, head, both, act, text: pText(text ?? '') }
}

// ---------------------------------------------------------------- class, use case, component… (description diagrams)

const ELEMENT: Record<string, Shape> = dict({
  actor: 'actor', person: 'actor', usecase: 'ellipse', component: 'component', node: 'box3d', database: 'cylinder', cloud: 'cloud', folder: 'folder', frame: 'folder',
  package: 'folder', artifact: 'note', file: 'note', storage: 'stadium', queue: 'stadium', stack: 'rect', card: 'rect', rectangle: 'rect', agent: 'rect', label: 'none',
  boundary: 'circle', control: 'circle', entity: 'rect', collections: 'rect', hexagon: 'hexagon', interface: 'rect', circle: 'circle', port: 'point', portin: 'point', portout: 'point',
  action: 'rect', process: 'round', usecase_: 'ellipse', object: 'rect', map: 'rect', json: 'rect', diamond: 'diamond', state: 'round',
})
const CLASSES = new Set(['class', 'abstract', 'abstract class', 'interface', 'enum', 'annotation', 'struct', 'protocol', 'entity', 'exception', 'metaclass', 'stereotype', 'object', 'map', 'json'])

const MARKS: Record<string, Head> = dict({
  '>': 'arrow', '<': 'arrow', '|>': 'triangle', '<|': 'triangle', '^': 'triangle', '*': 'diamond', o: 'odiamond', '#': 'odiamond', x: 'cross', '+': 'ocircle',
  '{': 'many', '}': 'many', '>>': 'open', '<<': 'open', '|o': 'zero-one', 'o|': 'zero-one', '||': 'one', '}o': 'zero-many', 'o{': 'zero-many', '}|': 'one-many', '|{': 'one-many',
})

/**
 * An end of a link. A name may have dashes and dots inside, not at its ends: those are the line's (`A--B` is A and
 * B, not `A-` and B), and a run of dashes is not shared out between two names and the line in every way there is.
 */
const NAME = String.raw`[\w$À-￿](?:[\w.$À-￿-]*[\w$À-￿])?`
const END = String.raw`\[\*\]|\[[^\]]+\]|\([^)]*\)|:[^:]+:|"[^"]+"|\(\)\s*"[^"]+"|\(\)\s*\w(?:[\w.]*\w)?|${NAME}`
const LINK = new RegExp(
  String.raw`^(${END})(?:\s*"([^"]*)")?\s*((?:<\||<<|\}o|\}\||\|o|\|\||[<*o#x+^}])?)([-.=~]+)(?:\[([^\]]*)\])?((?:up|down|left|right|u|d|l|r|le|ri|do)?)([-.=~]*)(?:\[([^\]]*)\])?((?:\|>|>>|o\{|\|\{|o\||\|\||[>*#+^{]|[ox](?=\s|\[|\(|"|:|$))?)(?:\s*"([^"]*)")?\s*(${END})\s*(?::\s*(.*))?$`,
  'u',
)

interface ClassInfo {
  kind: string
  stereo?: string
  sections: string[][]
}

function description(lines: string[], dir?: 'LR' | 'TB') {
  const b = new GraphBuilder(dir ?? 'TB', 'rect')
  const info = new Map<string, ClassInfo>()
  const ns: string[] = []
  const stackKinds: string[] = []
  let body: { id: string; c: ClassInfo } | null = null
  let noteLines: string[] | null = null
  let noteTarget: string | undefined
  let noteId = ''
  let notes = 0
  let anon = 0
  const cur = () => ns[ns.length - 1]
  /** an element written in a link or a declaration: its id (created when new) */
  const element = (raw: string): string => {
    let t = raw.trim()
    let m: RegExpExecArray | null
    if (t === '(*)') return 'start'
    if ((m = /^\[(.+)\]$/.exec(t))) return ensure(m[1], 'component')
    if ((m = /^\((.*)\)$/.exec(t))) return ensure(m[1], 'ellipse')
    if ((m = /^:(.+):$/.exec(t))) return ensure(m[1], 'actor')
    if ((m = /^\(\)\s*"?([^"]+)"?$/.exec(t))) return ensure(m[1], 'circle')
    t = t.replace(/^"(.*)"$/, '$1')
    if (!b.has(t) && !b.isCluster(t)) b.node(t, { label: pText(t) }, cur())
    return t
  }
  const ensure = (name: string, shape: Shape) => {
    const id = name.trim()
    if (!b.has(id) && !b.isCluster(id)) b.node(id, { label: pText(id), shape }, cur())
    return id
  }
  for (const l of lines) {
    if (noteLines) {
      if (/^end\s*note$/i.test(l)) {
        b.node(noteId, { label: pText(noteLines.join('\n')), shape: 'note', style: { fill: '#fff6c8', stroke: '#c9a227' } }, cur())
        if (noteTarget) b.edge({ from: noteTarget, to: noteId, line: 'dashed', head: 'none' })
        noteLines = null
      } else noteLines.push(l)
      continue
    }
    if (body) {
      if (l === '}') {
        body = null
        continue
      }
      if (/^(--|==|\.\.|__)(.*?)(--|==|\.\.|__)?$/.test(l)) body.c.sections.push([])
      else body.c.sections[body.c.sections.length - 1].push(pText(l.replace(/\{(static|abstract|classifier|field|method)\}\s*/g, '')))
      continue
    }
    let m: RegExpExecArray | null
    if (l === '}' || /^end\s*(package|namespace|rectangle|node|folder|frame|together)$/i.test(l)) {
      ns.pop()
      stackKinds.pop()
      continue
    }
    // note
    if ((m = /^note\s+(left|right|top|bottom)(?:\s+of)?\s+(\S+?)(?:\s*#\w+)?(?:\s*:\s*(.*))?\s*$/i.exec(l))) {
      const target = element(m[2])
      const nid = `__note${notes++}`
      if (m[3] !== undefined) {
        b.node(nid, { label: pText(m[3]), shape: 'note', style: { fill: '#fff6c8', stroke: '#c9a227' } }, cur())
        b.edge({ from: target, to: nid, line: 'dashed', head: 'none' })
      } else {
        noteLines = []
        noteTarget = target
        noteId = nid
      }
      continue
    }
    if ((m = /^note\s+"([^"]*)"\s+as\s+(\S+)$/i.exec(l))) {
      b.node(m[2], { label: pText(m[1]), shape: 'note', style: { fill: '#fff6c8', stroke: '#c9a227' } }, cur())
      continue
    }
    if ((m = /^note\s+as\s+(\S+)$/i.exec(l))) {
      noteLines = []
      noteTarget = undefined
      noteId = m[1]
      continue
    }
    // container: package "Name" { / rectangle System {
    if ((m = /^(package|namespace|rectangle|node|folder|frame|cloud|database|component|card|storage|artifact|file|stack|queue|agent|hexagon|together)(?:\s*(?:"([^"]*)"|([^\s{<#]+)))?(?:\s*as\s+(\S+))?(?:\s*(<<[^>]*>>))?(?:\s*(#\S+))?\s*\{$/.exec(l))) {
      const kind = m[1].toLowerCase()
      const label = m[2] ?? m[3] ?? ''
      const cid = m[4] ?? (m[3] || m[2] || `__group${anon++}`)
      const c = b.cluster(cid, kind === 'together' ? '' : pText(label), cur())
      const fill = m[6] ? color(m[6].slice(1)) ?? color(m[6]) : undefined
      if (fill) c.style = { fill }
      if (kind === 'together') c.style = { fill: 'none', stroke: 'none' }
      ns.push(cid)
      stackKinds.push(kind)
      continue
    }
    // class-like declaration
    if ((m = /^(abstract\s+class|abstract|class|interface|enum|annotation|struct|protocol|entity|exception|metaclass|stereotype|object|map|json)\s+("[^"]+"|[^\s{<#"]+)(?:\s+as\s+("[^"]+"|[^\s{<#]+))?(?:\s*<([^>]+)>)?(?:\s*(<<.+?>>))?(?:\s*(#\S+))?(?:\s*(\{))?(?:\s*(\}))?\s*$/.exec(l)) && CLASSES.has(m[1].toLowerCase().replace(/\s+/, ' '))) {
      const kind = m[1].toLowerCase().replace(/\s+/, ' ')
      const { id: cid, label } = nameAlias(m[3] ? `${m[2]} as ${m[3]}` : m[2])
      const generic = m[4] ? `<${m[4]}>` : ''
      b.node(cid, { label: pText(label) + generic, shape: 'rect' }, cur())
      const c: ClassInfo = info.get(cid) ?? { kind, sections: [[], []] }
      c.kind = kind
      if (m[5]) c.stereo = m[5].replace(/^<<|>>$/g, '').trim()
      const fill = m[6] ? color(m[6].slice(1)) ?? color(m[6]) : undefined
      if (fill) b.node(cid).style = { fill }
      info.set(cid, c)
      if (m[7] && !m[8]) {
        c.sections = [[]]
        body = { id: cid, c }
      }
      continue
    }
    // element declaration
    if ((m = /^(actor\/?|usecase\/?|component|node|database|cloud|folder|frame|package|artifact|file|storage|queue|stack|card|rectangle|agent|label|boundary|control|entity|collections|hexagon|interface|circle|person|port|portin|portout|action|process|diamond)\s+(.+)$/.exec(l))) {
      const kind = m[1].toLowerCase().replace('/', '')
      let rest = m[2].trim()
      const col = /\s+(#[\w]+)\s*$/.exec(rest)
      if (col) rest = rest.slice(0, col.index).trim()
      const stereo = /\s*<<(.+?)>>\s*$/.exec(rest)
      if (stereo) rest = rest.slice(0, stereo.index).trim()
      const { id, label } = nameAlias(rest)
      const shape = kind === 'usecase' ? 'ellipse' : kind === 'actor' ? 'actor' : (ELEMENT[kind] ?? 'rect')
      const n = b.node(id, { label: pText(label) + (stereo ? `\n«${stereo[1]}»` : ''), shape }, cur())
      const fill = col ? color(col[1].slice(1)) ?? color(col[1]) : undefined
      if (fill) n.style = { ...n.style, fill }
      continue
    }
    // shorthand elements alone on a line
    if ((m = /^(\[[^\]]+\]|\([^)]+\)|:[^:]+:)(?:\s+as\s+(\S+))?$/.exec(l))) {
      const id = element(m[1])
      if (m[2]) {
        const n = b.get(id)!
        b.node(unwrap(m[2]), { label: n.label, shape: n.shape }, cur())
        b.g.nodes.splice(b.g.nodes.indexOf(n), 1)
      }
      continue
    }
    if ((m = LINK.exec(l))) {
      const [, ra, la, lm, l1, , dirWord, l2, , rm, lb, rz, label] = m
      let a = element(ra)
      let z = element(rz)
      const line = l1 + l2
      let tail = lm ? MARKS[lm] ?? 'none' : 'none'
      let head = rm ? MARKS[rm] ?? 'none' : 'none'
      let tl = la
      let hl = lb
      // "up" / "left": laid out the other way round
      if (/^(up|u|left|l|le)$/i.test(dirWord)) {
        ;[a, z] = [z, a]
        ;[tail, head] = [head, tail]
        ;[tl, hl] = [hl, tl]
      }
      const e: GEdge = { from: a, to: z, head, tail, line: line.includes('.') ? 'dashed' : line.includes('=') ? 'thick' : line.includes('~') ? 'dotted' : 'solid' }
      if (label) e.label = pText(label.replace(/\s*[<>]\s*$|^\s*[<>]\s*/g, ''))
      if (tl) e.tailLabel = tl
      if (hl) e.headLabel = hl
      b.edge(e)
      continue
    }
    // Class : member
    if ((m = /^([\w.$]+)\s*:\s*(.+)$/.exec(l)) && (info.has(m[1]) || b.has(m[1]))) {
      const c = info.get(m[1]) ?? { kind: 'class', sections: [[], []] }
      info.set(m[1], c)
      const mem = pText(m[2])
      if (mem.includes('(') && c.sections.length > 1) c.sections[1].push(mem)
      else c.sections[0].push(mem)
      continue
    }
  }
  // start / end of old-style activity links
  const start = b.get('start')
  if (start && start.label === 'start' && b.g.edges.some((e) => e.from === 'start' || e.to === 'start')) {
    start.shape = 'start'
    start.label = ''
    const ins = b.g.edges.filter((e) => e.to === 'start')
    if (ins.length) {
      b.node('__end', { shape: 'end', label: '' })
      for (const e of ins) e.to = '__end'
    }
  }
  for (const n of b.g.nodes) {
    const c = info.get(n.id)
    if (!c) continue
    const header: string[][] = []
    const stereo = c.stereo ?? (c.kind === 'interface' ? 'interface' : c.kind === 'enum' ? 'enumeration' : c.kind === 'annotation' ? 'annotation' : c.kind === 'abstract' || c.kind === 'abstract class' ? 'abstract' : undefined)
    if (stereo) header.push([`«${stereo}»`])
    header.push([n.label])
    const sections: Section[] = [{ rows: header, bold: true, center: true, italic: c.kind.startsWith('abstract') }]
    for (const s of c.sections) sections.push({ rows: s.map((x) => [x]) })
    n.sections = sections
  }
  return b.g
}

// ---------------------------------------------------------------- state

function state(lines: string[], dir?: 'LR' | 'TB') {
  const b = new GraphBuilder(dir ?? 'TB', 'round')
  const scope: string[] = []
  const desc = new Map<string, string[]>()
  let notes = 0
  let noteLines: string[] | null = null
  let noteFor: string | undefined
  const cur = () => scope[scope.length - 1]
  const st = (raw: string, asTarget: boolean): string => {
    const id = raw.trim().replace(/^"(.*)"$/, '$1')
    if (id === '[*]') {
      const sid = `${cur() ?? ''}__${asTarget ? 'end' : 'start'}`
      b.node(sid, { label: '', shape: asTarget ? 'end' : 'start' }, cur())
      return sid
    }
    if (!b.isCluster(id) && !b.has(id)) b.node(id, { label: id }, cur())
    return id
  }
  for (const l of lines) {
    if (noteLines) {
      if (/^end\s*note$/i.test(l)) {
        const nid = `__note${notes++}`
        b.node(nid, { label: pText(noteLines.join('\n')), shape: 'note', style: { fill: '#fff6c8', stroke: '#c9a227' } }, cur())
        if (noteFor) b.edge({ from: noteFor, to: nid, line: 'dashed', head: 'none' })
        noteLines = null
      } else noteLines.push(l)
      continue
    }
    if (l === '--' || l === '||') continue
    let m: RegExpExecArray | null
    if ((m = /^state\s+("[^"]+"|[^\s{<#"]+)(?:\s+as\s+("[^"]+"|[^\s{<#]+))?(?:\s*(<<(\w+)>>))?(?:\s*(#\S+))?(?:\s*(\{))?\s*$/i.exec(l))) {
      const { id, label } = nameAlias(m[2] ? `${m[1]} as ${m[2]}` : m[1])
      const kind = m[4]?.toLowerCase()
      if (m[6]) {
        b.cluster(id, pText(label), cur())
        scope.push(id)
        continue
      }
      const shape: Shape | undefined =
        kind === 'fork' || kind === 'join' ? 'bar' : kind === 'choice' ? 'diamond' : kind === 'start' || kind === 'entrypoint' ? 'start' : kind === 'end' || kind === 'exitpoint' ? 'end' : undefined
      b.node(id, { label: shape ? '' : pText(label), shape }, cur())
      const fill = m[5] ? color(m[5].slice(1)) ?? color(m[5]) : undefined
      if (fill) b.node(id).style = { fill }
      continue
    }
    if (l === '}') {
      scope.pop()
      continue
    }
    if ((m = /^note\s+(left|right|top|bottom)\s+of\s+(\S+)\s*(?::\s*(.*))?$/i.exec(l))) {
      if (m[3] !== undefined) {
        const nid = `__note${notes++}`
        b.node(nid, { label: pText(m[3]), shape: 'note', style: { fill: '#fff6c8', stroke: '#c9a227' } }, cur())
        b.edge({ from: st(m[2], false), to: nid, line: 'dashed', head: 'none' })
      } else {
        noteLines = []
        noteFor = st(m[2], false)
      }
      continue
    }
    // (the name before the line does not end with a dot: the dots are the line's, `A..>B` is A and B)
    if ((m = /^(\[\*\]|"[^"]+"|[\w$À-￿](?:[\w.$À-￿]*[\w$À-￿])?)\s*(-+|\.+)(?:\[[^\]]*\])?((?:up|down|left|right|u|d|l|r)?)(-*|\.*)(?:\[[^\]]*\])?>\s*(\[\*\]|"[^"]+"|[\w.$À-￿]+)\s*(?::\s*(.*))?$/u.exec(l))) {
      let a = st(m[1], false)
      let z = st(m[5], true)
      let rev = false
      if (/^(up|u|left|l)$/i.test(m[3])) {
        ;[a, z] = [z, a]
        rev = true
      }
      b.edge({ from: a, to: z, head: rev ? 'none' : 'arrow', tail: rev ? 'arrow' : 'none', line: m[2].includes('.') ? 'dashed' : 'solid', label: m[6] ? pText(m[6]) : undefined })
      continue
    }
    if ((m = /^([\w.$À-￿]+)\s*:\s*(.+)$/u.exec(l))) {
      st(m[1], false)
      desc.set(m[1], [...(desc.get(m[1]) ?? []), pText(m[2])])
    }
  }
  for (const n of b.g.nodes) {
    const d = desc.get(n.id)
    if (d && n.shape === 'round') n.sections = [{ rows: [[n.label]], bold: true, center: true }, { rows: d.map((x) => [x]) }]
  }
  return b.g
}

// ---------------------------------------------------------------- activity (new syntax)

interface Exit {
  from: string
  label?: string
}

function activity(raw: string[]) {
  const b = new GraphBuilder('TB', 'round')
  // join multi-line actions ":…;"
  const lines: string[] = []
  for (let k = 0; k < raw.length; k++) {
    let l = raw[k]
    if (/^:/.test(l) && !/[;|<>/\]}]$/.test(l)) {
      // (the end is looked for in the line added, not in all the text so far again)
      for (let end = false; !end && k + 1 < raw.length; end = /[;|<>/\]}]$/.test(raw[k])) {
        l += '\n' + raw[++k]
        if (l.length > MAX_LINE) throw tooLong(l)
      }
    }
    lines.push(l)
  }
  let i = 0
  let n = 0
  const scope: string[] = []
  let lane: string | undefined
  let lastNode: string | undefined
  const here = () => scope[scope.length - 1] ?? lane
  const node = (shape: Shape, label = '') => {
    const id = `a${n++}`
    b.node(id, { shape, label }, here())
    lastNode = id
    return id
  }
  let pendingLabel: string | undefined
  const link = (exits: Exit[], to: string) => {
    for (const e of exits) b.edge({ from: e.from, to, head: 'arrow', label: e.label })
  }
  const cond = (s: string) => pText(s.replace(/^\((.*)\)$/, '$1'))
  /** statements until a line matching `stop` (left unread); returns the open ends */
  const block = (start: Exit[], stop: RegExp): Exit[] => {
    let cur = start
    const put = (id: string) => {
      if (pendingLabel !== undefined) cur = cur.map((e) => ({ ...e, label: e.label ?? pendingLabel }))
      pendingLabel = undefined
      link(cur, id)
    }
    while (i < lines.length) {
      const l = lines[i]
      if (stop.test(l)) return cur
      i++
      let m: RegExpExecArray | null
      if (/^start$/i.test(l)) {
        const id = node('start')
        put(id)
        cur = [{ from: id }]
      } else if (/^(stop|end)$/i.test(l)) {
        const id = node('end')
        put(id)
        cur = []
      } else if (/^(kill|detach|break)$/i.test(l)) cur = []
      else if ((m = /^:([\s\S]*?)[;|<>/\]}]$/.exec(l))) {
        const id = node('round', pText(m[1]))
        put(id)
        cur = [{ from: id }]
      } else if ((m = /^->\s*(.*?);?$/.exec(l))) pendingLabel = pText(m[1]) || undefined
      else if ((m = /^if\s*(\(.*?\))\s*(?:then\s*(?:\((.*)\))?)?\s*$/i.exec(l)) || (m = /^if\s*(\(.*\))\s*(?:is\s*\((.*)\))?\s*then\s*$/i.exec(l))) {
        let d = node('diamond', cond(m[1]))
        put(d)
        let out: Exit[] = block([{ from: d, label: m[2] ? pText(m[2]) : undefined }], /^(elseif|else\s*if|else|endif|end\s*if)\b/i)
        let open = true
        while (i < lines.length) {
          const t = lines[i++]
          let e: RegExpExecArray | null
          if ((e = /^(?:elseif|else\s*if)\s*(\(.*?\))\s*(?:then\s*(?:\((.*)\))?)?$/i.exec(t))) {
            const d2 = node('diamond', cond(e[1]))
            b.edge({ from: d, to: d2, head: 'arrow' })
            d = d2
            out = out.concat(block([{ from: d2, label: e[2] ? pText(e[2]) : undefined }], /^(elseif|else\s*if|else|endif|end\s*if)\b/i))
          } else if ((e = /^else\s*(?:\((.*)\))?$/i.exec(t))) {
            out = out.concat(block([{ from: d, label: e[1] ? pText(e[1]) : undefined }], /^(endif|end\s*if)\b/i))
            open = false
          } else break
        }
        if (open) out.push({ from: d })
        cur = out
      } else if ((m = /^switch\s*(\(.*\))$/i.exec(l))) {
        const d = node('diamond', cond(m[1]))
        put(d)
        let out: Exit[] = []
        while (i < lines.length) {
          const t = lines[i++]
          const e = /^case\s*(\(.*\))$/i.exec(t)
          if (!e) break
          out = out.concat(block([{ from: d, label: cond(e[1]) }], /^(case\s*\(|endswitch)/i))
        }
        cur = out
      } else if ((m = /^while\s*(\(.*?\))\s*(?:is\s*\((.*)\))?$/i.exec(l))) {
        const w = node('diamond', cond(m[1]))
        put(w)
        const body = block([{ from: w, label: m[2] ? pText(m[2]) : undefined }], /^(endwhile|end\s*while)\b/i)
        link(body, w)
        const e = /^(?:endwhile|end\s*while)\s*(?:\((.*)\))?$/i.exec(lines[i++] ?? '')
        cur = [{ from: w, label: e?.[1] ? pText(e[1]) : undefined }]
      } else if ((m = /^repeat\s*(?::([\s\S]*?)[;|<>/\]}])?$/i.exec(l)) && !/^repeat\s*while/i.test(l)) {
        const r = m[1] !== undefined ? node('round', pText(m[1])) : node('diamond', '')
        put(r)
        const body = block([{ from: r }], /^(repeat\s*while|backward)/i)
        let back: string | undefined
        let bm: RegExpExecArray | null
        if ((bm = /^backward\s*:([\s\S]*?)[;|<>/\]}]$/i.exec(lines[i] ?? ''))) {
          back = node('round', pText(bm[1]))
          i++
        }
        const e = /^repeat\s*while(?:\s*(\(.*?\)))?(?:\s*is\s*\((.*?)\))?(?:\s*not\s*\((.*?)\))?\s*$/i.exec(lines[i++] ?? '')
        const d = node('diamond', e?.[1] ? cond(e[1]) : '')
        link(body, d)
        if (back) {
          b.edge({ from: d, to: back, head: 'arrow', label: e?.[2] ? pText(e[2]) : undefined })
          b.edge({ from: back, to: r, head: 'arrow' })
        } else b.edge({ from: d, to: r, head: 'arrow', label: e?.[2] ? pText(e[2]) : undefined })
        cur = [{ from: d, label: e?.[3] ? pText(e[3]) : undefined }]
      } else if (/^(fork|split)$/i.test(l)) {
        const fork = /^fork$/i.test(l)
        let f: string | undefined
        let starts = cur
        if (fork) {
          f = node('bar')
          put(f)
          starts = [{ from: f }]
        } else if (pendingLabel !== undefined) pendingLabel = undefined
        let out: Exit[] = []
        for (;;) {
          out = out.concat(block(starts, /^(fork\s+again|split\s+again|end\s*fork|end\s*merge|end\s*split)\b/i))
          const t = lines[i++] ?? ''
          if (!/again/i.test(t)) break
        }
        if (fork) {
          const j = node('bar')
          link(out, j)
          cur = [{ from: j }]
        } else cur = out
      } else if ((m = /^(?:partition|group|package|rectangle|card)\s+(?:"([^"]*)"|(\S[^{]*?))(?:\s*#\S+)?\s*\{?$/i.exec(l))) {
        const name = (m[1] ?? m[2]).trim()
        const cid = `__p${n++}`
        b.cluster(cid, pText(name), here())
        scope.push(cid)
      } else if (l === '}' || /^end\s*group$/i.test(l)) scope.pop()
      else if ((m = /^(floating\s+)?[rh]?note\s+(?:left|right|top|bottom)\b(?:\s*#\w+)?(?:\s*:\s*(.*))?\s*$/i.exec(l))) {
        let text = m[2]
        if (text === undefined) {
          const buf: string[] = []
          while (i < lines.length && !/^end\s*note$/i.test(lines[i])) buf.push(lines[i++])
          i++
          text = buf.join('\n')
        }
        const id = `a${n++}`
        b.node(id, { shape: 'note', label: pText(text), style: { fill: '#fff6c8', stroke: '#c9a227' } }, here())
        if (!m[1] && lastNode) b.edge({ from: lastNode, to: id, line: 'dashed', head: 'none' })
      } else if ((m = /^\|(?:#\w+\|)?([^|]+)\|$/.exec(l))) {
        // a swimlane: the nodes after it are its members
        lane = `__lane:${m[1].trim()}`
        b.cluster(lane, pText(m[1]))
      }
      // arrow styles, labels we do not draw
    }
    return cur
  }
  block([], /^\u0000$/)
  return b.g
}

// ---------------------------------------------------------------- mind map / WBS

function tree(lines: string[], wbs: boolean): TreeNode {
  const stack: { depth: number; n: TreeNode }[] = []
  let root: TreeNode | undefined
  for (let k = 0; k < lines.length; k++) {
    const l = lines[k]
    const m = /^([*+\-#]+)(_)?\s*(?:\[#[\w]+\])?\s*(.*)$/.exec(l)
    if (!m) continue
    let text = m[3]
    // ":multi\nline;" nodes
    if (text.startsWith(':')) {
      text = text.slice(1)
      for (let end = /;\s*$/.test(text); !end && k + 1 < lines.length; end = /;\s*$/.test(lines[k])) {
        text += '\n' + lines[++k]
        if (text.length > MAX_LINE) throw tooLong(text)
      }
      text = text.replace(/;\s*$/, '')
    }
    const depth = m[1].length
    const side = m[1][0] === '-' ? 'left' : 'right'
    const node: TreeNode = { label: pText(text), shape: m[2] ? 'none' : undefined, side: wbs ? undefined : side, children: [] }
    if (!root) {
      root = node
      stack.push({ depth, n: node })
      continue
    }
    while (stack.length > 1 && stack[stack.length - 1].depth >= depth) stack.pop()
    stack[stack.length - 1].n.children.push(node)
    stack.push({ depth, n: node })
  }
  if (!root) throw new DiagramError('The mind map is empty')
  // only the root's children choose a side
  const clear = (n: TreeNode, top: boolean) => n.children.forEach((c) => (top ? clear(c, false) : ((c.side = undefined), clear(c, false))))
  clear(root, true)
  return root
}
