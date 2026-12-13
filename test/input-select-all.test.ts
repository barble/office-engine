import { afterEach, beforeEach, expect, test } from 'bun:test'
import { RichInput } from '../src/react/edit/input'

// A select-all holds the whole document while the DOM range covers only the pages drawn. Pages cut again under it (the
// layout going on after a long paste) replace the nodes of that range, and the browser leaves it collapsed somewhere in
// the text. That is not the reader's doing: the view says it was rebuilt (`repair`) and the select-all is drawn again.
// It was dropped as if the reader had put a caret there, and Bold right after it went to that caret alone. A press in
// the text, or a key left to the browser, before the rebuild is the reader's; so is a caret that comes with no rebuild.

type Fn = (e?: unknown) => void
type Sel = { a: { pa: string; o: number }; f: { pa: string; o: number } }
const g = globalThis as Record<string, unknown>
const saved: Record<string, unknown> = {}
let frames: Fn[] = []
let selChange: Fn | null = null

beforeEach(() => {
  for (const k of ['document', 'requestAnimationFrame', 'cancelAnimationFrame']) saved[k] = g[k]
  frames = []
  selChange = null
  g.document = {
    addEventListener: (type: string, fn: Fn) => type === 'selectionchange' && (selChange = fn),
    removeEventListener: (type: string, fn: Fn) => type === 'selectionchange' && selChange === fn && (selChange = null),
  }
  g.requestAnimationFrame = (fn: Fn) => frames.push(fn)
  g.cancelAnimationFrame = (id: number) => void (frames[id - 1] = () => {})
})
afterEach(() => {
  for (const k of Object.keys(saved)) g[k] = saved[k]
})

const ALL: Sel = { a: { pa: '0', o: 0 }, f: { pa: '150', o: 8 } }
const at = (pa: string, o = 0): Sel => ({ a: { pa, o }, f: { pa, o } })
const key = (k: string, ctrlKey = false) => {
  const e = { key: k, ctrlKey, metaKey: false, altKey: false, shiftKey: false, isComposing: false, defaultPrevented: false, preventDefault: () => void (e.defaultPrevented = true) }
  return e
}

/** an input in a root that has the focus, its DOM selection read from `dom` (what restore puts there) */
function setup() {
  const on: Record<string, Fn> = {}
  const root = {
    addEventListener: (type: string, fn: Fn) => (on[type] = fn),
    removeEventListener() {},
    contains: (n: unknown) => n === root,
    querySelectorAll: () => [],
  } as Record<string, unknown>
  const where = { activeElement: root as unknown }
  root.getRootNode = () => where
  root.ownerDocument = { activeElement: root, getSelection: () => null }
  const told: (Sel | null)[] = []
  const input = new RichInput({ all: () => ALL, para: () => ({ runs: [] }), toggle() {}, onSelection: (s: Sel | null) => told.push(s) } as never)
  input.attach(root as unknown as HTMLElement)
  let dom: Sel | null = null
  let drawn = 0
  input.readSel = () => dom
  input.restore = (s: Sel | null) => {
    dom = s
    drawn++
    return true
  }
  const selectAll = () => on.keydown(key('a', true))
  /** the DOM selection becomes `s`, as the browser leaves it or the reader puts it */
  const left = (s: Sel | null) => void (dom = s)
  /** the selectionchange that follows, read a frame later */
  const read = () => {
    selChange!()
    for (const f of frames.splice(0)) f()
  }
  return { input, on, told, selectAll, left, read, where, shown: () => dom, drawn: () => drawn }
}

test('a select-all the rebuilt pages left collapsed in the text is drawn again and stays the whole document', () => {
  const t = setup()
  t.selectAll()
  expect(t.input.selectingAll).toBe(true)
  const before = t.drawn()
  t.left(at('103'))
  expect(t.input.repair()).toBe(true)
  expect(t.drawn()).toBe(before + 1)
  expect(t.shown()).toEqual(ALL)
  t.read()
  expect(t.input.selectingAll).toBe(true)
  expect(t.told.at(-1)).toEqual(ALL)
  // drawn once: a rebuild that finds it shown leaves it alone
  expect(t.input.repair()).toBe(false)
  expect(t.drawn()).toBe(before + 1)
})

test('Ctrl held, then Ctrl+B, between the select-all and the rebuild: no caret moved, the select-all is drawn again', () => {
  const t = setup()
  t.selectAll()
  t.on.keydown(key('Control', true))
  t.on.keydown(key('b', true))
  t.left(at('103'))
  expect(t.input.repair()).toBe(true)
  t.read()
  expect(t.input.selectingAll).toBe(true)
  expect(t.told.at(-1)).toEqual(ALL)
})

for (const [what, act] of [
  ['a press in the text', (t: ReturnType<typeof setup>) => t.on.mousedown()],
  ['a touch in the text', (t: ReturnType<typeof setup>) => t.on.pointerdown()],
  ['an arrow key', (t: ReturnType<typeof setup>) => t.on.keydown(key('ArrowLeft'))],
  ['Ctrl+Home', (t: ReturnType<typeof setup>) => t.on.keydown(key('Home', true))],
  ['Ctrl+E (a Mac moves the caret with it: a key the editor leaves to the browser)', (t: ReturnType<typeof setup>) => t.on.keydown(key('e', true))],
] as const) {
  test(`after ${what}, a caret where the select-all was is the reader's: a rebuild leaves it there, the select-all is gone`, () => {
    const t = setup()
    t.selectAll()
    act(t)
    t.left(at('103', 2))
    expect(t.input.repair()).toBe(false)
    expect(t.shown()).toEqual(at('103', 2))
    t.read()
    expect(t.input.selectingAll).toBe(false)
    expect(t.told.at(-1)).toEqual(at('103', 2))
  })
}

test('a caret that comes with no rebuild and no key (a virtual keyboard, a screen reader) takes the place of the select-all', () => {
  const t = setup()
  t.selectAll()
  t.left(at('103', 2))
  t.read()
  expect(t.input.selectingAll).toBe(false)
  expect(t.told.at(-1)).toEqual(at('103', 2))
})

test('a range made without a key or a press (the handles of a touch selection) is the reader’s too', () => {
  const t = setup()
  t.selectAll()
  const range: Sel = { a: { pa: '103', o: 0 }, f: { pa: '110', o: 4 } }
  t.left(range)
  t.read()
  expect(t.input.selectingAll).toBe(false)
  expect(t.told.at(-1)).toEqual(range)
})

test('with the focus out of the text (a toolbar field), a rebuild does not draw the select-all again: it would take the focus', () => {
  const t = setup()
  t.selectAll()
  const before = t.drawn()
  t.where.activeElement = {}
  t.left(at('103'))
  expect(t.input.repair()).toBe(false)
  expect(t.drawn()).toBe(before)
})
