import { describe, expect, it, afterEach } from 'bun:test'
import { dropHighlight, highlightApi, setHighlight } from '../src/react/common/highlight'

/** the globals the CSS Custom Highlight API lives on */
const g = globalThis as unknown as { Highlight?: unknown; CSS?: unknown }

/** a registry standing in for the browser's: names to a Highlight-like value */
function registry(opts: { nameDeleteThrows?: boolean } = {}) {
  const map = new Map<string, unknown>()
  return {
    map,
    get size() {
      return map.size
    },
    set(name: string, value: unknown) {
      map.set(name, value)
      return this
    },
    delete(name: unknown) {
      if (opts.nameDeleteThrows) throw new TypeError("Failed to execute 'delete' on 'HighlightRegistry': parameter 1 is not of type 'Highlight'.")
      return map.delete(String(name))
    },
    keys() {
      return map.keys()
    },
  }
}

/** a `Highlight` constructor that records the ranges it was given */
function highlightCtor() {
  return class {
    ranges: unknown[]
    constructor(...r: unknown[]) {
      this.ranges = r
    }
  }
}

const range = (o: number) => ({ o }) as unknown as Range

afterEach(() => {
  delete g.Highlight
  delete g.CSS
})

describe('highlight API guard', () => {
  it('registers and removes a highlight where the registry takes a name', () => {
    const reg = registry()
    g.Highlight = highlightCtor()
    g.CSS = { highlights: reg }
    setHighlight('de-find', [range(1), range(2)])
    expect(reg.size).toBe(1)
    expect((reg.map.get('de-find') as { ranges: unknown[] }).ranges).toHaveLength(2)
    setHighlight('de-find', []) // nothing to mark removes the name
    expect(reg.size).toBe(0)
    setHighlight('de-find-cur', [range(3)])
    dropHighlight('de-find-cur')
    expect(reg.size).toBe(0)
  })

  it('switches itself off on the early Chromium registry, whose delete takes no name', () => {
    const reg = registry({ nameDeleteThrows: true })
    g.Highlight = highlightCtor()
    g.CSS = { highlights: reg }
    expect(highlightApi()).toBeNull()
    // and a document still opens: every call is a no-op instead of a throw inside a layout effect
    expect(() => setHighlight('de-find', [range(1)])).not.toThrow()
    expect(() => dropHighlight('de-find')).not.toThrow()
    expect(reg.size).toBe(0)
  })

  it('does nothing where the API is missing altogether', () => {
    expect(highlightApi()).toBeNull()
    expect(() => setHighlight('de-find', [range(1)])).not.toThrow()
    expect(() => dropHighlight('de-find')).not.toThrow()
  })

  it('swallows a range the engine refuses', () => {
    const H = class {
      constructor() {
        throw new TypeError('parameter 1 is not of type AbstractRange')
      }
    }
    g.Highlight = H
    g.CSS = { highlights: registry() }
    expect(() => setHighlight('de-find', [range(1)])).not.toThrow()
  })

  it('probes again when the registry is replaced', () => {
    g.Highlight = highlightCtor()
    g.CSS = { highlights: registry({ nameDeleteThrows: true }) }
    expect(highlightApi()).toBeNull()
    const good = registry()
    g.CSS = { highlights: good }
    setHighlight('de-find', [range(1)])
    expect(good.size).toBe(1)
  })
})
