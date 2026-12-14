import { describe, expect, test } from 'bun:test'
import { DocumentClient } from '../src/core/worker/client'
import { CollabHub } from '../src/collab/hub'
import { startCollab, type Collab } from '../src/collab'
import { MemoryTransport } from '../src/collab/transport'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { openSource } from '../src/core/source'
import { PptxPresentation } from '../src/core/pptx/parser'
import { PptxCollabWorker, pptxDigest } from '../src/collab/pptx-worker'
import type { POp } from '../src/collab/pptx-ops'
import type { SlideModel } from '../src/core/pptx/types'

const S = (n: string) => `${import.meta.dir}/../playground/public/samples/${n}`
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

async function open(hub: CollabHub, name: string, lat = 0) {
  const client = await DocumentClient.open(Bun.file(S('sample.pptx')) as unknown as Blob, { worker: false })
  const collab = startCollab(client, { transport: new MemoryTransport(hub, () => lat), room: 'p', user: { name } })
  return { client, collab }
}

async function settle(cs: Collab[]) {
  for (let i = 0; i < 300; i++) {
    await sleep(10)
    await Promise.all(cs.map((c) => c.session.idle()))
    if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

async function presOf(client: DocumentClient) {
  const pkg = new OpcPackage(await ZipArchive.open(await openSource(await client.call('save'))))
  return PptxPresentation.open(pkg, (await pkg.mainPart()).path)
}
const digestOf = async (client: DocumentClient) => pptxDigest(await presOf(client))

/** shapes of slide `i` as `id:x:y` */
async function shapes(client: DocumentClient, i = 0) {
  const m: SlideModel = await client.call('pptx.slide', i)
  return m.els.filter((e) => e.top !== undefined).map((e) => ({ top: e.top!, x: Math.round(e.box.x), y: Math.round(e.box.y), e }))
}

const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))

describe('collab pptx: shape ids chosen at creation', () => {
  test('two people inserting at once get different shapes, and "move my new shape" moves their own', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 5)
    const b = await open(hub, 'B', 5)
    await settle([a.collab, b.collab])
    const pa = a.client.call('pptx.shapes', 0, [{ op: 'insert', kind: 'rect', box: { x: 10, y: 10, w: 50, h: 50 } }])
    const pb = b.client.call('pptx.shapes', 0, [{ op: 'insert', kind: 'rect', box: { x: 500, y: 300, w: 60, h: 60 } }])
    const idA = ((await pa) as SlideModel).els.at(-1)!.top!
    const idB = ((await pb) as SlideModel).els.at(-1)!.top!
    expect(idA).not.toBe(idB)
    // 31 bits at most: tools that read the id as a signed 32-bit integer
    expect(idA).toBeLessThanOrEqual(0x7fffffff)
    await b.client.call('pptx.shapes', 0, [{ op: 'xfrm', top: idB, box: { x: 700, y: 400, w: 60, h: 60 } }])
    await settle([a.collab, b.collab])
    for (const c of [a, b]) {
      const sh = await shapes(c.client)
      expect(sh.find((s) => s.top === idB)).toMatchObject({ x: 700, y: 400 })
      expect(sh.find((s) => s.top === idA)).toMatchObject({ x: 10, y: 10 })
    }
    expect(await digestOf(a.client)).toBe(await digestOf(b.client))
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  })

  test('a duplicate carries its id too, and an insert without one (an old log) counts up as before', async () => {
    const pkg = new OpcPackage(await ZipArchive.open(await openSource(Bun.file(S('sample.pptx')) as unknown as Blob)))
    const w = new PptxCollabWorker(await PptxPresentation.open(pkg, (await pkg.mainPart()).path))
    const before = await w.apply({ t: 'shapes', id: '1.1.a', slide: pkgSlide(w), ops: [{ op: 'insert', kind: 'rect', box: { x: 1, y: 1, w: 5, h: 5 } }] })
    const old = before.res.model!.els.at(-1)!.top!
    expect(old).toBeLessThan(1000)
    const top = before.res.model!.els[0].top!
    const dup = await w.apply({ t: 'shapes', id: '1.2.a', slide: pkgSlide(w), ops: [{ op: 'duplicate', top, id: 1234567 } as never] })
    expect(dup.res.model!.els.some((e) => e.top === 1234567)).toBe(true)
    // an id already taken on the slide falls back to counting up (the same on every replica)
    const taken = await w.apply({ t: 'shapes', id: '1.3.a', slide: pkgSlide(w), ops: [{ op: 'insert', kind: 'rect', id: 1234567, box: { x: 1, y: 1, w: 5, h: 5 } } as never] })
    const tops = taken.res.model!.els.map((e) => e.top)
    expect(new Set(tops).size).toBe(tops.length)
  })
})

function pkgSlide(w: PptxCollabWorker): string {
  return (w as unknown as { pres: PptxPresentation }).pres.meta.slides[0].path
}

describe('collab pptx: shared undo only touches what the operation changed', () => {
  test("undoing my move does not take back a collaborator's text edit in another shape", async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A')
    const b = await open(hub, 'B')
    await settle([a.collab, b.collab])
    const m: SlideModel = await a.client.call('pptx.slide', 0)
    const els = m.els.filter((e) => e.top !== undefined)
    const e1 = els[0]
    const e2 = els.find((e) => e.t === 'shape' && e.sid !== undefined && e.text && e.top !== e1.top) as (typeof els)[number] & { sid: number }
    await a.client.call('pptx.shapes', 0, [{ op: 'xfrm', top: e1.top!, box: { ...e1.box, x: e1.box.x + 100 } }])
    await sleep(50)
    const mb: SlideModel = await b.client.call('pptx.slide', 0)
    const t = (mb.els.find((e) => e.top === e2.top) as { text: { paras: { k?: number; runs: { text?: string; src?: [number, number] }[] }[] } }).text
    const paras = t.paras.map((p, k) => ({ k: p.k ?? k, runs: p.runs.map((r) => ({ text: (r.text ?? '') + ' BOBEDIT', src: r.src })) }))
    await b.client.call('pptx.setText', 0, e2.sid, paras)
    await sleep(50)
    await a.client.call('pptx.undo', false)
    await settle([a.collab, b.collab])
    for (const c of [a, b]) {
      const sh = await shapes(c.client)
      expect(sh.find((s) => s.top === e1.top)!.x).toBe(Math.round(e1.box.x))
      expect(JSON.stringify(sh.find((s) => s.top === e2.top)!.e)).toContain('BOBEDIT')
    }
    expect(await digestOf(a.client)).toBe(await digestOf(b.client))
    // and redo puts my move back, still without touching the text
    await a.client.call('pptx.undo', true)
    await settle([a.collab, b.collab])
    for (const c of [a, b]) {
      const sh = await shapes(c.client)
      expect(sh.find((s) => s.top === e1.top)!.x).toBe(Math.round(e1.box.x + 100))
      expect(JSON.stringify(sh.find((s) => s.top === e2.top)!.e)).toContain('BOBEDIT')
    }
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  })

  test('a shape someone else changed since is left as they left it; the rest of the step is undone', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A')
    const b = await open(hub, 'B')
    await settle([a.collab, b.collab])
    const m: SlideModel = await a.client.call('pptx.slide', 0)
    const [e1, e2] = m.els.filter((e) => e.top !== undefined)
    await a.client.call('pptx.shapes', 0, [
      { op: 'xfrm', top: e1.top!, box: { ...e1.box, x: e1.box.x + 100 } },
      { op: 'xfrm', top: e2.top!, box: { ...e2.box, x: e2.box.x + 100 } },
    ])
    await settle([a.collab, b.collab])
    await b.client.call('pptx.shapes', 0, [{ op: 'xfrm', top: e1.top!, box: { ...e1.box, x: e1.box.x + 300 } }])
    await settle([a.collab, b.collab])
    await a.client.call('pptx.undo', false)
    await settle([a.collab, b.collab])
    for (const c of [a, b]) {
      const sh = await shapes(c.client)
      expect(sh.find((s) => s.top === e1.top)!.x).toBe(Math.round(e1.box.x + 300))
      expect(sh.find((s) => s.top === e2.top)!.x).toBe(Math.round(e2.box.x))
    }
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  })

  test('undoing a delete puts the shape back where it was', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A')
    const b = await open(hub, 'B')
    await settle([a.collab, b.collab])
    const before = (await shapes(a.client)).map((s) => s.top)
    await a.client.call('pptx.shapes', 0, [{ op: 'delete', top: before[0] }])
    await settle([a.collab, b.collab])
    await b.client.call('pptx.shapes', 0, [{ op: 'insert', kind: 'rect', box: { x: 5, y: 5, w: 20, h: 20 } }])
    await settle([a.collab, b.collab])
    await a.client.call('pptx.undo', false)
    await settle([a.collab, b.collab])
    for (const c of [a, b]) expect((await shapes(c.client)).map((s) => s.top).slice(0, before.length)).toEqual(before)
    expect(await digestOf(a.client)).toBe(await digestOf(b.client))
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  })
})

describe('collab pptx: records are kept the same on every replica', () => {
  test('a shared undo is applied or skipped alike by replicas that applied the operations in another order', async () => {
    const open1 = async () => {
      const pkg = new OpcPackage(await ZipArchive.open(await openSource(Bun.file(S('sample.pptx')) as unknown as Blob)))
      const pres = await PptxPresentation.open(pkg, (await pkg.mainPart()).path)
      return { pres, w: new PptxCollabWorker(pres) }
    }
    const w1 = await open1()
    const w2 = await open1()
    const slide = w1.pres.meta.slides[0].path
    // 200 inserts from each of two sites (400 records: more than the 300 an oldest-applied-first bound keeps)
    const ins = (site: number, n: number): POp => ({ t: 'shapes', id: `${site}.${n}.x`, slide, ops: [{ op: 'insert', kind: 'rect', box: { x: n, y: site, w: 5, h: 5 }, id: site * 100000 + n } as never] })
    const s1 = Array.from({ length: 200 }, (_, i) => ins(1, i + 1))
    const s2 = Array.from({ length: 200 }, (_, i) => ins(2, i + 1))
    for (const o of [...s1, ...s2]) await w1.w.apply(o)
    for (const o of [...s2, ...s1]) await w2.w.apply(o)
    const undo: POp = { t: 'revert', id: '1.300.x', target: '1.5.x', which: 'prev' }
    await w1.w.apply(undo)
    await w2.w.apply(undo)
    const count = async (p: PptxPresentation) => (await p.slide(0)).els.length
    // (the 400 shapes are there but the fifth of site 1)
    expect(await count(w1.pres)).toBe(await count(w2.pres))
    expect((await w1.pres.slide(0)).els.some((e) => e.top === 100005)).toBe(false)
  }, 60_000)
})

describe('collab pptx: comments and a concurrent slide deletion', () => {
  test('a comment on a slide someone deletes at the same time is dropped by everyone', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 5)
    const b = await open(hub, 'B', 5)
    await settle([a.collab, b.collab])
    const slides = a.client.info.pptx!.slides
    expect(slides.length).toBeGreaterThan(1)
    const path = slides[1].path
    const pa = a.client.call('pptx.slides', { op: 'delete', index: 1 })
    const pb = b.client.call('comments.set', 'c1', { id: 'c1', author: { name: 'B' }, time: '2026-01-01T00:00:00Z', text: 'hi', at: { slide: path, x: 10, y: 10 } })
    await Promise.all([pa, pb])
    await settle([a.collab, b.collab])
    const la = await a.client.call('comments.list')
    const lb = await b.client.call('comments.list')
    expect(la).toEqual(lb)
    expect(la.length).toBe(0)
    expect(await digestOf(a.client)).toBe(await digestOf(b.client))
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  })
})

/** the bytes of the pictures of slide `i`, in drawing order */
async function pictures(client: DocumentClient, i: number): Promise<number[][]> {
  const pres = await presOf(client)
  const path = pres.meta.slides[i].path
  const rels = await pres.pkg.rels(path)
  const out: number[][] = []
  for (const m of (await pres.pkg.text(path)).matchAll(/<a:blip\b[^>]*\br:embed="([^"]+)"/g)) {
    const r = rels.get(m[1])
    out.push(r ? [...new Uint8Array(await new Response(await pres.pkg.stream(r.target)).arrayBuffer())] : [])
  }
  return out
}

describe('collab pptx: pictures', () => {
  test('a picture refers to its image through its own slide, when two slides got images with the same relationship id', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 25)
    const b = await open(hub, 'B', 1)
    await settle([a.collab, b.collab])
    const one = PNG
    const two = new Uint8Array([...PNG, 1])
    const other = new Uint8Array([...PNG, 2])
    // B gives slide 0 an image at the same time, and gets to the hub first. Counted per slide, the two slides' new
    // images both got the slide's next id on A (rId2), and slide 0's one further on B (rId3): a picture had to be
    // found through its own slide. A relationship's id is now made from what it leads to: two images, two ids.
    const pb = b.client.call('pptx.image', 0, other.buffer.slice(0), 'png')
    const r0 = (await a.client.call('pptx.image', 0, one.buffer.slice(0), 'png')) as string
    const r1 = (await a.client.call('pptx.image', 1, two.buffer.slice(0), 'png')) as string
    await pb
    expect(r1).not.toBe(r0)
    await a.client.call('pptx.shapes', 0, [{ op: 'insert', kind: 'image', rid: r0, box: { x: 1, y: 1, w: 30, h: 30 } }])
    await a.client.call('pptx.shapes', 1, [{ op: 'insert', kind: 'image', rid: r1, box: { x: 1, y: 1, w: 30, h: 30 } }])
    await settle([a.collab, b.collab])
    for (const c of [a, b]) {
      expect((await pictures(c.client, 0)).at(-1)).toEqual([...one])
      expect((await pictures(c.client, 1)).at(-1)).toEqual([...two])
    }
    expect(await digestOf(b.client)).toBe(await digestOf(a.client))
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  })

  test('the same image used on another slide gets a relationship of that slide', async () => {
    const pkg = new OpcPackage(await ZipArchive.open(await openSource(Bun.file(S('sample.pptx')) as unknown as Blob)))
    const pres = await PptxPresentation.open(pkg, (await pkg.mainPart()).path)
    const w = new PptxCollabWorker(pres)
    const [s0, s1] = pres.meta.slides.map((s) => s.path)
    await w.apply({ t: 'image', id: '1.1.a', key: 'k', slide: s0, bytes: PNG, ext: 'png' })
    await w.apply({ t: 'shapes', id: '1.2.a', slide: s1, ops: [{ op: 'insert', kind: 'image', key: 'k', box: { x: 1, y: 1, w: 5, h: 5 } } as never] })
    const rels = await pkg.rels(s1)
    const m = /<a:blip\b[^>]*\br:embed="([^"]+)"/.exec(await pkg.text(s1))
    expect(m).not.toBeNull()
    const r = rels.get(m![1])!
    expect(r.type.endsWith('/image')).toBe(true)
    expect([...new Uint8Array(await new Response(await pkg.stream(r.target)).arrayBuffer())]).toEqual([...PNG])
  })
})

describe('pptxDigest', () => {
  test('converged replicas have equal digests (also with images added at once); one changed text changes it', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'A', 3)
    const b = await open(hub, 'B', 7)
    await settle([a.collab, b.collab])
    // an image on each replica: the relationship ids they get differ
    const ra = a.client.call('pptx.image', 0, PNG.buffer.slice(0), 'png')
    const rb = b.client.call('pptx.image', 0, new Uint8Array([...PNG, 0]).buffer, 'png')
    const [rida, ridb] = [(await ra) as string, (await rb) as string]
    await a.client.call('pptx.shapes', 0, [{ op: 'insert', kind: 'image', rid: rida, box: { x: 1, y: 1, w: 30, h: 30 } }])
    await b.client.call('pptx.shapes', 0, [{ op: 'insert', kind: 'image', rid: ridb, box: { x: 200, y: 1, w: 30, h: 30 } }])
    await settle([a.collab, b.collab])
    const da = await digestOf(a.client)
    expect(da).toMatch(/^[0-9a-f]{16}$/)
    expect(await digestOf(b.client)).toBe(da)
    const m: SlideModel = await a.client.call('pptx.slide', 0)
    const t = m.els.find((e) => e.t === 'shape' && e.sid !== undefined && e.text) as never as { sid: number; text: { paras: { k?: number; runs: { text?: string; src?: [number, number] }[] }[] } }
    const paras = t.text.paras.map((p, k) => ({ k: p.k ?? k, runs: p.runs.map((r, j) => ({ text: (r.text ?? '') + (k === 0 && j === 0 ? 'X' : ''), src: r.src })) }))
    await a.client.call('pptx.setText', 0, t.sid, paras)
    await settle([a.collab, b.collab])
    const db = await digestOf(b.client)
    expect(db).not.toBe(da)
    expect(await digestOf(a.client)).toBe(db)
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  })
})
