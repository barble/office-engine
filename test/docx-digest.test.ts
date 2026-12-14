import { describe, expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import { paraSpec } from '../src/core/docx/spec'
import type { Block, Inline, Paragraph } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { wordDocx } from './comments-builder'

const paras = (blocks: Block[]) => blocks.filter((b): b is Paragraph => b.t === 'p')

async function openDocx(src: Blob) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(src, {})
  await engine.call('docx.start', [])
  const blocks: Block[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
  const edit = (p: Paragraph, runs: Inline[]) => engine.call('docx.edit', [{ anchor: p.pid, list: [paraSpec([{ ...p, runs, edited: true }])] }])
  const digest = () => engine.call('collab.digest', []) as Promise<string>
  const save = () => engine.call('save', []) as Promise<Blob>
  return { engine, ps: paras(blocks), edit, digest, save }
}

/** every part of a saved file, by name */
async function partsOf(saved: Blob): Promise<Record<string, string>> {
  const zip = await ZipArchive.open(new BlobSource(saved))
  const out: Record<string, string> = {}
  for (const { name } of zip.list()) out[name] = new TextDecoder().decode(await zip.bytes(name))
  return out
}

const text = (s: string): Extract<Inline, { t: 'text' }> => ({ t: 'text', text: s, s: {} })

describe('docx fingerprint', () => {
  test('it is of the file a save would write: the same however the document came to be, and saving changes nothing of it', async () => {
    const src = await wordDocx()
    // one copy edits a paragraph, puts a comment on another and saves between; the other does the same at once
    const a = await openDocx(src)
    const b = await openDocx(src)
    const comment = { id: '0000BEEF', author: { name: 'Eve' }, time: '2026-11-07T09:00:00Z', text: 'New' }
    for (const x of [a, b]) {
      const [, , p3] = x.ps
      await x.edit(p3, [text('Third!')])
      if (x === a) await x.save()
      await x.engine.call('comments.set', [comment.id, comment])
      await x.edit(p3, [{ ...text('Third!'), cm: [comment.id] }])
    }
    const [da, db] = await Promise.all([a.digest(), b.digest()])
    expect(da).toMatch(/^[0-9a-f]{32}$/)
    expect(db).toBe(da)
    // asking for it writes nothing: the saves that follow are those of copies never asked
    const fresh = await openDocx(src)
    await fresh.edit(fresh.ps[2], [text('Third!')])
    await fresh.engine.call('comments.set', [comment.id, comment])
    await fresh.edit(fresh.ps[2], [{ ...text('Third!'), cm: [comment.id] }])
    const [sa, sb, sf] = await Promise.all([a.save(), b.save(), fresh.save()])
    expect(await partsOf(sb)).toEqual(await partsOf(sf))
    expect(await partsOf(sa)).toEqual(await partsOf(sf))
    // and after a save, it is the same
    expect(await a.digest()).toBe(da)
    expect(await fresh.digest()).toBe(da)
  })

  test('a paragraph edited and set back has the fingerprint of the file; any other change, another one', async () => {
    const src = await wordDocx()
    const untouched = await (await openDocx(src)).digest()
    const x = await openDocx(src)
    const [, , p3] = x.ps
    await x.edit(p3, [text('Third?')])
    const changed = await x.digest()
    expect(changed).not.toBe(untouched)
    await x.edit(p3, p3.runs)
    expect(await x.digest()).toBe(untouched)
    // a comment resolved: not in the body, in the comments part
    await x.engine.call('comments.set', ['1A2B3C04', { ...((await x.engine.call('comments.list', [])) as any[]).find((c) => c.id === '1A2B3C04'), done: false }])
    expect(await x.digest()).not.toBe(untouched)
  })
})
