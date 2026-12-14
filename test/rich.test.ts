import { describe, expect, test } from 'bun:test'
import { deleteRange, formatRange, insertText, normalize, prevBoundary, runsText, splitRuns, type RRun } from '../src/react/edit/rich'

const t = (text: string, s: object = {}): RRun => ({ t: 'text', text, s })
const img: RRun = { t: 'img' }

describe('rich text ops', () => {
  test('insert inherits left style, objects count as one char', () => {
    const runs = [t('Hello ', { b: true }), img, t('world')]
    const r = insertText(runs, 6, 'big ')
    expect(runsText(r)).toBe('Hello big ￼world')
    expect(r[0]).toEqual(t('Hello big ', { b: true }))
    expect(runsText(insertText(runs, 7, '!'))).toBe('Hello ￼!world')
  })
  test('delete across runs merges equal neighbours', () => {
    const runs = [t('ab', { i: true }), t('cd'), t('ef', { i: true })]
    const r = deleteRange(runs, 1, 5)
    expect(r).toEqual([t('af', { i: true })])
  })
  test('format splits runs and records direct formatting', () => {
    const r = formatRange([t('abcdef')], 2, 4, { b: true }, { b: true })
    expect(r.map((x) => [x.text, (x.s as any).b ?? false])).toEqual([['ab', false], ['cd', true], ['ef', false]])
    expect(r[1].d).toEqual({ b: true })
  })
  test('split + normalize + graphemes', () => {
    const [l, r] = splitRuns([t('ab'), img, t('cd')], 3)
    expect([runsText(l), runsText(r)]).toEqual(['ab￼', 'cd'])
    expect(normalize([t(''), t('a'), t('b')])).toEqual([t('ab')])
    const s = 'café👍🏽'
    expect(prevBoundary(s, s.length)).toBe(4)
  })
})

describe('runs join only when they are alike in everything they hold', () => {
  const run = (text: string, more: object): RRun => ({ t: 'text', text, s: {}, ...more }) as RRun
  test('a deletion of text someone inserted does not join a plain deletion (an id left undefined does not stand for the insertion)', () => {
    const mine = { k: 'del', author: 'Ann', date: 'D', id: undefined }
    const ofTheirs = { k: 'del', author: 'Ann', date: 'D', ins: { k: 'ins', author: 'Bob', date: 'D' } }
    const out = normalize([run('This', { tc: mine }), run('ort', { tc: ofTheirs })])
    expect(out.map((r) => (r as { text: string }).text)).toEqual(['This', 'ort'])
    expect((out[1] as { tc?: { ins?: object } }).tc?.ins).toEqual({ k: 'ins', author: 'Bob', date: 'D' })
  })

  test('direct formatting: one key undefined on one side and another set on the other are not alike', () => {
    const out = normalize([run('a', { d: { b: true, i: undefined } }), run('b', { d: { b: true, u: 'single' } })])
    expect(out.length).toBe(2)
  })

  test('alike runs join, whatever object holds the same insertion, and an undefined key is no key', () => {
    const ins = () => ({ k: 'ins', author: 'Bob', date: 'D' })
    const out = normalize([run('a', { tc: { k: 'del', author: 'Ann', date: 'D', ins: ins() } }), run('b', { tc: { k: 'del', author: 'Ann', date: 'D', ins: ins(), id: undefined } })])
    expect(out.map((r) => (r as { text: string }).text)).toEqual(['ab'])
  })
})
