/**
 * Seeded convergence fuzzer of the XLSX and PPTX collaboration (harness: collab-fuzz-lib.ts).
 *
 *   bun test test/collab-fuzz-xlsx-pptx.test.ts                 default: FUZZ_SEEDS seeds per format, every family on
 *   FUZZ_SEEDS=500 FUZZ_FROM=1000 bun test …                    more seeds / another range
 *   FUZZ_SEED=17 FUZZ_FORMAT=xlsx bun test …                    one seed, verbose
 *   FUZZ_OPS=60 bun test …                                      actions per run (default 30)
 *   FUZZ_KNOWN=1 bun test …                                     also the families of known bugs (none today: KNOWN_BROKEN in collab-fuzz-lib.ts)
 *   FUZZ_KNOWN=<name>,<name> bun test …                         only those
 *   FUZZ_NOSHRINK=1                                             print the failing run as it was found
 *   FUZZ_SNAPS=1                                                the server takes snapshots as it goes, and new replicas
 *                                                               join from them
 *
 * (DOCX: test/collab-fuzz-docx.test.ts on the same harness, and the timer-driven test/collab-docx.test.ts.) A failure prints the seed, the minimal action trace (delta debugging over
 * the events, deliveries and connection drops included) and the first differing part.
 */
import { describe, expect, test } from 'bun:test'
import { firstDiff, formatFailure, formats, parseKnown, replayDoc, runSeed, shrink, type Ev, type Format } from './collab-fuzz-lib'

const env = (k: string) => process.env[k]
const known = parseKnown(env('FUZZ_KNOWN'))
const one = env('FUZZ_SEED') !== undefined ? Number(env('FUZZ_SEED')) : undefined
const nSeeds = Number(env('FUZZ_SEEDS') ?? 100)
const first = Number(env('FUZZ_FROM') ?? 1)
const ops = Number(env('FUZZ_OPS') ?? 30)
const only = env('FUZZ_FORMAT') as Format | undefined
const snapshots = env('FUZZ_SNAPS') === '1'

describe('collab fuzz xlsx/pptx', () => {
  for (const format of formats) {
    if (only && only !== format) continue
    const seeds = one !== undefined ? [one] : Array.from({ length: nSeeds }, (_, i) => first + i)
    test(`${format}: ${seeds.length} seeds converge, replay and lose nothing (known bugs ${known ? JSON.stringify(known) : 'off'})`, async () => {
      const failures: string[] = []
      for (const seed of seeds) {
        const f = await runSeed(format, seed, { ops, known, verbose: one !== undefined, snapshots })
        if (f) failures.push(formatFailure(env('FUZZ_NOSHRINK') ? f : await shrink(f)))
      }
      if (failures.length) console.log(`${failures.length} of ${seeds.length} seeds failed\n\n` + failures.slice(0, 8).join('\n\n'))
      expect(failures.length).toBe(0)
    }, 600_000)
  }

  // A scripted scenario that has no oracle in the random runs (were every replica to do the same wrong thing, they would
  // converge): the net effect of "insert rows, delete other rows, undo the insert" must be that of the delete alone.
  test.skipIf(!!only && only !== 'xlsx')('xlsx scenario: undo of an own insertRows after a later local delete deletes the rows it inserted', async () => {
    const act = (a: Record<string, unknown>): Ev => ({ k: 'act', who: 0, a: { fam: 'x', ...a } })
    const sync: Ev[] = [{ k: 'deliver', who: 0, dir: 'up' }, { k: 'deliver', who: 0, dir: 'down' }]
    const insert = act({ fam: 'insRows', sheet: 0, at: 6, n: 2 })
    const del = act({ fam: 'delRows', sheet: 0, at: 1, n: 1 })
    const undo = act({ fam: 'undo' })
    const got = await replayDoc('xlsx', [insert, ...sync, del, ...sync, undo, ...sync], 1)
    const expected = await replayDoc('xlsx', [del, ...sync], 1)
    const df = firstDiff(expected.doc, got.doc)
    expect(df ? `${df.part}: ${df.diff}` : null).toBeNull()
  })
})
