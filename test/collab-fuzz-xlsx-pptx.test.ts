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
 *   FUZZ_SAVES=1                                                replicas save now and then along the way
 *   FUZZ_JOINED=40                                              seeds of the run with both (the second test; 0: none)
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
const saves = env('FUZZ_SAVES') === '1'
const nJoined = Number(env('FUZZ_JOINED') ?? 40)

/**
 * Seeds that failed with snapshots and saves before what they found was fixed. XLSX: an operation taken back that the
 * newcomer held no record of (59, 68, 124), comments the file gave back otherwise than the room held them (1, 112, 164,
 * 178, 305), lists and rows written by what the opened file had (31, 91, 116, 346, 824), a filter named by a save
 * and taken back since (93). PPTX: a text edited again by reference to runs the newcomer's file no longer had (8, 18,
 * 28), an operation taken back (31), comments (17, 24), a shape inserted on a slide left without one (48), lists (1,
 * 2, 12).
 */
const JOINED: Record<string, number[]> = { xlsx: [1, 31, 59, 68, 91, 93, 112, 116, 124, 164, 178, 305, 346, 824], pptx: [1, 2, 8, 12, 17, 18, 24, 28, 31, 48] }

describe('collab fuzz xlsx/pptx', () => {
  for (const format of formats) {
    if (only && only !== format) continue
    const seeds = one !== undefined ? [one] : Array.from({ length: nSeeds }, (_, i) => first + i)
    test(`${format}: ${seeds.length} seeds converge, replay and lose nothing (known bugs ${known ? JSON.stringify(known) : 'off'})`, async () => {
      const failures: string[] = []
      for (const seed of seeds) {
        const f = await runSeed(format, seed, { ops, known, verbose: one !== undefined, snapshots, saves })
        if (f) failures.push(formatFailure(env('FUZZ_NOSHRINK') ? f : await shrink(f)))
      }
      if (failures.length) console.log(`${failures.length} of ${seeds.length} seeds failed\n\n` + failures.slice(0, 8).join('\n\n'))
      expect(failures.length).toBe(0)
    }, 600_000)

    // The same runs with a server that takes snapshots as it goes (a new replica joins from each: it opens the document
    // saved then, and holds what the others hold) and replicas that save along the way (what a copy saves later is what
    // one that never saved does). Seeds of a range of their own: a failure found here is rerun with FUZZ_SNAPS=1
    // FUZZ_SAVES=1 FUZZ_SEED=….
    const joined = one !== undefined || snapshots || saves ? [] : [...new Set([...JOINED[format], ...Array.from({ length: nJoined }, (_, i) => first + i)])]
    test.skipIf(!joined.length)(`${format}: ${joined.length} seeds with server snapshots and saves along the way`, async () => {
      const failures: string[] = []
      for (const seed of joined) {
        const f = await runSeed(format, seed, { ops, known, snapshots: true, saves: true })
        if (f) failures.push(formatFailure(env('FUZZ_NOSHRINK') ? f : await shrink(f)))
      }
      if (failures.length) console.log(`${failures.length} of ${joined.length} seeds failed\n\n` + failures.slice(0, 8).join('\n\n'))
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
