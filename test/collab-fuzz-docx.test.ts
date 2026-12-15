/**
 * Seeded convergence fuzzing of DOCX rooms (test/collab-fuzz-lib.ts, driver test/collab-fuzz-docx.ts): one seed fixes
 * the replicas, their actions and the schedule, so a failing run replays bit for bit and shrinks to a short trace.
 *
 *   FUZZ_SEEDS=1000 FUZZ_FROM=1 bun test test/collab-fuzz-docx.test.ts    more seeds
 *   FUZZ_SEED=17 bun test test/collab-fuzz-docx.test.ts                   one seed, every event logged
 *   FUZZ_OPS=60                                                           actions per run (default 30)
 *   FUZZ_NOSHRINK=1                                                       report failures as they are
 *   FUZZ_HUBLOG=1                                                         the hub's log in a report
 *   FUZZ_SNAPS=1                                                          only the runs in which the server takes
 *                                                                         snapshots and new replicas join from them
 *
 * The editor groups typing into one undo step by the time between keys: the clock is the run's own (it advances one
 * millisecond each time it is read), so a run does not depend on how fast the machine is.
 */
import { afterAll, beforeAll, describe, expect, test } from 'bun:test'
import { formatFailure, runSeed, shrink } from './collab-fuzz-lib'
import './collab-fuzz-docx'

const env = (k: string) => process.env[k]
const one = env('FUZZ_SEED') !== undefined ? Number(env('FUZZ_SEED')) : undefined
const nSeeds = Number(env('FUZZ_SEEDS') ?? 40)
const first = Number(env('FUZZ_FROM') ?? 1)
const ops = Number(env('FUZZ_OPS') ?? 30)
const snapsOnly = env('FUZZ_SNAPS') === '1'

/**
 * Seeds that failed once, run every time besides the range (each shrank to a few events):
 *   6   text typed after a page break inside a paragraph: the op carried that part only, the others lost the break
 *   61  a row added to a table made in a heading: its cells were headings (their template's own changes left behind)
 *   65  a table put after a paragraph a page break cuts: the op named the paragraph by pid, the others lost its first part
 *   67  a block change wrote one part of such a paragraph to the worker, which then held another paragraph than the model
 *   133 Enter at the end of a paragraph and a line typed in the new one, while another replica joined that paragraph to
 *       the one before (sequenced first): the Enter found none of its paragraphs, and the line was gone for everyone
 */
const REGRESSIONS = [6, 61, 65, 67, 133]

const realNow = Date.now
beforeAll(() => {
  let t = Date.UTC(2026, 11, 1)
  Date.now = () => (t += 1)
})
afterAll(() => {
  Date.now = realNow
})

describe('collab fuzz docx', () => {
  const seeds = one !== undefined ? [one] : [...new Set([...REGRESSIONS, ...Array.from({ length: nSeeds }, (_, i) => first + i)])]
  test.skipIf(snapsOnly)(`${seeds.length} seeds converge, show the same, replay, compact and lose nothing`, async () => {
    const failures: string[] = []
    for (const seed of seeds) {
      const f = await runSeed('docx', seed, { ops, verbose: one !== undefined })
      if (f) failures.push(formatFailure(env('FUZZ_NOSHRINK') ? f : await shrink(f)))
    }
    if (failures.length) console.log(`${failures.length} of ${seeds.length} seeds failed\n\n` + failures.slice(0, 6).join('\n\n'))
    expect(failures.length).toBe(0)
  }, 900_000)

  // the server takes snapshots as it goes (the upload and the operations that bring it there), and new replicas join
  // from them while the others go on, offline ones included (their batches based before the snapshot)
  const withSnaps = one !== undefined ? [one] : Array.from({ length: snapsOnly ? nSeeds : 20 }, (_, i) => first + i)
  test(`${withSnaps.length} seeds with server snapshots and replicas that join from them`, async () => {
    const failures: string[] = []
    for (const seed of withSnaps) {
      const f = await runSeed('docx', seed, { ops, verbose: one !== undefined, snapshots: true })
      if (f) failures.push(formatFailure(env('FUZZ_NOSHRINK') ? f : await shrink(f)))
    }
    if (failures.length) console.log(`${failures.length} of ${withSnaps.length} seeds failed\n\n` + failures.slice(0, 6).join('\n\n'))
    expect(failures.length).toBe(0)
  }, 900_000)
})
