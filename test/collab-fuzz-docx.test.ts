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
 *   1104, 1208 (60 actions) a paste that brought a table, undone: the step of blocks put back the paragraph as it held
 *       it, its pasted runs never converted, and showed them so; the other copies converted what the undo brought
 *   1343, 1350 (60 actions) a paste that brought a table into the paragraph holding only a page break: the break's part
 *       stayed after the paste's last line with the first part's id, the paragraph in two pieces, the break out of the file
 * [seed, actions per run]
 */
const REGRESSIONS: [number, number][] = [
  [6, 30],
  [61, 30],
  [65, 30],
  [67, 30],
  [133, 30],
  [1104, 60],
  [1208, 60],
  [1343, 60],
  [1350, 60],
]

/**
 * The same, for the runs with server snapshots: [seed, actions per run]. Each failed there, though none needed a
 * snapshot to fail (a fresh copy built in one go, or a replica that joined later, ran into it):
 *   167 a paste holding a table and a table inserted at the same paragraph: written in one edit, the second table went
 *       in front of the first in the file (a table new to the file was put after the paragraph before it)
 *   391 the paragraph holding only a page break joined to the one before, an Enter at its start sequenced first: the
 *       join put back for the rebase left its break's part with the id it had taken, between the parts of another
 *   452 typing in the cell of a table pasted after another: as 167
 *   505 a paste at the start of that paragraph, joined away meanwhile: the new paragraph that took the break (two parts)
 *       went to the worker as two paragraphs of one id, the second (empty) one written over the first, its text lost
 */
const SNAP_REGRESSIONS: [number, number][] = [
  [167, 30],
  [391, 60],
  [452, 60],
  [505, 60],
]

const realNow = Date.now
beforeAll(() => {
  let t = Date.UTC(2026, 11, 1)
  Date.now = () => (t += 1)
})
afterAll(() => {
  Date.now = realNow
})

describe('collab fuzz docx', () => {
  const range = Array.from({ length: nSeeds }, (_, i) => first + i)
  const seeds: [number, number][] = one !== undefined ? [[one, ops]] : [...REGRESSIONS.filter(([s]) => !range.includes(s)), ...range.map((s): [number, number] => [s, ops])]
  test.skipIf(snapsOnly)(`${seeds.length} seeds converge, show the same, replay, compact and lose nothing`, async () => {
    const failures: string[] = []
    for (const [seed, n] of seeds) {
      const f = await runSeed('docx', seed, { ops: n, verbose: one !== undefined })
      if (f) failures.push(formatFailure(env('FUZZ_NOSHRINK') ? f : await shrink(f)))
    }
    if (failures.length) console.log(`${failures.length} of ${seeds.length} seeds failed\n\n` + failures.slice(0, 6).join('\n\n'))
    expect(failures.length).toBe(0)
  }, 900_000)

  // the server takes snapshots as it goes (the upload and the operations that bring it there), and new replicas join
  // from them while the others go on, offline ones included (their batches based before the snapshot)
  const snapRange = Array.from({ length: snapsOnly ? nSeeds : 20 }, (_, i) => first + i)
  const withSnaps: [number, number][] = one !== undefined ? [[one, ops]] : [...SNAP_REGRESSIONS.filter(([s]) => !snapRange.includes(s)), ...snapRange.map((s): [number, number] => [s, ops])]
  test(`${withSnaps.length} seeds with server snapshots and replicas that join from them`, async () => {
    const failures: string[] = []
    for (const [seed, n] of withSnaps) {
      const f = await runSeed('docx', seed, { ops: n, verbose: one !== undefined, snapshots: true })
      if (f) failures.push(formatFailure(env('FUZZ_NOSHRINK') ? f : await shrink(f)))
    }
    if (failures.length) console.log(`${failures.length} of ${withSnaps.length} seeds failed\n\n` + failures.slice(0, 6).join('\n\n'))
    expect(failures.length).toBe(0)
  }, 900_000)
})
