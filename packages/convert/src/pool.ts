/**
 * Conversions on worker threads: a file that takes too long, or a caller that gives up, ends its thread (and with it
 * whatever the engine was doing), and the server's own thread is never blocked by a large file.
 */
import { availableParallelism } from 'node:os'
import { Worker } from 'node:worker_threads'
import { convert, ConvertError, pdfRefused, refusedBytes, type ConvertOptions, type Converted } from './convert'
import { systemFonts, type FontFile } from './fonts'
import type { FontsMessage, Job, JobResult, ThreadData } from './worker'

export interface ConverterOptions {
  /** threads converting at once (default: the number of CPUs); 0 converts on this thread, without time limits */
  workers?: number
  /** conversions waiting for a thread before more are refused with a `BusyError` (default 100) */
  queue?: number
  /** bytes of input running and waiting before more are refused with a `BusyError` (default 1 GB; one file is always taken when none is) */
  bytes?: number
  /** milliseconds a conversion may take before its thread is ended (default 120000; 0: no limit) */
  timeout?: number
  /** megabytes of JavaScript heap a thread may use (Node only: Bun has no such limit) */
  memory?: number
  /**
   * the font files PDFs set their text in, for a conversion that names none (default the system's, found once); a
   * function is called when a PDF is first asked for. A list is taken as it is when the converter is made
   */
  fonts?: FontFile[] | Promise<FontFile[]> | (() => Promise<FontFile[]>)
}

/** the conversion took longer than `timeout` */
export class TimeoutError extends Error {
  constructor(ms: number) {
    super(`The conversion took longer than ${ms / 1000} s`)
    this.name = 'TimeoutError'
  }
}

/** the thread converting the file stopped (out of memory, a crash) */
export class ThreadError extends Error {
  constructor(message: string) {
    super(message)
    this.name = 'ThreadError'
  }
}

/** every thread is busy and the queue is full */
export class BusyError extends Error {
  constructor() {
    super('The converter is busy: try again later')
    this.name = 'BusyError'
  }
}

interface Task {
  data: Uint8Array
  opts: Omit<ConvertOptions, 'signal'>
  signal?: AbortSignal
  resolve: (r: Converted) => void
  reject: (e: Error) => void
  /** while it waits: what takes it out of the queue when its signal aborts */
  onAbort?: () => void
}

interface Thread {
  worker: Worker
  /** the thread has the pool's font list (sent once, not with each conversion) */
  fonts?: boolean
  task?: Task
  timer?: ReturnType<typeof setTimeout>
  abort?: () => void
}

// the source (`bun packages/convert/src/cli.ts`) or the built package (dist/index.js next to dist/worker.js)
const WORKER_URL = new URL(import.meta.url.endsWith('.ts') ? './worker.ts' : './worker.js', import.meta.url)

/** Converts files on a pool of worker threads, one file per thread at a time. */
export class Converter {
  readonly workers: number
  readonly timeout: number
  private readonly queueMax: number
  private readonly bytesMax: number
  private readonly memory?: number
  /** input bytes of the conversions running and waiting */
  private bytes = 0
  private tasks = 0
  private readonly idle: Thread[] = []
  private readonly busy = new Set<Thread>()
  private readonly waiting: Task[] = []
  private seq = 0
  private closed = false

  constructor(opts: ConverterOptions = {}) {
    this.workers = Math.max(0, Math.floor(opts.workers ?? availableParallelism()))
    this.timeout = opts.timeout ?? 120_000
    this.queueMax = opts.queue ?? 100
    this.bytesMax = opts.bytes ?? 1024 * 1024 * 1024
    this.memory = opts.memory
    this.fontSpec = opts.fonts
    // a list given as a promise (any thenable, of another realm too) is taken once, here: one that fails is answered to
    // the PDFs that wait for it, not left unhandled until one does
    const given = opts.fonts as { then?: unknown } | undefined
    const then = given && !Array.isArray(given) ? given.then : undefined
    if (typeof then === 'function') {
      // (its `then` read once: called as it was read)
      const p = new Promise<FontFile[]>((ok, no) => then.call(given, ok, no))
      p.catch(() => {})
      this.fontSpec = p
    }
    // (a copy: the threads that have it and the ones sent it later have the same list)
    if (Array.isArray(opts.fonts)) this.catalog = [...opts.fonts]
  }

  private fontSpec: ConverterOptions['fonts']
  /** the list once found: a thread is sent it once */
  private catalog?: FontFile[]
  /** the search for the font list under way, by number: one given up on is not waited for again */
  private fontSearch = 0
  private searching = false
  /**
   * PDF conversions waiting for the font list: queued work, given up with their caller, their time or the converter.
   * Each holds a thread while one is free (see `room`); it is `ready` for the list once its own bytes are checked.
   */
  private fontWaits = new Map<(e: unknown) => void, { go: (fonts: FontFile[]) => void; ready: boolean }>()

  /** conversions running and waiting */
  get load(): { running: number; queued: number } {
    return { running: this.busy.size, queued: this.waiting.length + this.fontWaits.size }
  }

  /**
   * Looks for the font list, once for all the conversions waiting (found here, not in each thread). A search that fails,
   * or that no conversion waits for any more, is made again for the next one; a list found late is as good.
   */
  private findFonts(): void {
    if (this.catalog || this.searching || this.closed) return
    this.searching = true
    const search = ++this.fontSearch
    const spec = this.fontSpec
    Promise.resolve()
      .then(() => {
        // (given up before it began: the converter closed, or no one waits)
        if (search !== this.fontSearch) throw new Error('The font search was given up')
        return typeof spec === 'function' ? spec() : (spec ?? systemFonts())
      })
      .then(
        (list) => {
          this.catalog ??= list
          if (search === this.fontSearch) this.searching = false
          for (const w of [...this.fontWaits.values()]) if (w.ready) w.go(this.catalog)
        },
        (e) => {
          if (search !== this.fontSearch) return
          this.searching = false
          for (const [fail, w] of [...this.fontWaits]) if (w.ready) fail(e)
        },
      )
  }

  /** threads free for any conversion: the ones counted on by conversions waiting for the font list are held for them */
  private unheld(): number {
    return this.workers - this.busy.size - this.fontWaits.size
  }

  /**
   * A new conversion has a thread or a place in the queue. Those waiting for the font list hold the threads that are
   * free first (idle or not started yet), then places in the queue. On this thread (no workers) there is no queue.
   */
  private room(): boolean {
    if (!this.workers) return true
    const free = this.workers - this.busy.size
    return this.fontWaits.size < free || this.waiting.length + Math.max(0, this.fontWaits.size - free) < this.queueMax
  }

  convert(data: Uint8Array, opts: ConvertOptions = {}): Promise<Converted> {
    if (this.closed) return Promise.reject(new Error('The converter is closed'))
    if (opts.signal?.aborted) return Promise.reject(opts.signal.reason)
    // (a PDF file is told at once, by its first bytes, busy or not)
    const refused = pdfRefused(data, opts.name)
    if (refused) return Promise.reject(refused)
    const pdf = opts.to === 'pdf' && !opts.fonts
    if (pdf && this.catalog) return this.convert(data, { ...opts, fonts: this.catalog })
    if (!this.workers && !pdf) return convert(data, opts)
    const size = data.byteLength
    if (!this.room() || (this.tasks && this.bytes + size > this.bytesMax)) return Promise.reject(new BusyError())
    if (!pdf) return this.start(data, opts)
    // the font list is being looked for: the conversion waits for it as queued work does, its input counted
    this.bytes += size
    this.tasks++
    const signal = opts.signal
    // (let go of when the conversion is given up: an input is not held until the font folders are read)
    let input: Uint8Array | null = data
    return new Promise<Converted>((resolve, reject) => {
      let timer: ReturnType<typeof setTimeout> | undefined
      const settle = () => {
        this.fontWaits.delete(fail)
        clearTimeout(timer)
        signal?.removeEventListener('abort', onAbort)
        this.bytes -= size
        this.tasks--
        // (no one waits for the search any more: the next PDF makes its own)
        if (!this.fontWaits.size && this.searching) {
          this.fontSearch++
          this.searching = false
        }
        const d = input!
        input = null
        return d
      }
      const fail = (e: unknown) => {
        settle()
        reject(e)
        // (the thread it held is free for the queue)
        this.pump()
      }
      const onAbort = () => fail(signal!.reason)
      // (admitted already: it takes the thread it held, or its place in the queue)
      const wait = {
        ready: false,
        go: (fonts: FontFile[]) => {
          // (the waiters hold the free threads in the order they came: this one a thread when it is among the first)
          const held = [...this.fontWaits.keys()].indexOf(fail) < this.workers - this.busy.size
          void this.start(settle(), { ...opts, fonts }, held).then(resolve, reject)
        },
      }
      this.fontWaits.set(fail, wait)
      signal?.addEventListener('abort', onAbort, { once: true })
      // on threads, the wait for the fonts has the conversion's time too: a font list that never comes fails it
      if (this.workers && this.timeout) timer = setTimeout(() => this.fontWaits.has(fail) && fail(new TimeoutError(this.timeout)), this.timeout)
      // what the bytes already refuse is answered first: not made to wait for the fonts, nor to fail with them
      const checked = (refused: ConvertError | undefined) => {
        if (!this.fontWaits.has(fail)) return
        if (refused) return fail(refused)
        wait.ready = true
        if (this.catalog) wait.go(this.catalog)
        else this.findFonts()
      }
      refusedBytes(data, opts.name, 'pdf').then(checked, () => checked(undefined))
    })
  }

  /** a conversion admitted: on a free thread, or in the queue */
  private start(data: Uint8Array, opts: ConvertOptions, held = false): Promise<Converted> {
    if (!this.workers) return convert(data, opts)
    const { signal, ...rest } = opts
    if (signal?.aborted) return Promise.reject(signal.reason)
    const size = data.byteLength
    this.bytes += size
    this.tasks++
    const done = () => {
      this.bytes -= size
      this.tasks--
    }
    return new Promise<Converted>((resolve, reject) => {
      const task: Task = {
        data,
        opts: rest,
        signal,
        resolve: (r) => (done(), resolve(r)),
        reject: (e) => (done(), reject(e)),
      }
      let thread: Thread | undefined
      try {
        // (a thread held for it, or one held for no conversion waiting for the fonts)
        thread = (held ? this.busy.size < this.workers : this.unheld() > 0) ? (this.idle.pop() ?? this.spawn()) : undefined
      } catch (e) {
        // (a thread that cannot start: the conversion fails, its bytes are given back, the thread held for it goes to the queue)
        task.reject(e as Error)
        return this.pump()
      }
      if (thread) return this.run(thread, task)
      this.waiting.push(task)
      if (signal) {
        task.onAbort = () => {
          const at = this.waiting.indexOf(task)
          if (at < 0) return
          this.waiting.splice(at, 1)
          task.reject(signal.reason)
        }
        signal.addEventListener('abort', task.onAbort, { once: true })
      }
    })
  }

  /** the conversions queued take the threads no one holds */
  private pump(): void {
    while (!this.closed && this.waiting.length && this.unheld() > 0) {
      const task = this.dequeue()!
      let thread: Thread
      try {
        thread = this.idle.pop() ?? this.spawn()
      } catch (e) {
        task.reject(e as Error)
        continue
      }
      this.run(thread, task)
    }
  }

  /** the next conversion waiting, its abort listener gone */
  private dequeue(): Task | undefined {
    const task = this.waiting.shift()
    if (task?.onAbort) task.signal?.removeEventListener('abort', task.onAbort)
    return task
  }

  /** ends every thread; conversions under way and waiting are rejected */
  async close(): Promise<void> {
    this.closed = true
    this.fontSearch++
    this.searching = false
    for (const fail of [...this.fontWaits.keys()]) fail(new Error('The converter is closed'))
    for (let t = this.dequeue(); t; t = this.dequeue()) t.reject(new Error('The converter is closed'))
    const all = [...this.idle.splice(0), ...this.busy]
    this.busy.clear()
    for (const t of all) this.end(t, new Error('The converter is closed'))
    await Promise.all(all.map((t) => t.worker.terminate()))
  }

  private spawn(): Thread {
    const worker = new Worker(WORKER_URL, { workerData: { threads: this.workers } satisfies ThreadData, ...(this.memory ? { resourceLimits: { maxOldGenerationSizeMb: this.memory } } : {}) })
    const thread: Thread = { worker }
    worker.on('message', (msg: JobResult) => {
      const task = thread.task
      if (!task) return
      this.release(thread)
      if (msg.ok) task.resolve({ ...msg.result, data: new Uint8Array(msg.result.data) })
      else task.reject(msg.code ? new ConvertError(msg.error, msg.code) : new Error(msg.error))
    })
    // a thread that dies (out of memory, a crash) takes its conversion with it; the next one gets a new thread
    worker.on('error', (e: Error) => this.discard(thread, new ThreadError(`The conversion thread failed: ${e.message}`)))
    worker.on('exit', () => this.discard(thread, new ThreadError('The conversion thread stopped')))
    return thread
  }

  private run(thread: Thread, task: Task): void {
    if (task.signal?.aborted) {
      task.reject(task.signal.reason)
      return this.next(thread)
    }
    thread.task = task
    this.busy.add(thread)
    // (a thread at work keeps the process alive, an idle one does not)
    thread.worker.ref()
    if (this.timeout) thread.timer = setTimeout(() => this.kill(thread, new TimeoutError(this.timeout)), this.timeout)
    if (task.signal) {
      const signal = task.signal
      thread.abort = () => this.kill(thread, signal.reason instanceof Error ? signal.reason : new Error('The conversion was aborted'))
      signal.addEventListener('abort', thread.abort, { once: true })
    }
    const id = ++this.seq
    try {
      // the pool's font list goes to a thread once; a conversion then says it uses it
      let opts = task.opts
      if (opts.fonts && opts.fonts === this.catalog) {
        if (!thread.fonts) {
          thread.worker.postMessage({ fonts: opts.fonts } satisfies FontsMessage)
          thread.fonts = true
        }
        opts = { ...opts, fonts: undefined, sharedFonts: true } as typeof opts
      }
      // a copy of its own moves to the thread: the caller's bytes stay as they are (a Node Buffer may share its memory with others)
      const data = new Uint8Array(task.data)
      thread.worker.postMessage({ id, data, opts } satisfies Job, [data.buffer as ArrayBuffer])
    } catch (e) {
      // (options that cannot be sent: the thread takes the next conversion)
      this.release(thread)
      task.reject(e as Error)
    }
  }

  /** the thread is done with its task: it takes the next one, or waits */
  private release(thread: Thread) {
    clearTimeout(thread.timer)
    if (thread.abort) thread.task?.signal?.removeEventListener('abort', thread.abort)
    thread.task = thread.timer = thread.abort = undefined
    this.busy.delete(thread)
    this.next(thread)
  }

  private next(thread: Thread): void {
    if (this.closed) return
    // (a thread held for a conversion waiting for the fonts waits for it)
    const task = this.unheld() > 0 ? this.dequeue() : undefined
    if (task) return this.run(thread, task)
    thread.worker.unref()
    this.idle.push(thread)
  }

  /** ends a thread in the middle of its conversion; a new one takes the queue on */
  private kill(thread: Thread, err: Error) {
    this.discard(thread, err)
    void thread.worker.terminate()
  }

  private discard(thread: Thread, err: Error) {
    const known = this.busy.delete(thread) || this.idle.includes(thread)
    const at = this.idle.indexOf(thread)
    if (at >= 0) this.idle.splice(at, 1)
    this.end(thread, err)
    if (!known || this.closed) return
    const task = this.unheld() > 0 ? this.dequeue() : undefined
    if (!task) return
    try {
      this.run(this.spawn(), task)
    } catch (e) {
      task.reject(e as Error)
    }
  }

  private end(thread: Thread, err: Error) {
    const task = thread.task
    clearTimeout(thread.timer)
    if (thread.abort) task?.signal?.removeEventListener('abort', thread.abort)
    thread.task = thread.timer = thread.abort = undefined
    task?.reject(err)
  }
}
