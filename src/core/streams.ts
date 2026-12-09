/**
 * Feature checks for ZIP's raw DEFLATE.
 *
 * `deflate-raw` arrived later than the other Streams formats: an older runtime may have
 * `CompressionStream` / `DecompressionStream` but reject that one format. The ZIP reader and
 * writer ask here first, and wrap the raw stream in a zlib or gzip envelope when needed.
 *
 * The answer is cached by constructor: a page can replace the global class (a polyfill, a
 * test), and that replacement gets its own answer.
 */

type StreamCtor = new (format: string) => unknown
const inflateCache = new WeakMap<StreamCtor, boolean>()
const deflateCache = new WeakMap<StreamCtor, boolean>()

function supports(ctor: unknown, cache: WeakMap<StreamCtor, boolean>, format: string): boolean {
  if (typeof ctor !== 'function') return false
  const key = ctor as StreamCtor
  let ok = cache.get(key)
  if (ok === undefined) {
    try {
      new key(format)
      ok = true
    } catch {
      ok = false
    }
    cache.set(key, ok)
  }
  return ok
}

/** Whether this runtime can inflate raw DEFLATE (the compression used inside a ZIP). */
export function hasRawInflate(): boolean {
  return supports(globalThis.DecompressionStream, inflateCache, 'deflate-raw')
}

/** Whether this runtime can deflate raw DEFLATE (the compression written into a ZIP). */
export function hasRawDeflate(): boolean {
  return supports(globalThis.CompressionStream, deflateCache, 'deflate-raw')
}
