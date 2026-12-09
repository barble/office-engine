/**
 * Feature checks for the Streams compression formats ZIP needs.
 *
 * `deflate-raw` arrived later than the other formats: an older runtime may have `CompressionStream` /
 * `DecompressionStream` but reject that one. Older still (Chrome / Edge before 80) has neither class at all,
 * and the ZIP reader and writer then use `core/zlib.ts`.
 *
 * The answer is cached by constructor: a page can replace the global class (a polyfill, a test), and that
 * replacement gets its own answer.
 */

type StreamCtor = new (format: string) => unknown
const caches = new WeakMap<StreamCtor, Map<string, boolean>>()

function supports(ctor: unknown, format: string): boolean {
  if (typeof ctor !== 'function') return false
  const key = ctor as StreamCtor
  let byFormat = caches.get(key)
  if (!byFormat) {
    byFormat = new Map()
    caches.set(key, byFormat)
  }
  let ok = byFormat.get(format)
  if (ok === undefined) {
    try {
      new key(format)
      ok = true
    } catch {
      ok = false
    }
    byFormat.set(format, ok)
  }
  return ok
}

/** Whether this runtime can read `format` (`deflate-raw`, `deflate`, `gzip`) with `DecompressionStream`. */
export function hasInflate(format: string): boolean {
  return supports(globalThis.DecompressionStream, format)
}

/** Whether this runtime can write `format` (`deflate-raw`, `deflate`, `gzip`) with `CompressionStream`. */
export function hasDeflate(format: string): boolean {
  return supports(globalThis.CompressionStream, format)
}

/** Whether this runtime can inflate raw DEFLATE (the compression used inside a ZIP). */
export function hasRawInflate(): boolean {
  return hasInflate('deflate-raw')
}

/** Whether this runtime can deflate raw DEFLATE (the compression written into a ZIP). */
export function hasRawDeflate(): boolean {
  return hasDeflate('deflate-raw')
}
