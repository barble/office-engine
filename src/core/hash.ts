/**
 * Hashes to name things by what they are (not to authenticate them): the same input gives the same name on every
 * replica and at every save, where a counter would give the name the order things were made in.
 */

/** the mixing of cyrb128, over a sequence of 16-bit units (characters, or bytes) */
function mix(n: number, at: (i: number) => number): number[] {
  let h1 = 1779033703
  let h2 = 3144134277
  let h3 = 1013904242
  let h4 = 2773480762
  for (let i = 0; i < n; i++) {
    const k = at(i)
    h1 = h2 ^ Math.imul(h1 ^ k, 597399067)
    h2 = h3 ^ Math.imul(h2 ^ k, 2869860233)
    h3 = h4 ^ Math.imul(h3 ^ k, 951274213)
    h4 = h1 ^ Math.imul(h4 ^ k, 2716044179)
  }
  h1 = Math.imul(h3 ^ (h1 >>> 18), 597399067)
  h2 = Math.imul(h4 ^ (h2 >>> 22), 2869860233)
  h3 = Math.imul(h1 ^ (h3 >>> 17), 951274213)
  h4 = Math.imul(h2 ^ (h4 >>> 19), 2716044179)
  h1 ^= h2 ^ h3 ^ h4
  h2 ^= h1
  h3 ^= h1
  h4 ^= h1
  return [h1 >>> 0, h2 >>> 0, h3 >>> 0, h4 >>> 0]
}

/** a 128-bit hash (cyrb128) of a string, as four 32-bit numbers */
export function hash128(s: string): number[] {
  return mix(s.length, (i) => s.charCodeAt(i))
}

/** a 128-bit hash (cyrb128) of bytes, as four 32-bit numbers */
export function hash128Bytes(b: Uint8Array): number[] {
  return mix(b.length, (i) => b[i])
}

/** the first `digits` hex digits (lower case) of a hash */
export function hexOf(h: number[], digits: number): string {
  return h
    .map((x) => x.toString(16).padStart(8, '0'))
    .join('')
    .slice(0, digits)
}
