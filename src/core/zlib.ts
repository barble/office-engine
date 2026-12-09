/**
 * Raw DEFLATE (RFC 1951) in plain JavaScript.
 *
 * Every current engine has `DecompressionStream` / `CompressionStream`, and the ZIP reader and writer use them
 * first. An engine that has neither — Chrome / Edge before 80, and the embedded browsers built on them — could
 * otherwise not open or save a single Office file, since the ZIP around it is DEFLATE. This is the one place where
 * the platform offers nothing at all to fall back on, so the algorithm is here.
 *
 * The inflater reads stored, fixed and dynamic blocks. The deflater writes one fixed-Huffman block with LZ77
 * matches: Office XML comes out about 2 to 3 times smaller, where zlib's dynamic blocks (the native path) do
 * somewhat better. Speed and size only matter on the engines that need this file.
 */

/** base length of the 29 length codes, and the extra bits each carries (RFC 1951, 3.2.5) */
const LEN_BASE = new Uint16Array([3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258])
const LEN_EXTRA = new Uint8Array([0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0])
/** base distance of the 30 distance codes, and their extra bits */
const DIST_BASE = new Uint16Array([1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577])
const DIST_EXTRA = new Uint8Array([0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13])
/** the order the code-length code lengths are written in */
const CLEN_ORDER = new Uint8Array([16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15])

const MAX_BITS = 15
const MAX_LIT = 286
const MAX_DIST = 30

export class DeflateError extends Error {}

/**
 * Bits of a DEFLATE stream, low bit of each byte first as the format has them. Reading past the end yields
 * zeroes: at the end of a part that is the padding after the last block, and inside one it is a truncation the
 * caller reports (the CRC of the part then fails too).
 */
class Bits {
  private pos = 0
  private buf = 0
  private cnt = 0
  /** bits handed to the decoder so far: more than the part holds means the part was cut short */
  consumed = 0

  constructor(private readonly src: Uint8Array) {}

  /** `n` bits (n ≤ 24), consumed */
  take(n: number): number {
    const v = this.peek(n)
    this.drop(n)
    return v
  }

  /** the next `bits` bits (≤ 24) without consuming them */
  peek(bits: number): number {
    if (bits === 0) return 0
    while (this.cnt < bits) {
      this.buf |= (this.pos < this.src.length ? this.src[this.pos++] : 0) << this.cnt
      this.cnt += 8
    }
    return this.buf & ((1 << bits) - 1)
  }

  drop(n: number): void {
    this.buf >>>= n
    this.cnt -= n
    this.consumed += n
  }

  /** skips to the next byte boundary: a stored block begins there */
  align(): void {
    this.drop(this.cnt & 7)
  }

  byte(): number {
    return this.take(8)
  }
}

/** one Huffman tree as a table of the 15 bits that follow, each holding `(symbol << 5) | code length` (0 = no code) */
type Tree = Uint32Array

const TABLE_BITS = MAX_BITS
const TABLE_SIZE = 1 << TABLE_BITS

function buildTree(lengths: Uint8Array, offset: number, count: number): Tree {
  const blCount = new Uint16Array(MAX_BITS + 1)
  for (let i = 0; i < count; i++) blCount[lengths[offset + i]]++
  blCount[0] = 0
  // a canonical Huffman tree cannot use more codes than its lengths leave room for
  let left = 1
  for (let b = 1; b <= MAX_BITS; b++) {
    left <<= 1
    left -= blCount[b]
    if (left < 0) throw new DeflateError('invalid Huffman code')
  }
  const next = new Uint16Array(MAX_BITS + 1)
  let code = 0
  for (let b = 1; b <= MAX_BITS; b++) {
    code = (code + blCount[b - 1]) << 1
    next[b] = code
  }
  const table = new Uint32Array(TABLE_SIZE)
  for (let i = 0; i < count; i++) {
    const len = lengths[offset + i]
    if (!len) continue
    const reversed = reverseBits(next[len]++, len)
    for (let k = reversed; k < TABLE_SIZE; k += 1 << len) table[k] = (i << 5) | len
  }
  return table
}

function reverseBits(v: number, n: number): number {
  let r = 0
  for (let i = 0; i < n; i++) {
    r = (r << 1) | (v & 1)
    v >>>= 1
  }
  return r
}

let fixedLit: Tree | undefined
let fixedDist: Tree | undefined

function fixedTrees(): { lit: Tree; dist: Tree } {
  if (!fixedLit) {
    const l = new Uint8Array(288)
    l.fill(8, 0, 144)
    l.fill(9, 144, 256)
    l.fill(7, 256, 280)
    l.fill(8, 280, 288)
    fixedLit = buildTree(l, 0, 288)
    const d = new Uint8Array(30)
    d.fill(5)
    fixedDist = buildTree(d, 0, 30)
  }
  return { lit: fixedLit, dist: fixedDist! }
}

function decode(bits: Bits, t: Tree): number {
  const e = t[bits.peek(TABLE_BITS)]
  const len = e & 31
  if (!len) throw new DeflateError('invalid Huffman code')
  bits.drop(len)
  return e >>> 5
}

/** the size a part may not exceed as it unpacks */
const MAX_WINDOW = 1 << 17
/** bytes of history kept for back-references (the format's limit) */
const HISTORY = 1 << 15

/**
 * Inflates raw DEFLATE from `src`, handing the bytes to `sink` as they are produced (each call gets a buffer of
 * its own). Output past `limit` bytes stops with a `DeflateError`.
 */
export function inflateRaw(src: Uint8Array, sink: (bytes: Uint8Array) => void, limit = Infinity): number {
  const bits = new Bits(src)
  const win = new Uint8Array(MAX_WINDOW)
  let w = 0
  let total = 0

  /** hands out what `sink` may no longer need, keeping the history a back-reference can reach */
  const slide = () => {
    if (w <= HISTORY) return
    const end = w - HISTORY
    sink(win.slice(0, end))
    total += end
    if (total > limit) throw new DeflateError('too large')
    win.copyWithin(0, end, w)
    w = HISTORY
  }

  const room = (n: number) => {
    if (w + n > win.length) slide()
  }

  let final = 0
  while (!final) {
    final = bits.take(1)
    const type = bits.take(2)
    if (type === 0) {
      bits.align()
      const len = bits.take(16)
      if ((len ^ 0xffff) !== bits.take(16)) throw new DeflateError('invalid stored block')
      for (let i = 0; i < len; i++) {
        room(1)
        win[w++] = bits.byte()
      }
      continue
    }
    if (type === 3) throw new DeflateError('invalid block type')
    const { lit, dist } = type === 1 ? fixedTrees() : dynamicTrees(bits)
    for (;;) {
      const sym = decode(bits, lit)
      if (sym < 256) {
        room(1)
        win[w++] = sym
        continue
      }
      if (sym === 256) break
      const li = sym - 257
      if (li >= 29) throw new DeflateError('invalid length code')
      const length = LEN_BASE[li] + bits.take(LEN_EXTRA[li])
      const ds = decode(bits, dist)
      if (ds >= MAX_DIST) throw new DeflateError('invalid distance code')
      const away = DIST_BASE[ds] + bits.take(DIST_EXTRA[ds])
      if (away > w) throw new DeflateError('back-reference past the start of the part')
      room(length)
      // the window may still be the bytes just written: copy one at a time
      for (let i = 0; i < length; i++) win[w + i] = win[w + i - away]
      w += length
    }
  }
  // a part cut short decodes on into the padding as if it were data: say so instead of returning what little came
  if (bits.consumed > src.length * 8) throw new DeflateError('unexpected end of part')
  if (w) {
    sink(win.slice(0, w))
    total += w
    if (total > limit) throw new DeflateError('too large')
  }
  return total
}

/** the literal and distance trees a dynamic block declares */
function dynamicTrees(bits: Bits): { lit: Tree; dist: Tree } {
  const hlit = bits.take(5) + 257
  const hdist = bits.take(5) + 1
  const hclen = bits.take(4) + 4
  if (hlit > MAX_LIT || hdist > MAX_DIST) throw new DeflateError('invalid code counts')
  const clens = new Uint8Array(19)
  for (let i = 0; i < hclen; i++) clens[CLEN_ORDER[i]] = bits.take(3)
  const clTree = buildTree(clens, 0, 19)
  const lengths = new Uint8Array(hlit + hdist)
  let i = 0
  while (i < lengths.length) {
    const sym = decode(bits, clTree)
    if (sym < 16) lengths[i++] = sym
    else if (sym === 16) {
      if (i === 0) throw new DeflateError('invalid code lengths')
      const prev = lengths[i - 1]
      for (let n = 3 + bits.take(2); n > 0 && i < lengths.length; n--) lengths[i++] = prev
    } else if (sym === 17) for (let n = 3 + bits.take(3); n > 0 && i < lengths.length; n--) lengths[i++] = 0
    else for (let n = 11 + bits.take(7); n > 0 && i < lengths.length; n--) lengths[i++] = 0
  }
  return { lit: buildTree(lengths, 0, hlit), dist: buildTree(lengths, hlit, hdist) }
}

// ---- deflate ----

/** the fixed literal/length codes already bit-reversed, with their lengths */
const FIXED_CODE = new Uint16Array(288)
const FIXED_LEN = new Uint8Array(288)
/** the fixed distance codes (5 bits each), bit-reversed */
const FIXED_DIST = new Uint8Array(MAX_DIST)

for (let s = 0; s < 288; s++) {
  let code: number
  let len: number
  if (s < 144) (code = 0x30 + s), (len = 8)
  else if (s < 256) (code = 0x190 + s - 144), (len = 9)
  else if (s < 280) (code = s - 256), (len = 7)
  else (code = 0xc0 + s - 280), (len = 8)
  FIXED_CODE[s] = reverseBits(code, len)
  FIXED_LEN[s] = len
}
for (let d = 0; d < MAX_DIST; d++) FIXED_DIST[d] = reverseBits(d, 5)

/** length 3..258 → the code that carries it (257 + i) and the extra value, packed as `(code << 9) | extra` */
const LEN_LOOKUP = (() => {
  const t = new Uint32Array(256)
  for (let li = 0; li < 29; li++) {
    const count = 1 << LEN_EXTRA[li]
    for (let k = 0; k < count; k++) {
      const len = LEN_BASE[li] + k
      if (len <= 258) t[len - 3] = ((257 + li) << 9) | k
    }
  }
  return t
})()

const HASH_BITS = 15
const HASH_SIZE = 1 << HASH_BITS
/** how far a chain of equal prefixes is followed before the match is taken as it is */
const MAX_CHAIN = 32
/** a 3-byte match this far back costs more bits than three literals */
const MIN_MATCH_FAR = 4096
const MAX_MATCH = 258

/**
 * Deflates `data` as one fixed-Huffman block with LZ77 matches, returning the raw DEFLATE bytes a ZIP part holds.
 */
export function deflateRaw(data: Uint8Array): Uint8Array {
  const n = data.length
  let out = new Uint8Array(Math.max(1024, (n >> 2) + 64))
  let w = 0
  let buf = 0
  let cnt = 0

  const grow = (need: number) => {
    if (w + need <= out.length) return
    const next = new Uint8Array(Math.max(out.length * 2, w + need))
    next.set(out.subarray(0, w))
    out = next
  }
  const put = (v: number, len: number) => {
    buf |= v << cnt
    cnt += len
    while (cnt >= 8) {
      grow(1)
      out[w++] = buf & 255
      buf >>>= 8
      cnt -= 8
    }
  }
  const literal = (s: number) => put(FIXED_CODE[s], FIXED_LEN[s])

  // one final block, fixed Huffman codes
  put(1, 1)
  put(1, 2)

  const head = new Int32Array(HASH_SIZE).fill(-1)
  const prev = new Int32Array(HISTORY)
  const hashAt = (i: number) => Math.imul(data[i] | (data[i + 1] << 8) | (data[i + 2] << 16), 2654435761) >>> (32 - HASH_BITS)

  let i = 0
  while (i < n) {
    let best = 0
    let bestAway = 0
    if (i + 2 < n) {
      const h = hashAt(i)
      const max = Math.min(MAX_MATCH, n - i)
      let cand = head[h]
      for (let chain = 0; cand >= 0 && i - cand <= HISTORY && chain < MAX_CHAIN; chain++) {
        let l = 0
        while (l < max && data[cand + l] === data[i + l]) l++
        if (l > best) {
          best = l
          bestAway = i - cand
          if (l === max) break
        }
        const nextCand = prev[cand & (HISTORY - 1)]
        if (nextCand >= cand) break
        cand = nextCand
      }
      prev[i & (HISTORY - 1)] = head[h]
      head[h] = i
    }
    if (best >= 3 && !(best === 3 && bestAway > MIN_MATCH_FAR)) {
      const packed = LEN_LOOKUP[best - 3]
      const sym = packed >>> 9
      put(FIXED_CODE[sym], FIXED_LEN[sym])
      const extra = LEN_EXTRA[sym - 257]
      if (extra) put(packed & 511, extra)
      let ds = 0
      while (ds < 29 && DIST_BASE[ds + 1] <= bestAway) ds++
      put(FIXED_DIST[ds], 5)
      const dx = DIST_EXTRA[ds]
      if (dx) put(bestAway - DIST_BASE[ds], dx)
      // every position the match covered enters the chains, so the next match can start inside it
      for (let k = i + 1; k < i + best; k++) {
        if (k + 2 < n) {
          const kh = hashAt(k)
          prev[k & (HISTORY - 1)] = head[kh]
          head[kh] = k
        }
      }
      i += best
      continue
    }
    literal(data[i])
    i++
  }
  literal(256)
  if (cnt > 0) {
    grow(1)
    out[w++] = buf & 255
  }
  return out.subarray(0, w)
}
