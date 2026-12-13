import { describe, expect, test } from 'bun:test'
import { BufferSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { crc32, gzipMember, writeZip, type PartData } from '../src/core/zipwrite'

// the CRC a byte at a time, from the polynomial: what crc32 (eight bytes a step) is checked against
const TABLE = Uint32Array.from({ length: 256 }, (_, n) => {
  let c = n
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
  return c >>> 0
})
function reference(data: Uint8Array, crc = 0): number {
  let c = ~crc >>> 0
  for (const b of data) c = TABLE[(c ^ b) & 0xff] ^ (c >>> 8)
  return ~c >>> 0
}

function random(n: number, seed: number): Uint8Array {
  const a = new Uint8Array(n)
  let x = seed
  for (let i = 0; i < n; i++) {
    x = (Math.imul(x, 1103515245) + 12345) >>> 0
    a[i] = x >>> 24
  }
  return a
}

const enc = new TextEncoder()
const through = async (data: Uint8Array, t: CompressionStream | DecompressionStream): Promise<Uint8Array> =>
  new Uint8Array(await new Response(new Blob([data as BlobPart]).stream().pipeThrough(t as unknown as TransformStream<Uint8Array, Uint8Array>)).arrayBuffer())

/** `data` cut where `cuts` say */
function cut(data: Uint8Array, cuts: number[]): Uint8Array[] {
  const out: Uint8Array[] = []
  let from = 0
  for (const to of [...cuts, data.length]) {
    out.push(data.subarray(from, to))
    from = to
  }
  return out
}

describe('crc32', () => {
  test('the check value of CRC-32/ISO-HDLC, and no bytes', () => {
    expect(crc32(enc.encode('123456789'))).toBe(0xcbf43926)
    expect(crc32(new Uint8Array(0))).toBe(0)
    expect(crc32(new Uint8Array(0), 0x12345678)).toBe(0x12345678)
  })

  test('is the bytewise CRC at every length and alignment', () => {
    const buf = random(4200, 1)
    for (let off = 0; off < 8; off++) {
      for (let n = 0; n <= 70; n++) expect(crc32(buf.subarray(off, off + n))).toBe(reference(buf.subarray(off, off + n)))
      for (const n of [255, 256, 1023, 4096]) expect(crc32(buf.subarray(off, off + n))).toBe(reference(buf.subarray(off, off + n)))
    }
    expect(crc32(new Uint8Array(1000).fill(0xff))).toBe(reference(new Uint8Array(1000).fill(0xff)))
  })

  test('goes on from the CRC of the bytes before', () => {
    const d = random(97, 2)
    const whole = reference(d)
    for (let k = 0; k <= d.length; k++) expect(crc32(d.subarray(k), crc32(d.subarray(0, k)))).toBe(whole)
  })
})

describe('gzipMember', () => {
  test("the runtime's gzip: deflate data after a 10-byte header, the CRC and length in the trailer", async () => {
    for (const data of [new Uint8Array(0), enc.encode('<a/>'), random(100_000, 3)]) {
      const gz = await through(data, new CompressionStream('gzip'))
      const m = gzipMember([gz], gz.length)
      expect(m).toEqual({ start: 10, crc: reference(data), isize: data.length })
      // what is between header and trailer is raw deflate data
      expect(await through(gz.subarray(m.start, gz.length - 8), new DecompressionStream('deflate-raw'))).toEqual(data)
    }
  })

  test('a header with every optional field, in chunks cut anywhere', async () => {
    const data = random(3000, 4)
    const gz = await through(data, new CompressionStream('gzip'))
    expect(gz[3]).toBe(0)
    const head = [0x1f, 0x8b, 8, 4 | 8 | 16 | 2, 0, 0, 0, 0, 0, 255, 3, 0, 7, 8, 9, ...enc.encode('word/document.xml'), 0, ...enc.encode('a comment'), 0]
    const hcrc = crc32(new Uint8Array(head)) & 0xffff
    const full = new Uint8Array([...head, hcrc & 0xff, hcrc >> 8, ...gz.subarray(10)])
    // a legal header: the runtime's gunzip takes it
    expect(await through(full, new DecompressionStream('gzip'))).toEqual(data)
    const want = { start: head.length + 2, crc: reference(data), isize: data.length }
    for (let i = 0; i <= full.length; i++) expect(gzipMember(cut(full, [i]), full.length)).toEqual(want)
    // a byte a chunk, and chunks of no bytes between them
    const bytewise = cut(full, Array.from({ length: full.length - 1 }, (_, i) => i + 1)).flatMap((c) => [c, new Uint8Array(0)])
    expect(gzipMember(bytewise, full.length)).toEqual(want)
  })

  test('refuses what is not gzip, or is cut short', async () => {
    const gz = await through(enc.encode('hello'), new CompressionStream('gzip'))
    expect(() => gzipMember([gz.subarray(1)], gz.length - 1)).toThrow()
    expect(() => gzipMember([gz.subarray(0, 12)], 12)).toThrow()
    const named = new Uint8Array([0x1f, 0x8b, 8, 8, 0, 0, 0, 0, 0, 3, 0x61, 0x62])
    expect(() => gzipMember([named], named.length)).toThrow()
  })
})

describe('writeZip', () => {
  test('entries read back whole, with the CRC and size of their bytes', async () => {
    const pieces = random(5000, 5)
    const entries = new Map<string, [PartData, Uint8Array]>([
      ['empty.bin', [new Uint8Array(0), new Uint8Array(0)]],
      ['a.xml', ['<a/>', enc.encode('<a/>')]],
      ['image.bin', [random(300_000, 6), random(300_000, 6)]],
      ['word/document.xml', [enc.encode('<w:p><w:r><w:t>text</w:t></w:r></w:p>'.repeat(20_000)), enc.encode('<w:p><w:r><w:t>text</w:t></w:r></w:p>'.repeat(20_000))]],
      [
        'pieces.bin',
        [
          () =>
            new ReadableStream<Uint8Array>({
              start(c) {
                for (let i = 0; i < pieces.length; i += 1 + (i % 7)) c.enqueue(pieces.subarray(i, i + 1 + (i % 7)))
                c.close()
              },
            }),
          pieces,
        ],
      ],
    ])
    const blob = await writeZip(new Map([...entries].map(([k, [d]]) => [k, d])))
    const zip = await ZipArchive.open(new BufferSource(new Uint8Array(await blob.arrayBuffer())))
    for (const [name, [, bytes]] of entries) {
      const e = zip.list().find((x) => x.name === name)!
      expect(e.method).toBe(8)
      expect(e.crc).toBe(reference(bytes))
      expect(e.size).toBe(bytes.length)
      // read with the CRC checked
      expect(await zip.bytes(name)).toEqual(bytes)
    }
  })
})
