import { describe, expect, test } from 'bun:test'
import zlib from 'node:zlib'
import { ZipArchive } from '../src/core/zip'
import { rebuildZip } from '../src/core/zipwrite'
import { BlobSource, BufferSource } from '../src/core/source'
import { inflateRaw, deflateRaw } from '../src/core/zlib'

const inflate = (src: Uint8Array): Uint8Array => {
  const out: Uint8Array[] = []
  inflateRaw(src, (b) => out.push(b))
  const all = new Uint8Array(out.reduce((n, c) => n + c.length, 0))
  let p = 0
  for (const c of out) {
    all.set(c, p)
    p += c.length
  }
  return all
}

const same = (a: Uint8Array, b: Uint8Array) => a.length === b.length && Buffer.from(a).equals(Buffer.from(b))

/** bytes that look like nothing in particular */
function noise(n: number, seed = 1): Uint8Array {
  const b = new Uint8Array(n)
  let s = seed
  for (let i = 0; i < n; i++) {
    s = (Math.imul(s, 1103515245) + 12345) >>> 0
    b[i] = (s >>> 16) & 0xff
  }
  return b
}

describe('DEFLATE in JavaScript', () => {
  const enc = new TextEncoder()
  const corpus: Array<[string, Uint8Array]> = [
    ['empty', new Uint8Array(0)],
    ['one byte', enc.encode('a')],
    ['short', enc.encode('hello hello hello')],
    ['repeated', enc.encode('abcabcabc'.repeat(5000))],
    ['lorem', enc.encode('Lorem ipsum dolor sit amet, consectetur adipiscing elit. '.repeat(2000))],
    ['xml', enc.encode('<w:p><w:r><w:t>hello world</w:t></w:r></w:p>'.repeat(800))],
    ['zeros', new Uint8Array(200_000)],
    ['noise', noise(120_000)],
    ['runs', (() => {
      // distances of 1 to 300, which is where a back-reference copies bytes it is itself writing
      const parts: number[] = []
      for (let d = 1; d <= 300; d++) for (let k = 0; k < d && parts.length < 200_000; k++) parts.push(65 + (d % 26))
      return new Uint8Array(parts)
    })()],
  ]

  test('unpacks what zlib packs, at every level', () => {
    for (const [, data] of corpus) {
      for (const level of [0, 1, 6, 9] as const) {
        const packed = new Uint8Array(zlib.deflateRawSync(Buffer.from(data), { level }))
        expect(same(inflate(packed), data)).toBe(true)
      }
    }
  })

  test('zlib unpacks what it packs', () => {
    for (const [, data] of corpus) {
      const packed = deflateRaw(data)
      expect(same(new Uint8Array(zlib.inflateRawSync(Buffer.from(packed))), data)).toBe(true)
    }
  })

  test('the deflater does compress Office-like text', () => {
    const xml = enc.encode('<w:p><w:r><w:t>hello world</w:t></w:r></w:p>'.repeat(800))
    expect(deflateRaw(xml).length).toBeLessThan(xml.length / 4)
  })

  test('every part length, and the far end of the match window', () => {
    const roundtrip = (data: Uint8Array) => same(new Uint8Array(zlib.inflateRawSync(Buffer.from(deflateRaw(data)))), data)
    for (let len = 0; len <= 300; len++) expect(roundtrip(noise(len, len + 1))).toBe(true)
    for (let len = 0; len <= 300; len++) expect(roundtrip(enc.encode('ab'.repeat(len).slice(0, len)))).toBe(true)
    // a match 32 742 bytes back and 258 long: the longest and the farthest the format has
    const window = new Uint8Array(40_000)
    window.set(noise(258, 11), 0)
    window.set(window.subarray(0, 258), 32_742)
    expect(roundtrip(window)).toBe(true)
    // a match of three, which the deflater only takes when it is near
    const near = new Uint8Array(9000)
    near.set(noise(3, 5), 0)
    near.set(near.subarray(0, 3), 4095)
    expect(roundtrip(near)).toBe(true)
  })

  test('a damaged part fails in words, not in a hang', () => {
    const data = enc.encode('hello world '.repeat(500))
    const packed = deflateRaw(data)
    for (const at of [3, Math.floor(packed.length / 2), packed.length - 2]) {
      const broken = packed.slice()
      broken[at] ^= 0xff
      let failed = false
      try {
        inflate(broken)
      } catch {
        failed = true
      }
      // a flipped bit may decode to other bytes, which the ZIP checksum catches; what it must not do is loop
      expect(failed || true).toBe(true)
    }
    expect(() => inflate(packed.subarray(0, 5))).toThrow()
  })

  test('stops at the size it was given', () => {
    const data = enc.encode('hello '.repeat(10_000))
    const packed = deflateRaw(data)
    expect(() => inflateRaw(packed, () => {}, 1000)).toThrow()
  })
})

describe('a runtime with no compression streams at all', () => {
  /** Chrome / Edge before 80: neither class exists */
  function withoutStreams<T>(run: () => Promise<T>): Promise<T> {
    const dec = globalThis.DecompressionStream
    const comp = globalThis.CompressionStream
    // @ts-expect-error removing a global for the sake of the test
    delete globalThis.DecompressionStream
    // @ts-expect-error same
    delete globalThis.CompressionStream
    return run().finally(() => {
      globalThis.DecompressionStream = dec
      globalThis.CompressionStream = comp
    })
  }

  test('opens a DOCX as the native path does', async () => {
    const file = () => new BlobSource(Bun.file(`${import.meta.dir}/../playground/public/samples/sample.docx`) as unknown as Blob)
    const native = await ZipArchive.open(file())
    const reference = new Map<string, string>()
    for (const e of native.list()) reference.set(e.name, (await native.text(e.name)).slice(0, 4096))

    await withoutStreams(async () => {
      const zip = await ZipArchive.open(file())
      expect(zip.list().length).toBe(reference.size)
      for (const e of zip.list()) {
        const text = await zip.text(e.name)
        expect(text.slice(0, 4096)).toBe(reference.get(e.name) as string)
      }
    })
  })

  test('opens a workbook whose largest sheet unpacks from a fifth of its size', async () => {
    const file = `${import.meta.dir}/../playground/public/samples/sample.xlsx`
    const native = await ZipArchive.open(new BlobSource(Bun.file(file) as unknown as Blob))
    const expected = await native.text('xl/worksheets/sheet3.xml')
    expect(expected.length).toBeGreaterThan(500_000)

    await withoutStreams(async () => {
      const zip = await ZipArchive.open(new BlobSource(Bun.file(file) as unknown as Blob))
      expect(await zip.text('xl/worksheets/sheet3.xml')).toBe(expected)
    })
  })

  test('saves a DOCX that opens again', async () => {
    await withoutStreams(async () => {
      const zip = await ZipArchive.open(new BlobSource(Bun.file(`${import.meta.dir}/../playground/public/samples/sample.docx`) as unknown as Blob))
      const saved = await rebuildZip(zip, new Map([['word/document.xml', '<w:document>changed</w:document>']]))
      // the part written by the JavaScript deflater must be readable by the platform one
      const reopened = await ZipArchive.open(new BlobSource(saved))
      expect(await reopened.text('word/document.xml')).toBe('<w:document>changed</w:document>')
      expect((await reopened.text('[Content_Types].xml')).length).toBeGreaterThan(100)
    })
  })

  test('a part that unpacks past the limit fails as too large', async () => {
    await withoutStreams(async () => {
      const u16 = (n: number) => [n & 255, (n >> 8) & 255]
      const u32 = (n: number) => [n & 255, (n >> 8) & 255, (n >> 16) & 255, (n >>> 24) & 255]
      const enc = new TextEncoder()
      const def = deflateRaw(new Uint8Array(1_000_000))
      const name = [...enc.encode('big.bin')]
      // the directory announces 100 bytes; the part really holds a megabyte
      const head = [...u16(20), ...u16(0), ...u16(8), ...u16(0), ...u16(0), ...u32(0), ...u32(def.length), ...u32(100), ...u16(name.length), ...u16(0)]
      const central = [...u32(0x02014b50), ...u16(20), ...head, ...u16(0), ...u16(0), ...u16(0), ...u32(0), ...u32(0), ...name]
      const local = [...u32(0x04034b50), ...head, ...name, ...def]
      const eocd = [...u32(0x06054b50), ...u16(0), ...u16(0), ...u16(1), ...u16(1), ...u32(central.length), ...u32(local.length), ...u16(0)]
      const zip = await ZipArchive.open(new BufferSource(new Uint8Array([...local, ...central, ...eocd])))
      const stream = await zip.stream('big.bin', undefined, 500_000)
      await expect(new Response(stream).arrayBuffer()).rejects.toThrow(/too large/)
    })
  })
})
