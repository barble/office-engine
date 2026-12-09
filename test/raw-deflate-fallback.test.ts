import { describe, expect, test } from 'bun:test'
import { ZipArchive } from '../src/core/zip'
import { rebuildZip } from '../src/core/zipwrite'
import { BlobSource, BufferSource } from '../src/core/source'

/** Mimics a runtime whose CompressionFormat accepts deflate/gzip but not deflate-raw. */
class OldDecompressionStream extends DecompressionStream {
  constructor(format: CompressionFormat) {
    if (format === 'deflate-raw') throw new TypeError("Unsupported compression format: 'deflate-raw'")
    super(format)
  }
}
class OldCompressionStream extends CompressionStream {
  constructor(format: CompressionFormat) {
    if (format === 'deflate-raw') throw new TypeError("Unsupported compression format: 'deflate-raw'")
    super(format)
  }
}

describe('ZIP without deflate-raw', () => {
  test('opens and saves a DOCX through gzip/zlib envelopes', async () => {
    const dec = globalThis.DecompressionStream
    const comp = globalThis.CompressionStream
    globalThis.DecompressionStream = OldDecompressionStream
    globalThis.CompressionStream = OldCompressionStream
    try {
      const src = new BlobSource(Bun.file(`${import.meta.dir}/../playground/public/samples/sample.docx`) as unknown as Blob)
      const zip = await ZipArchive.open(src)
      const before = await zip.text('word/document.xml')
      expect(before).toContain('<w:document')

      const saved = await rebuildZip(zip, new Map([['word/document.xml', '<w:document>changed</w:document>']]))
      const zip2 = await ZipArchive.open(new BlobSource(saved))
      expect(await zip2.text('word/document.xml')).toBe('<w:document>changed</w:document>')
    } finally {
      globalThis.DecompressionStream = dec
      globalThis.CompressionStream = comp
    }
  })

  test('a writer that leaves CRC at zero still unpacks', async () => {
    const dec = globalThis.DecompressionStream
    globalThis.DecompressionStream = OldDecompressionStream
    try {
      const u16 = (n: number) => [n & 255, (n >> 8) & 255]
      const u32 = (n: number) => [n & 255, (n >> 8) & 255, (n >> 16) & 255, (n >>> 24) & 255]
      const enc = new TextEncoder()
      const text = 'hello '.repeat(1000)
      const data = enc.encode(text)
      const def = new Uint8Array(
        await new Response(
          new Blob([data as BlobPart]).stream().pipeThrough(new CompressionStream('deflate-raw') as unknown as TransformStream<Uint8Array, Uint8Array>),
        ).arrayBuffer(),
      )
      const name = [...enc.encode('a.txt')]
      // local + central directory: CRC left at zero, unpacked size announced as 6000
      const head = [...u16(20), ...u16(0), ...u16(8), ...u16(0), ...u16(0), ...u32(0), ...u32(def.length), ...u32(data.length), ...u16(name.length), ...u16(0)]
      const central = [...u32(0x02014b50), ...u16(20), ...head, ...u16(0), ...u16(0), ...u16(0), ...u32(0), ...u32(0), ...name]
      const local = [...u32(0x04034b50), ...head, ...name, ...def]
      const eocd = [...u32(0x06054b50), ...u16(0), ...u16(0), ...u16(1), ...u16(1), ...u32(central.length), ...u32(local.length), ...u16(0)]
      const zip = await ZipArchive.open(new BufferSource(new Uint8Array([...local, ...central, ...eocd])))
      expect(await zip.text('a.txt')).toBe(text)
    } finally {
      globalThis.DecompressionStream = dec
    }
  })
})
