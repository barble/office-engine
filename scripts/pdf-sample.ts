/** Writes the PDF demo file: playground/public/samples/sample.pdf. Usage: bun scripts/pdf-sample.ts */
import { samplePdf } from '../test/pdf-builder'

const dir = `${import.meta.dir}/../playground/public/samples`
await Bun.write(`${dir}/sample.pdf`, await samplePdf())
console.log('wrote sample.pdf in', dir)
