/** A shape's outer shadow: a plain box with an opaque fill casts it as a box-shadow, any other shape as a drop-shadow filter. */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { decodePng } from '../src/core/draw/image'
import { SAMPLES, useBrowser, viewer } from './harness'

useBrowser()

const emu = (px: number) => Math.round(px * 9525)
// 20 px away at 45° (14.14 px on each axis), blurred by 8 px, black at 60 %
const SHADOW = '<a:effectLst><a:outerShdw blurRad="76200" dist="190500" dir="2700000" algn="tl" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="60000"/></a:srgbClr></a:outerShdw></a:effectLst>'
const BLUE = '<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>'

const shape = (id: number, x: number, geom: string, fill: string, extra = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(x)}" y="${emu(200)}"/><a:ext cx="${emu(200)}" cy="${emu(100)}"/></a:xfrm>${geom}${fill}${extra}${SHADOW}</p:spPr></p:sp>`
const prst = (name: string, av = '') => `<a:prstGeom prst="${name}"><a:avLst>${av}</a:avLst></a:prstGeom>`
const TRIANGLE = '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="100" h="100"><a:moveTo><a:pt x="50" y="0"/></a:moveTo><a:lnTo><a:pt x="100" y="100"/></a:lnTo><a:lnTo><a:pt x="0" y="100"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>'

/** the sample's first slide with only these shapes, served to the page as a file of its own */
const open = (shapes: string) => {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  z['ppt/slides/slide1.xml'] = strToU8(strFromU8(z['ppt/slides/slide1.xml']).replace(/<p:sp>.*<\/p:sp>/s, shapes))
  const file = Buffer.from(zipSync(z))
  return viewer({ src: 'gen/shadow.pptx' }, { setup: (v) => v.page.route('**/gen/shadow.pptx', (r) => r.fulfill({ body: file })) })
}

/** how a shape's shadow is drawn: the box-shadow element's style, and the filter of the shape's own element */
const drawn = (v: Awaited<ReturnType<typeof open>>, id: number) =>
  v.page.evaluate((id) => {
    const el = document.querySelector<HTMLElement>(`.de-slide-frame [data-top="${id}"]`)!
    const box = el.querySelector<HTMLElement>(':scope > .de-shadow')
    return { filter: getComputedStyle(el).filter, boxShadow: box && getComputedStyle(box).boxShadow, radius: box && getComputedStyle(box).borderTopLeftRadius }
  }, id)

describe('shape shadows', () => {
  test('a rectangle with an opaque fill casts its shadow as a box-shadow with the file\'s offset, blur and color', async () => {
    const v = await open(shape(901, 200, prst('rect'), BLUE))
    const d = await drawn(v, 901)
    // the blur of a drop-shadow is a standard deviation, a box-shadow's twice that: the file's 8 px both ways
    expect(d.boxShadow).toBe('rgba(0, 0, 0, 0.6) 14.14px 14.14px 8px 0px')
    expect(d.radius).toBe('0px')
    expect(d.filter).toBe('none')
    // and the page shows it: dark to the right of the rectangle's lower half, as far out as the offset, clear to its left
    const frame = v.page.locator('.de-slide-frame').first()
    const f = (await frame.boundingBox())!
    const r = (await v.page.locator('.de-slide-frame [data-top="901"]').boundingBox())!
    const px = await decodePng(new Uint8Array(await frame.screenshot()))
    const at = (x: number, y: number) => px.color[((Math.round(y - f.y) * px.w) + Math.round(x - f.x)) * px.channels]
    const k = r.width / 200
    expect(at(r.x + r.width + 6 * k, r.y + r.height / 2 + 14 * k)).toBeLessThan(200)
    expect(at(r.x - 30 * k, r.y + r.height / 2)).toBeGreaterThan(250)
    expect(v.errors).toEqual([])
  })

  test('a rounded rectangle and an ellipse take their corners, a 4 px line its half width as spread', async () => {
    const v = await open(shape(911, 100, prst('roundRect', '<a:gd name="adj" fmla="val 25000"/>'), BLUE) + shape(912, 400, prst('ellipse'), BLUE) + shape(913, 700, prst('rect'), BLUE, '<a:ln w="38100"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>'))
    // (25 % of the shorter side, 100 px)
    expect((await drawn(v, 911)).radius).toBe('25px')
    expect((await drawn(v, 912)).radius).toBe('50%')
    expect((await drawn(v, 913)).boxShadow).toBe('rgba(0, 0, 0, 0.6) 14.14px 14.14px 8px 2px')
    expect(v.errors).toEqual([])
  })

  test('a shape that is not a plain opaque box keeps the drop-shadow filter: custom geometry, a see-through fill, a gradient, a dashed line', async () => {
    const faint = '<a:solidFill><a:srgbClr val="4472C4"><a:alpha val="50000"/></a:srgbClr></a:solidFill>'
    const grad = '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill>'
    const dashed = '<a:ln w="25400"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:prstDash val="dash"/></a:ln>'
    const v = await open(shape(921, 20, TRIANGLE, BLUE) + shape(922, 280, prst('rect'), faint) + shape(923, 540, prst('rect'), grad) + shape(924, 800, prst('rect'), BLUE, dashed))
    for (const id of [921, 922, 923, 924]) {
      const d = await drawn(v, id)
      expect(d.boxShadow).toBeNull()
      expect(d.filter).toMatch(/^drop-shadow\(rgba\(0, 0, 0, 0\.6\) 14\.14\d*px 14\.14\d*px 4px\)$/)
    }
    expect(v.errors).toEqual([])
  })
})
