/** A text box with columns keeps its vertical anchor: the block of columns sits at the top, the middle or the bottom of the shape. */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openFile, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const emu = (px: number) => Math.round(px * 9525)
const WORDS = 'alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi omicron pi rho sigma tau upsilon'

/** a 400 × `h` px box with two columns, no insets, anchored as `anchor` */
const box = (id: number, y: number, h: number, anchor: string, text: string, extra = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="C${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(20)}" y="${emu(y)}"/><a:ext cx="${emu(400)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="DDEEFF"/></a:solidFill></p:spPr>` +
  `<p:txBody><a:bodyPr numCol="2" spcCol="190500" lIns="0" tIns="0" rIns="0" bIns="0" anchor="${anchor}"${extra}><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1200"/><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`

/** the sample's first slide with these shapes on top of it, served to the page as a file of its own */
function deck(shapes: string): Buffer {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  z['ppt/slides/slide1.xml'] = strToU8(strFromU8(z['ppt/slides/slide1.xml']).replace('</p:spTree>', shapes + '</p:spTree>'))
  return Buffer.from(zipSync(z))
}

const open = (shapes: string) => {
  const file = deck(shapes)
  return viewer({ src: 'gen/cols.pptx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/cols.pptx', (r) => r.fulfill({ body: file })) })
}

/** the shape's box and the box of its text (the paragraphs' lines together), as the page shows them */
const rects = (v: Viewer, id: number) =>
  v.page.evaluate((id) => {
    const el = document.querySelector(`.de-slide-frame [data-top="${id}"]`)!
    const s = el.getBoundingClientRect()
    // (the paragraphs are the children of the block of columns)
    const paras = [...el.querySelector('.de-txt > div')!.children]
    const lines = paras.map((p) => p.getBoundingClientRect())
    return { shape: { top: s.top, bottom: s.bottom, left: s.left, width: s.width }, text: { top: Math.min(...lines.map((r) => r.top)), bottom: Math.max(...lines.map((r) => r.bottom)) } }
  }, id)

describe('text columns and the vertical anchor', () => {
  test('a two-column box anchored at the bottom or the middle has its text there; at the top it stays at the top', async () => {
    const v = await open(box(901, 20, 200, 'b', 'bottom text') + box(902, 240, 200, 'ctr', 'middle text') + box(903, 460, 60, 't', 'top text'))
    const b = await rects(v, 901)
    expect(Math.abs(b.text.bottom - b.shape.bottom)).toBeLessThan(2)
    expect(b.text.top).toBeGreaterThan(b.shape.top + 100)
    const m = await rects(v, 902)
    expect(Math.abs((m.text.top + m.text.bottom) / 2 - (m.shape.top + m.shape.bottom) / 2)).toBeLessThan(2)
    expect(m.text.top).toBeGreaterThan(m.shape.top + 50)
    const t = await rects(v, 903)
    expect(Math.abs(t.text.top - t.shape.top)).toBeLessThan(2)
    expect(v.errors).toEqual([])
  })

  test('text that fills the first column goes on in the second, whatever the anchor', async () => {
    // 20 words in 190 px columns of 12 pt lines: a 60 px box takes about three lines a column
    const v = await open(box(911, 20, 60, 'b', WORDS))
    const xs = await v.page.evaluate(() => {
      const el = document.querySelector('.de-slide-frame [data-top="911"]')!
      const range = document.createRange()
      range.selectNodeContents(el.querySelector('.de-txt')!)
      return { left: el.getBoundingClientRect().left, width: el.getBoundingClientRect().width, rects: [...range.getClientRects()].map((r) => r.left) }
    })
    expect(Math.min(...xs.rects)).toBeLessThan(xs.left + xs.width / 4)
    expect(Math.max(...xs.rects)).toBeGreaterThan(xs.left + xs.width / 2)
    expect(v.errors).toEqual([])
  })

  test('typing into a two-column box works, and the box being edited keeps its anchor', async () => {
    const v = await open(box(921, 20, 200, 'b', 'Typed here'))
    await v.page.locator('.de-slide-frame').first().getByText('Typed here').first().click()
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.type('Quarterly columns')
    const edit = await v.page.locator('.de-txt-edit').evaluate((e) => ({ text: e.textContent, bottom: e.lastElementChild!.getBoundingClientRect().bottom, shape: e.closest('[data-top]')!.getBoundingClientRect().bottom }))
    expect(edit.text).toBe('Quarterly columns')
    expect(Math.abs(edit.bottom - edit.shape)).toBeLessThan(2)
    await v.page.keyboard.press('Escape')
    await v.page.waitForFunction(() => document.querySelector('.de-slide-frame')?.textContent?.includes('Quarterly columns') && !document.querySelector('.de-txt-edit'))
    const { engine } = await openFile((await v.save()).bytes)
    expect(JSON.stringify(((await engine.call('pptx.slide', [0])) as any).els)).toContain('Quarterly columns')
    expect(v.errors).toEqual([])
  })

  test('the box being edited is the whole text box: a click on the part of it the text does not reach keeps on editing', async () => {
    const v = await open(box(931, 20, 200, 'b', 'Typed here'))
    await v.page.locator('.de-slide-frame').first().getByText('Typed here').first().click()
    const edit = v.page.locator('.de-txt-edit')
    await edit.waitFor()
    const shape = (await v.page.locator('.de-slide-frame [data-top="931"]').first().boundingBox())!
    // (the outline of the edited box is the shape's, not only its one line at the foot)
    expect(Math.abs((await edit.boundingBox())!.height - shape.height)).toBeLessThan(2)
    // above the text, where the box is blank: the text is still being edited, the caret at its start
    await v.page.mouse.click(shape.x + shape.width / 2, shape.y + 20)
    await v.page.keyboard.type('Now ')
    await v.page.waitForFunction(() => document.querySelector('.de-txt-edit')?.textContent === 'Now Typed here')
    expect(v.errors).toEqual([])
  })
})
