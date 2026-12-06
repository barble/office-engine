/** QA round 3: the keyboard after a dialog, a thumbnail, a sheet tab */
import { describe, expect, test } from 'bun:test'
import { docxParas, openFile, paraText, runsOf, useBrowser, viewer, xlsxSheet, type Viewer } from './harness'

useBrowser()

const active = (v: Viewer) =>
  v.page.evaluate(() => {
    const a = document.activeElement as HTMLElement | null
    return { tag: a?.tagName ?? '', inDialog: !!a?.closest('.de-dialog'), inViewer: !!a?.closest('.de-root'), cls: a?.className ?? '' }
  })
const saves = async (v: Viewer) => (await v.events('save')).length

describe('QA 3: a dialog keeps the keyboard and gives it back', () => {
  test('Tab stays inside the dialog; Escape closes it; the document has the focus again and Ctrl+S saves', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.selectText('Quarterly Report')
    await v.page.keyboard.press('Control+k')
    await v.page.locator('.de-dialog').waitFor()
    for (let i = 0; i < 12; i++) {
      await v.page.keyboard.press(i % 3 === 2 ? 'Shift+Tab' : 'Tab')
      expect((await active(v)).inDialog).toBe(true)
    }
    await v.page.keyboard.press('Escape')
    await v.page.locator('.de-dialog').waitFor({ state: 'detached' })
    await v.page.waitForTimeout(100)
    const a = await active(v)
    expect(a.inViewer).toBe(true)
    expect(a.tag).not.toBe('BODY')
    const n = await saves(v)
    await v.page.keyboard.press('Control+s')
    await v.waitEvent('save', n + 1)
    // and typing goes on in the document
    await v.selectText('Quarterly Report', 'end')
    await v.page.keyboard.press('Control+k')
    await v.page.locator('.de-dialog').waitFor()
    await v.page.keyboard.press('Escape')
    await v.page.locator('.de-dialog').waitFor({ state: 'detached' })
    await v.page.waitForTimeout(100)
    await v.page.keyboard.type('!')
    await v.page.waitForTimeout(200)
    expect(await v.page.locator('.de-page-inner').first().innerText()).toContain('Quarterly Report!')
    expect(v.errors).toEqual([])
  })
})

describe('QA 3: presentations', () => {
  test('after a click on a thumbnail the slides have the keyboard: Ctrl+S saves', async () => {
    const v = await viewer({ src: 'samples/sample.pptx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.page.locator('.de-thumb').nth(2).click()
    await v.page.waitForTimeout(200)
    expect((await active(v)).cls).toContain('de-scroll')
    const n = await saves(v)
    await v.page.keyboard.press('Control+s')
    await v.waitEvent('save', n + 1)
    expect(v.errors).toEqual([])
  })

  test('a new text box takes what is typed next', async () => {
    const v = await viewer({ src: 'samples/sample.pptx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.pick('Insert', 'Text box')
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.waitForTimeout(200)
    await v.page.keyboard.type('Hello box')
    await v.page.keyboard.press('Escape')
    await v.page.waitForTimeout(300)
    const { engine } = await openFile((await v.save()).bytes)
    const texts = ((await engine.call('pptx.slide', [0])) as any).els.map((e: any) => (e.text?.paras ?? []).map((p: any) => p.runs.map((r: any) => r.text).join('')).join('|'))
    expect(texts).toContain('Hello box')
    expect(v.errors).toEqual([])
  })
})

describe('QA 3: spreadsheets', () => {
  test('Ctrl+S saves with the focus on a sheet tab', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.typeCell('J10', 'x')
    await v.page.locator('.de-tab[role=tab]').first().focus()
    const n = await saves(v)
    await v.page.keyboard.press('Control+s')
    await v.waitEvent('save', n + 1)
    expect(v.errors).toEqual([])
  })
})

describe('a click on Save leaves the keyboard in the document', () => {
  test('a document: the caret stays, Ctrl/⌘+Z undoes the typing just saved', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.selectText('Quarterly Report', 'end')
    await v.page.keyboard.type('XYZ')
    await v.page.waitForTimeout(200)
    await v.save()
    expect((await active(v)).cls).toContain('de-pages')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(200)
    expect(await v.pagesText()).not.toContain('Quarterly ReportXYZ')
    expect(v.errors).toEqual([])
  })

  test('a document: a word an IME is still composing is in the file saved, and the typing goes on after it', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.selectText('Quarterly Report', 'end')
    await v.page.keyboard.type(' ab')
    await v.page.waitForTimeout(200)
    // Telex half way through a word: "việ" is still underlined when Save is clicked
    const cdp = await v.page.context().newCDPSession(v.page)
    await cdp.send('Input.imeSetComposition', { text: 'việ', selectionStart: 3, selectionEnd: 3 })
    await v.page.waitForTimeout(200)
    const lines = (await docxParas((await v.save()).bytes)).map(paraText)
    expect(lines).toContain('Quarterly Report abviệ')
    expect((await active(v)).cls).toContain('de-pages')
    await v.page.keyboard.type('t')
    await v.page.waitForTimeout(200)
    expect(await v.pagesText()).toContain('Quarterly Report abviệt')
    expect(v.errors).toEqual([])
  })

  test('a document: a font size typed in the toolbar, with no Enter, is in the file saved', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.selectText('Quarterly Report')
    const size = v.page.locator('.de-size-input')
    await size.click()
    await size.fill('31')
    const runs = (await docxParas((await v.save()).bytes)).flatMap(runsOf)
    expect(runs.find((r) => r.text.includes('Quarterly Report'))?.s.sz).toBe(31)
    expect(v.errors).toEqual([])
  })

  test('a sheet: the grid keeps the focus, Ctrl/⌘+Z takes the cell back', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.typeCell('J10', 'saved')
    await v.save()
    expect((await active(v)).inViewer).toBe(true)
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(300)
    expect(await v.shown('J10')).toBe('')
    expect(v.errors).toEqual([])
  })

  test('a sheet: a cell still being typed in, in the cell or the formula bar, is written into the file saved', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    // no Enter: the edit is still open when Save is clicked
    await v.clickCell('J10')
    await v.page.keyboard.type('typed, then Save')
    expect((await xlsxSheet((await v.save()).bytes)).cell('J10')).toBe('typed, then Save')
    expect((await active(v)).inViewer).toBe(true)
    await v.clickCell('J11')
    await v.page.locator('.de-fx-input').click()
    await v.page.keyboard.type('in the bar, then Save')
    const s = await xlsxSheet((await v.save()).bytes)
    expect(s.cell('J10')).toBe('typed, then Save')
    expect(s.cell('J11')).toBe('in the bar, then Save')
    // the edit is closed: Ctrl/⌘+Z takes the last cell back
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForTimeout(300)
    expect(await v.shown('J11')).toBe('')
    expect(v.errors).toEqual([])
  })

  test('a sheet: a sheet name still being typed is the one saved', async () => {
    const v = await viewer({ src: 'samples/sample.xlsx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.page.locator('.de-tab').filter({ hasText: 'Sales' }).dblclick()
    await v.page.locator('.de-tab-input').waitFor()
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.type('Renamed')
    expect((await xlsxSheet((await v.save()).bytes)).names).toEqual(['Renamed', 'Notes', 'Data'])
    expect(v.errors).toEqual([])
  })

  test('slides: Ctrl/⌘+Z takes back the text typed in a shape', async () => {
    const v = await viewer({ src: 'samples/sample.pptx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    const slide = v.page.locator('.de-slide-frame').first()
    await slide.getByText('office-engine').first().click()
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.keyboard.press('ControlOrMeta+a')
    await v.page.keyboard.type('Saved title')
    await v.page.keyboard.press('Escape')
    await v.page.keyboard.press('Escape')
    await v.page.waitForTimeout(300)
    await v.save()
    expect((await active(v)).cls).toContain('de-scroll')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.page.waitForFunction(() => !document.querySelector('.de-slide-frame')?.textContent?.includes('Saved title'))
    expect(await slide.innerText()).toContain('office-engine')
    expect(v.errors).toEqual([])
  })

  test('saving: the button is shown as busy but keeps a keyboard focus it had', async () => {
    const v = await viewer({ src: 'samples/sample.docx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.selectText('Quarterly Report', 'end')
    await v.page.keyboard.type('!')
    await v.page.waitForTimeout(200)
    const button = v.barButton('Save')
    await button.focus()
    const n = await saves(v)
    await v.page.keyboard.press('Enter')
    await v.waitEvent('save', n + 1)
    await v.page.waitForTimeout(100)
    const a = await active(v)
    expect(a.tag).toBe('BUTTON')
    expect(a.inViewer).toBe(true)
    expect(v.errors).toEqual([])
  })
})
