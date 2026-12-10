import { tsvCell } from '../../core/xlsx/clip'

/** the first table of an HTML clipboard as tab separated text (the page's text when it has none) */
export function htmlToTsv(html: string): string {
  // an inert document: nothing in it runs or loads
  const doc = new DOMParser().parseFromString(html, 'text/html')
  const text = (el: Element) => {
    const copy = el.cloneNode(true) as Element
    copy.querySelectorAll('br').forEach((b) => b.replaceWith('\n'))
    copy.querySelectorAll('style,script').forEach((x) => x.remove())
    return (copy.textContent ?? '').replace(/[ \t\r\f ]+/g, ' ').replace(/ ?\n ?/g, '\n').trim()
  }
  const table = doc.querySelector('table')
  if (!table) return text(doc.body)
  const lines: string[] = []
  /** rows below the one being read that a cell above still covers, by column */
  const covered: number[] = []
  for (const tr of Array.from(table.rows)) {
    const vals: string[] = []
    // (a cell over several rows keeps its column in those below: without this the cells after it stood a column left)
    const under = () => {
      while (covered[vals.length] > 0) {
        covered[vals.length]--
        vals.push('')
      }
    }
    for (const td of Array.from(tr.cells)) {
      under()
      const at = vals.length
      const across = Math.min(100, td.colSpan || 1)
      vals.push(tsvCell(text(td)))
      for (let i = 1; i < across; i++) vals.push('')
      const down = Math.min(10_000, td.rowSpan || 1)
      if (down > 1) for (let i = 0; i < across; i++) covered[at + i] = down - 1
    }
    under()
    lines.push(vals.join('\t'))
  }
  return lines.join('\n')
}
