/**
 * File → Print of a PDF file: the file itself, printed by the browser's own PDF viewer in a hidden frame, so what is
 * printed (or saved as PDF from the print dialog) is the file as it is, its text still text. Where the browser will not
 * print the frame (its PDF viewer is another origin, or there is none), the file opens in a new tab, to be printed there.
 */

let frame: HTMLIFrameElement | null = null
let frameUrl: string | null = null

function dispose() {
  frame?.remove()
  if (frameUrl) URL.revokeObjectURL(frameUrl)
  frame = null
  frameUrl = null
}

export async function printPdf(file: Blob): Promise<void> {
  dispose()
  const url = URL.createObjectURL(file.type === 'application/pdf' ? file : new Blob([file], { type: 'application/pdf' }))
  const f = document.createElement('iframe')
  f.setAttribute('aria-hidden', 'true')
  f.tabIndex = -1
  // (not display: none, which some browsers do not load or print)
  f.style.cssText = 'position:fixed;right:0;bottom:0;width:1px;height:1px;border:0;opacity:0;pointer-events:none'
  frame = f
  frameUrl = url
  await new Promise<void>((resolve) => {
    const done = () => resolve()
    f.addEventListener('load', done, { once: true })
    // a browser that shows PDF files in no frame never says it loaded
    setTimeout(done, 5000)
    f.src = url
    document.body.appendChild(f)
  })
  if (frame !== f) return
  try {
    const w = f.contentWindow
    if (!w) throw new Error('no frame')
    w.focus()
    w.print()
  } catch {
    window.open(url, '_blank', 'noopener')
  }
  // the frame stays until the next print (a print dialog may still read it); the page going away takes it along
}
