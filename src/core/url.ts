/** Link schemes a document may open; any other (javascript:, data:, vbscript:, file:…) is shown as plain text. */
const SAFE_SCHEMES = new Set(['http', 'https', 'mailto', 'tel', 'sms', 'ftp', 'ftps'])

/**
 * A document's link target, or undefined when following it could run code: web, mail, phone and FTP links, and
 * relative or in-document (`#bookmark`) targets are kept. The scheme is read the way a browser reads it.
 */
export function safeHref(href: string | null | undefined): string | undefined {
  if (!href) return undefined
  // A target read from HTML by a reader that knows the XML entities only may still hold others ("javascript&colon;…",
  // "&NewLine;javascript:…"), which whatever reads the link next (a Markdown renderer) turns into their characters.
  const plain = href.replace(/&(colon|newline|tab|#x[0-9a-f]+|#\d+);?/gi, (m, e: string) => {
    const k = e.toLowerCase()
    if (k === 'colon') return ':'
    if (k === 'newline') return '\n'
    if (k === 'tab') return '\t'
    const code = k[1] === 'x' ? parseInt(k.slice(2), 16) : parseInt(k.slice(1), 10)
    return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : m
  })
  // browsers drop leading / trailing controls and spaces, and tabs / newlines anywhere: "java\tscript:" is a script link
  const url = plain.replace(/^[\u0000- ]+|[\u0000- ]+$/g, '').replace(/[\t\n\r]/g, '')
  const scheme = /^([a-z][a-z0-9+.-]*):/i.exec(url)?.[1].toLowerCase()
  return !scheme || SAFE_SCHEMES.has(scheme) ? href : undefined
}

/** a web or mail address written in a text: where it is (`start` ≤ i < `end`), and the link it makes */
export interface TextLink {
  start: number
  end: number
  href: string
}

/** what may be an address: a scheme, a www. host, an e-mail address; what ends it is checked after (`trimLink`) */
const LINKISH = /\b(?:(?:https?|ftps?):\/\/[^\s<>"]+|www\.[^\s<>"]+|mailto:[^\s<>"]+|[\p{L}\p{N}._%+-]+@[\p{L}\p{N}-]+(?:\.[\p{L}\p{N}-]+)*\.\p{L}{2,}\b)/giu
/** the parts of an address a sentence puts after it: a stop, a comma, quotes */
const TRAILING = /[.,;:!?'"*_~]$/

const count = (s: string, ch: string) => s.split(ch).length - 1

/** an address without what the sentence around it put at its end: a stop, a bracket it opened before it */
function trimLink(s: string): string {
  for (;;) {
    const last = s[s.length - 1]
    if (TRAILING.test(last)) s = s.slice(0, -1)
    else if (last === ')' && count(s, ')') > count(s, '(')) s = s.slice(0, -1)
    else if (last === ']' && count(s, ']') > count(s, '[')) s = s.slice(0, -1)
    else if (last === '}' && count(s, '}') > count(s, '{')) s = s.slice(0, -1)
    else return s
  }
}

/**
 * The web and mail addresses a text holds, as a reader takes them: `https://…`, `ftp://…`, `www.…` (a web link),
 * `mailto:…` and `name@host.tld` (a mail link). What a sentence puts after one (a stop, a closing bracket it did not
 * open) is not part of it. At most `max` of them.
 */
export function findLinks(text: string, max = 20): TextLink[] {
  // (most texts have none: the look for them is skipped)
  if (!text || (text.indexOf(':') < 0 && text.indexOf('@') < 0 && !/www\./i.test(text))) return []
  const out: TextLink[] = []
  LINKISH.lastIndex = 0
  for (let m = LINKISH.exec(text); m && out.length < max; m = LINKISH.exec(text)) {
    const s = trimLink(m[0])
    const low = s.toLowerCase()
    let href: string
    if (/^(?:https?|ftps?):\/\//.test(low)) {
      // a host after the scheme
      if (!/^[a-z]+:\/\/[^/?#\s]/.test(low)) continue
      href = s
    } else if (low.startsWith('www.')) {
      // a host of two names at least after www.
      if (!/^www\.[^./?#\s]+\.[^./?#\s]/.test(low)) continue
      href = 'https://' + s
    } else if (low.startsWith('mailto:')) {
      if (s.length < 8) continue
      href = s
    } else href = 'mailto:' + s
    out.push({ start: m.index, end: m.index + s.length, href })
  }
  return out
}
