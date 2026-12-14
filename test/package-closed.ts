/**
 * `assertPackageClosed(blob)`: an Office package after an edit must be closed under its relationships. No
 * relationship targets a part that is not there, no `r:id` in any XML part is missing from the part's relationships,
 * every part has a content type (and no content type names a part that is gone), and no part is out of reach of the
 * package root. With `original` (the file before the edit), the parts that were already out of reach there are left
 * alone: a tool that left a stray file in a package is not what a test of an edit is about.
 */
import { strFromU8, unzipSync } from 'fflate'

const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

export type Unzipped = Record<string, Uint8Array>

export async function unzipBlob(blob: Blob | Uint8Array): Promise<Unzipped> {
  return unzipSync(blob instanceof Uint8Array ? blob : new Uint8Array(await blob.arrayBuffer()))
}

const resolve = (base: string, target: string) => {
  if (target.startsWith('/')) return target.slice(1)
  const out = base ? base.split('/') : []
  for (const seg of target.split('/')) {
    if (seg === '..') out.pop()
    else if (seg && seg !== '.') out.push(seg)
  }
  return out.join('/')
}
const ownerOf = (rels: string) => {
  const m = /^(?:(.*)\/)?_rels\/(.*)\.rels$/.exec(rels)
  return m ? (m[1] ? m[1] + '/' : '') + m[2] : undefined
}

interface Rel { id: string; target: string; type: string; external: boolean }
function relsOf(z: Unzipped, part: string): Rel[] {
  const d = part.lastIndexOf('/')
  const rp = (d < 0 ? '' : part.slice(0, d + 1)) + '_rels/' + part.slice(d + 1) + '.rels'
  if (!z[rp]) return []
  const out: Rel[] = []
  for (const m of strFromU8(z[rp]).matchAll(/<Relationship\b([^>]*)>/g)) {
    const a = (n: string) => new RegExp(`\\b${n}\\s*=\\s*"([^"]*)"`).exec(m[1])?.[1] ?? ''
    const external = a('TargetMode') === 'External'
    out.push({ id: a('Id'), type: a('Type'), external, target: external ? a('Target') : resolve(d < 0 ? '' : part.slice(0, d), a('Target')) })
  }
  return out
}

/** the parts reachable from the package root (lower-cased names) */
export function reachable(z: Unzipped, from: string[] = ['']): Set<string> {
  const byLower = new Map(Object.keys(z).map((k) => [k.toLowerCase(), k]))
  const seen = new Set<string>()
  const queue = [...from]
  while (queue.length) {
    for (const r of relsOf(z, queue.pop()!)) {
      const k = r.target.toLowerCase()
      if (r.external || seen.has(k) || !byLower.has(k)) continue
      seen.add(k)
      queue.push(byLower.get(k)!)
    }
  }
  return seen
}

/** the problems of the package (an empty list: it is closed) */
export function packageProblems(z: Unzipped, original?: Unzipped): string[] {
  const problems: string[] = []
  const lower = new Set(Object.keys(z).map((k) => k.toLowerCase()))
  const isRels = (p: string) => /(^|\/)_rels\/[^/]*\.rels$/.test(p)
  for (const p of Object.keys(z)) {
    if (isRels(p)) {
      const owner = ownerOf(p)!
      if (owner && !lower.has(owner.toLowerCase())) problems.push(`${p} belongs to ${owner}, which is not in the package`)
      for (const r of relsOf(z, owner)) if (!r.external && !lower.has(r.target.toLowerCase())) problems.push(`${owner}: ${r.id} targets ${r.target}, which is not in the package`)
      continue
    }
    // every id of the relationships' namespace the part's XML uses is one of its relationships
    if (/\.xml$/i.test(p) && p !== '[Content_Types].xml') {
      const xml = strFromU8(z[p])
      const prefixes = [...xml.matchAll(new RegExp(`xmlns:([\\w.-]+)\\s*=\\s*"${REL_NS}"`, 'g'))].map((m) => m[1])
      const ids = new Set(relsOf(z, p).map((r) => r.id))
      for (const px of prefixes) {
        for (const m of xml.matchAll(new RegExp(`\\b${px}:([\\w.-]+)\\s*=\\s*"([^"]*)"`, 'g'))) {
          if (!ids.has(m[2])) problems.push(`${p}: ${px}:${m[1]}="${m[2]}" is not one of its relationships`)
        }
      }
    }
  }
  // content types: a type for every part, and no override of a part that is gone
  const ct = z['[Content_Types].xml'] ? strFromU8(z['[Content_Types].xml']) : ''
  const defaults = new Set([...ct.matchAll(/<Default\b[^>]*\bExtension="([^"]*)"/g)].map((m) => m[1].toLowerCase()))
  const overrides = new Set([...ct.matchAll(/<Override\b[^>]*\bPartName="\/?([^"]*)"/g)].map((m) => m[1].toLowerCase()))
  for (const p of Object.keys(z)) {
    if (p === '[Content_Types].xml') continue
    if (!overrides.has(p.toLowerCase()) && !defaults.has((p.split('.').pop() ?? '').toLowerCase())) problems.push(`${p} has no content type`)
  }
  for (const o of overrides) if (!lower.has(o)) problems.push(`[Content_Types].xml: Override of ${o}, which is not in the package`)
  // reach: nothing left behind that the edit made unreachable
  // (what was out of reach in the original is left alone, and what it points at stays with it)
  const was = original ? reachable(original) : undefined
  const stray = original ? Object.keys(z).filter((p) => !isRels(p) && p !== '[Content_Types].xml' && Object.keys(original).some((o) => o.toLowerCase() === p.toLowerCase()) && !was!.has(p.toLowerCase())) : []
  const now = reachable(z, ['', ...stray])
  for (const p of Object.keys(z)) {
    const k = p.toLowerCase()
    if (isRels(p) || k === '[content_types].xml' || now.has(k) || stray.includes(p)) continue
    problems.push(`${p} is out of reach of the package root`)
  }
  return problems
}

export async function assertPackageClosed(blob: Blob | Uint8Array, original?: Blob | Uint8Array): Promise<void> {
  const problems = packageProblems(await unzipBlob(blob), original ? await unzipBlob(original) : undefined)
  if (problems.length) throw new Error('The package is not closed:\n  ' + problems.join('\n  '))
}
