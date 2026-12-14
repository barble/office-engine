/**
 * Whether two records hold the same: the same value under every key either of them has, a key whose value is undefined
 * being no key, and records under a key compared the same way (the insertion a tracked deletion carries). Arrays and
 * other objects are the same only when they are one. Two runs of text join when they are alike in everything they
 * hold: a comparison that looked only at the keys of the first, after counting them, took `{ id: undefined, … }` for
 * `{ ins: {…}, … }`, and the join kept the first one's (a deletion of someone's insertion became a plain deletion).
 */
export function sameRecord(a: object | undefined, b: object | undefined): boolean {
  if (a === b) return true
  if (!a || !b) return !a && !b
  const x = a as Record<string, unknown>
  const y = b as Record<string, unknown>
  for (const k of Object.keys(x)) if (!sameValue(x[k], y[k])) return false
  for (const k of Object.keys(y)) if (!(k in x) && y[k] !== undefined) return false
  return true
}

const isRecord = (v: unknown): v is object => typeof v === 'object' && v !== null && !Array.isArray(v) && Object.getPrototypeOf(v) === Object.prototype

const sameValue = (u: unknown, v: unknown): boolean => u === v || (isRecord(u) && isRecord(v) && sameRecord(u, v))
