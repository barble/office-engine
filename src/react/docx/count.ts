/** Word counts CJK ideographs and kana as one word each; the rest is split on whitespace. */
const CJK = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]/u
const WS = /\s/u
const WORD = /[\p{L}\p{N}]/u

export function countWords(text: string): number {
  let n = 0
  let letters = false
  for (const ch of text) {
    if (CJK.test(ch)) {
      if (letters) n++
      n++
      letters = false
    } else if (WS.test(ch)) {
      if (letters) n++
      letters = false
    } else if (WORD.test(ch)) {
      letters = true
    }
  }
  return n + (letters ? 1 : 0)
}
