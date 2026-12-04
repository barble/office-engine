import { describe, expect, test } from 'bun:test'
import { countWords } from '../src/react/docx/count'

describe('Word word count', () => {
  test('each Chinese character counts as a word', () => {
    expect(countWords('中文测试文档')).toBe(6)
  })

  test('Chinese separates Latin runs instead of merging them', () => {
    expect(countWords('中文abc中文')).toBe(5)
    expect(countWords('Revenue grew 24% 中文增长')).toBe(7)
  })

  test('punctuation and full-width spaces are not words', () => {
    expect(countWords('中文，测试。　abc')).toBe(5)
    expect(countWords('')).toBe(0)
    expect(countWords('...  ...')).toBe(0)
  })

  test('supplementary-plane ideographs count once each', () => {
    expect(countWords('𠀀𠀁')).toBe(2)
  })

  test('non-CJK text keeps the old whitespace rule', () => {
    expect(countWords('hello, world')).toBe(2)
    expect(countWords('one\ttwo\nthree')).toBe(3)
  })
})
