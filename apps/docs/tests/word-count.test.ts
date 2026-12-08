/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import { describe, expect, it } from 'vitest'
import { asianCharCount, countWords, nonAsianWordCount } from '../src/renderer/word-count'

describe('word count CJK rule', () => {
  it('counts asian chars one by one, punctuation included', () => {
    expect(asianCharCount('深圳市人民政府')).toBe(7)
    expect(asianCharCount('残疾预防，从我做起。')).toBe(10)
    expect(asianCharCount('（市残联、市卫生健康委）')).toBe(12)
    expect(asianCharCount('ひらがなカタカナ')).toBe(8)
    expect(asianCharCount('한국어')).toBe(3)
  })

  it('counts non-asian words by word, not by character', () => {
    expect(nonAsianWordCount('hello world')).toBe(2)
    expect(nonAsianWordCount("it's a state-of-the-art plan")).toBe(4)
    expect(nonAsianWordCount('2026年8月2日')).toBe(3)
    expect(nonAsianWordCount('深圳市')).toBe(0)
  })

  it('Words = asian chars + non-asian words (Word parity)', () => {
    const text = '按照 WHO 的要求，2025 年底前完成。'
    // 12 asian chars (incl. the fullwidth comma and period); non-asian words "WHO" + "2025" = 2
    expect(asianCharCount(text)).toBe(12)
    expect(nonAsianWordCount(text)).toBe(2)
    expect(countWords(text)).toBe(14)
  })

  it('half-width digits/latin embedded in CJK are words, full-width punctuation is a char', () => {
    expect(countWords('第1章：GenOffice 使用指南')).toBe(9)
    // 7 asian chars (incl. the fullwidth colon) + "1" and "GenOffice" as 2 words
  })
})

it('counts multilingual words and separates Latin words joined by a CJK character', () => {
  expect(countWords('три слова الآن')).toBe(3)
  expect(countWords('one中two')).toBe(3)
  expect(asianCharCount('中…文')).toBe(3)
})

it('includes inline equations, ruby base text and nested table cells in the mounted document count', async () => {
  const { Editor } = await import('@tiptap/core')
  const { editorExtensions } = await import('../src/renderer/editor/extensions')
  const { documentTextForWordCount } = await import('../src/renderer/word-count')
  const editor = new Editor({ element: document.createElement('div'), extensions: editorExtensions, content: {
    type: 'doc', content: [
      { type: 'docParagraph', content: [
        { type: 'docInlineMath', attrs: { text: 'equation' } },
        { type: 'text', text: ' ' },
        { type: 'docRuby', attrs: { base: '漢字', rt: 'かんじ' } },
      ] },
      { type: 'docTable', content: [{type: 'docTableRow', content: [{type: 'docTableCell', content: [
        {type: 'docParagraph', content: [{ type: 'text', text: 'outer' }]},
        {type: 'docNestedTable', attrs: { model: {rows: [[{ paras: ['inner text'], nestedTables: [{rows: [[{paras: ['deep text']}]]}]}]]}}},
      ]}]}]},
    ],
  } })
  try {
    const visible = documentTextForWordCount(editor.state.doc)
    expect(visible).toContain('equation')
    expect(visible).toContain('漢字')
    expect(visible).not.toContain('かんじ')
    expect(visible).toContain('deep text')
    expect(countWords(visible)).toBe(8)
  } finally { editor.destroy() }
})
