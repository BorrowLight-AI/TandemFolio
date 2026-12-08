// Modified by TandemFolio contributors for browser handout layouts.
import { describe, expect, it } from 'vitest'
import { buildPrintDocumentHtml, parsePrintRange, printPageCount } from '../src/shared/print-html'

const srcs = (n: number) => Array.from({ length: n }, (_x, i) => `blob:img-${i}`)

describe('parsePrintRange', () => {
  it('parses singles, ranges and mixed separators, deduped and sorted', () => {
    expect(parsePrintRange('1,3,5-8', 10)).toEqual([0, 2, 4, 5, 6, 7])
    expect(parsePrintRange('3，1、2 5;4', 5)).toEqual([0, 1, 2, 3, 4])
    expect(parsePrintRange('2-4, 3', 5)).toEqual([1, 2, 3])
  })

  it('rejects empty, malformed, out-of-bounds and inverted input', () => {
    expect(parsePrintRange('', 5)).toBeNull()
    expect(parsePrintRange('a-b', 5)).toBeNull()
    expect(parsePrintRange('0-2', 5)).toBeNull()
    expect(parsePrintRange('4-2', 5)).toBeNull()
    expect(parsePrintRange('6', 5)).toBeNull()
  })
})

describe('printPageCount', () => {
  it('follows the per-page thumbnail count of each layout', () => {
    expect(printPageCount(7, 'full')).toBe(7)
    expect(printPageCount(7, 'notes')).toBe(7)
    expect(printPageCount(7, 'handout2')).toBe(4)
    expect(printPageCount(7, 'handout3')).toBe(3)
    expect(printPageCount(7, 'handout6')).toBe(2)
  })
})

describe('buildPrintDocumentHtml', () => {
  it('full layout sizes pages by the slide ratio and can frame slides', () => {
    const html = buildPrintDocumentHtml({ srcs: srcs(2), ratio: 16 / 9, layout: 'full' })
    expect(html).toContain('@page { size: 13.333in 7.5in; margin: 0; }')
    expect(html.match(/class="page"/g)).toHaveLength(2)
    expect(html).not.toContain('.page > img { border')

    const framed = buildPrintDocumentHtml({
      srcs: srcs(1),
      ratio: 16 / 9,
      layout: 'full',
      frame: true,
    })
    expect(framed).toContain('.page > img { border: 1px solid #bbb; }')
  })

  it('handouts use A4 and swap dimensions in landscape', () => {
    const portrait = buildPrintDocumentHtml({ srcs: srcs(5), ratio: 16 / 9, layout: 'handout6' })
    expect(portrait).toContain('@page { size: 8.27in 11.69in; margin: 0; }')
    expect(portrait).toContain('grid-template-columns: 1fr 1fr;')

    const landscape = buildPrintDocumentHtml({
      srcs: srcs(5),
      ratio: 16 / 9,
      layout: 'handout6',
      orientation: 'landscape',
    })
    expect(landscape).toContain('@page { size: 11.69in 8.27in; margin: 0; }')
    expect(landscape).toContain('grid-template-columns: 1fr 1fr 1fr;')
  })

  it('handout4 lays a 2×2 grid and handout9 a 3×3 grid', () => {
    const four = buildPrintDocumentHtml({ srcs: srcs(5), ratio: 16 / 9, layout: 'handout4' })
    expect(four).toContain(
      '.page.handout.h4 { display: grid; grid-auto-flow: row; grid-template-columns: 1fr 1fr; grid-template-rows: 1fr 1fr; }',
    )
    expect(four.match(/class="page handout h4"/g)).toHaveLength(2)
    expect(four.match(/class="cell"/g)).toHaveLength(5)

    const nine = buildPrintDocumentHtml({ srcs: srcs(10), ratio: 16 / 9, layout: 'handout9' })
    expect(nine).toContain(
      '.page.handout.h9 { display: grid; grid-auto-flow: row; grid-template-columns: 1fr 1fr 1fr; grid-template-rows: 1fr 1fr 1fr; }',
    )
    expect(nine.match(/class="page handout h9"/g)).toHaveLength(2)
    expect(nine.match(/class="cell"/g)).toHaveLength(10)
  })

  it('vertical order flows the grid down each column and stacks the landscape pair', () => {
    const sixVertical = buildPrintDocumentHtml({
      srcs: srcs(6),
      ratio: 16 / 9,
      layout: 'handout6',
      order: 'vertical',
    })
    expect(sixVertical).toContain('grid-auto-flow: column;')
    expect(sixVertical).toContain('grid-template-columns: 1fr 1fr;')

    const pairHorizontal = buildPrintDocumentHtml({
      srcs: srcs(2),
      ratio: 16 / 9,
      layout: 'handout2',
      orientation: 'landscape',
    })
    expect(pairHorizontal).toContain('grid-template-columns: 1fr 1fr; grid-template-rows: 1fr; }')
    const pairVertical = buildPrintDocumentHtml({
      srcs: srcs(2),
      ratio: 16 / 9,
      layout: 'handout2',
      orientation: 'landscape',
      order: 'vertical',
    })
    expect(pairVertical).toContain('grid-template-columns: 1fr; grid-template-rows: 1fr 1fr; }')
  })

  it('handout3 keeps its flex column of slide + ruled lines in both orientations', () => {
    for (const orientation of [undefined, 'landscape'] as const) {
      const html = buildPrintDocumentHtml({
        srcs: srcs(4),
        ratio: 16 / 9,
        layout: 'handout3',
        ...(orientation ? { orientation } : {}),
      })
      expect(html).toContain('.page.handout.h3 { display: flex; flex-direction: column; }')
      expect(html.match(/class="rules"/g)).toHaveLength(4)
      expect(html).not.toContain('grid-auto-flow')
    }
  })

  it('notes layout escapes note text and pairs it with each slide', () => {
    const html = buildPrintDocumentHtml({
      srcs: srcs(2),
      ratio: 4 / 3,
      layout: 'notes',
      notes: ['a < b\nnext', ''],
    })
    expect(html.match(/class="page notes"/g)).toHaveLength(2)
    expect(html).toContain('a &lt; b<br>next')
  })

  it('preview mode adds page badges with the total page count', () => {
    const html = buildPrintDocumentHtml({
      srcs: srcs(5),
      ratio: 16 / 9,
      layout: 'handout2',
      preview: true,
    })
    expect(html).toContain("content: counter(pg) ' / 3';")
    expect(html).toContain('counter-reset: pg;')
  })
})
