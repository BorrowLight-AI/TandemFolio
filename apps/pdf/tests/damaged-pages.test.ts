// Modified by TandemFolio contributors for per-page recovery in the mounted viewer.
import type { PDFDocumentProxy } from 'pdfjs-dist'
import { expect, it } from 'vitest'
import { buildFormCatalog } from '../src/renderer/form-catalog'
import { probePageGeometry } from '../src/renderer/page-probe'
import { buildSearchIndex, searchInIndex } from '../src/renderer/search'

const doc = {
  numPages: 5,
  async getPage(number: number) {
    if ([1, 3].includes(number)) throw new Error('bad xref')
    return {
      rotate: number * 90,
      getViewport: () => ({ width: 800 + number, height: 900 }),
      getTextContent: async () => {
        if (number === 4) throw new Error('invalid text stream')
        return { items: [{ str: 'find', transform: [1, 0, 0, 1, 0, 10], width: 24, height: 12 }] }
      },
      getAnnotations: async () => [
        {
          id: 'field' + number,
          subtype: 'Widget',
          fieldType: 'Tx',
          fieldName: 'field' + number,
          rect: [1, 2, 50, 20],
        },
      ],
    }
  },
} as unknown as PDFDocumentProxy

it('uses A4 then the previous good geometry and records failed original page numbers', async () => {
  const { pages, failures } = await probePageGeometry(doc)
  expect(pages).toHaveLength(5)
  expect(pages[0]).toMatchObject({ width: 595, height: 842, rotate: 0 })
  expect(pages[2]).toEqual(pages[1])
  expect(pages[4]).toMatchObject({ width: 805, height: 900 })
  expect(failures.map((entry) => entry.page)).toEqual([1, 3])
})

it('retains original search hit indices after failed page and text stream reads', async () => {
  const index = await buildSearchIndex(doc)
  expect(index.map((page) => page.text)).toEqual(['', 'find', '', '', 'find'])
  expect(searchInIndex(index, 'find').map((hit) => hit.pageIndex)).toEqual([1, 4])
})

it('retains usable form fields on both sides of a failed page', async () => {
  const catalog = await buildFormCatalog(doc)
  expect(catalog.widgets.map((widget) => widget.pageIndex)).toEqual([1, 3, 4])
})
