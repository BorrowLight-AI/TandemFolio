// @vitest-environment node
// Modified by TandemFolio contributors for real PDF.js document recovery coverage.
import { PDFArray, PDFDocument, PDFName, PDFRef } from 'pdf-lib'
import { expect, it } from 'vitest'
import { loadPdfJsForNodeEvidence } from '../../../tests/visual/pdfjs-node-bootstrap'
import { probePageGeometry } from '../src/renderer/page-probe'
import { buildSearchIndex, searchInIndex } from '../src/renderer/search'

it('opens and searches a real PDF with a broken middle page tree', async () => {
  const fixture = await PDFDocument.create()
  for (let i = 0; i < 3; i++) fixture.addPage([300 + i, 400]).drawText('Searchable page')
  const kids = fixture.catalog.Pages().lookup(PDFName.of('Kids'), PDFArray)
  // The subtree has a count and a missing page dictionary; page 3 is still addressable.
  kids.set(
    1,
    fixture.context.register(
      fixture.context.obj({
        Type: 'Pages',
        Count: 1,
        Kids: [PDFRef.of(999)],
        Parent: fixture.catalog.get(PDFName.of('Pages')),
      }),
    ),
  )
  const { getDocument } = await loadPdfJsForNodeEvidence()
  const task = getDocument({
    data: new Uint8Array(await fixture.save({ useObjectStreams: false })),
  })
  try {
    const doc = await task.promise
    const result = await probePageGeometry(doc)
    expect(result.failures.map((failure) => failure.page)).toEqual([2])
    expect(result.pages.map((page) => page.width)).toEqual([300, 300, 302])
    const hits = searchInIndex(await buildSearchIndex(doc), 'searchable')
    expect(hits.map((hit) => hit.pageIndex)).toEqual([0, 2])
  } finally {
    await task.destroy()
  }
})
