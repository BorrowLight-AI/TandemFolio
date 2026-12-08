// Modified by TandemFolio contributors for the mounted PDF viewer's page geometry.
import type { PDFDocumentProxy } from 'pdfjs-dist'
import type { PageSize } from './view-config'

export async function probePageGeometry(doc: PDFDocumentProxy) {
  const pages: (PageSize & { rotate: number })[] = []
  const failures: { page: number; message: string }[] = []
  let lastGood: PageSize & {rotate:number} = { width: 595, height: 842, rotate: 0 }
  for (let number = 1; number <= doc.numPages; number++) {
    try {
      const page = await doc.getPage(number)
      const viewport = page.getViewport({ scale: 1, rotation: 0 })
      lastGood = { width: viewport.width, height: viewport.height, rotate: page.rotate ?? 0,
        ...(page.view?.[0] ? {x0:page.view[0]} : {}), ...(page.view?.[1] ? {y0:page.view[1]} : {}),
        ...(page.userUnit && page.userUnit !== 1 ? {userUnit:page.userUnit} : {}),
      }
    } catch (error) {
      failures.push({
        page: number,
        message: error instanceof Error ? error.message : String(error),
      })
    }
    pages.push(lastGood)
  }
  return { pages, failures }
}
