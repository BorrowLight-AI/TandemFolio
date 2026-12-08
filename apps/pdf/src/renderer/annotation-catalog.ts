// Modified by TandemFolio contributors for comments attached to saved PDF text markups.
import { annotationGeometryMatches } from '../shared/annotation-geometry'
import type { AnnotDeleteInput } from '../shared/ipc'
import type { PDFDocumentProxy } from 'pdfjs-dist'
import { MARKUP_TYPE_BY_ANNOT, type SavedMarkupAnnot } from './edit-state'
import { toSavedNote, type PdfJsAnnotData, type SavedNoteAnnot } from './note-threads'

export interface PageSavedAnnots {
  markups: SavedMarkupAnnot[]
  notes: SavedNoteAnnot[]
}

/**
 * Saved markup + note annotations of one page, read straight from pdf.js.
 * Single source for both the lazy visible-page cache and external command consumers (which
 * need arbitrary pages, not just the ones scrolled into view).
 */
export async function loadSavedAnnots(
  doc: PDFDocumentProxy,
  origIdx: number,
): Promise<PageSavedAnnots> {
  try {
    const page = await doc.getPage(origIdx + 1)
    const annots = (await page.getAnnotations()) as (PdfJsAnnotData & {
      quadPoints?: Float32Array | null
    })[]
    const markups = annots.flatMap<SavedMarkupAnnot>((a) => {
      const shape = a.annotationType === 7 ? 'polygon' : a.annotationType === 14 ? 'caret' : null
      const type = shape ?? MARKUP_TYPE_BY_ANNOT[a.annotationType]
      // Only ref-backed annots can be addressed for deletion (id "123R" → object 123)
      const objNum = /^(\d+)R$/.exec(a.id)
      if (!type || !objNum || a.rect.length !== 4 || !a.rect.every(Number.isFinite)) return []
      const quads: number[][] = []
      if (shape) {
        const [x1, y1, x2, y2] = a.rect as [number, number, number, number]
        quads.push([x1, y2, x2, y2, x1, y1, x2, y1])
      } else {
        if (!a.quadPoints || a.quadPoints.length < 8) return []
        for (let q = 0; q + 8 <= a.quadPoints.length; q += 8)
          quads.push([...a.quadPoints.slice(q, q + 8)])
      }
      return [
        {
          pageIndex: origIdx,
          objNum: Number(objNum[1]),
          type,
          quads,
          contents: a.contentsObj?.str ?? '',
          rect: [a.rect[0]!, a.rect[1]!, a.rect[2]!, a.rect[3]!] as [
            number,
            number,
            number,
            number,
          ],
        },
      ]
    })
    const notes = annots.flatMap((a) => {
      const note = toSavedNote(a, origIdx)
      return note ? [note] : []
    })
    return { markups, notes }
  } catch {
    return { markups: [], notes: [] } // page unreadable; no saved annotations to offer
  }
}

/** Preserve the file’s object, subtype and precise markup geometry through a save/reload. */
export function savedAnnotationTarget(annot: SavedNoteAnnot | SavedMarkupAnnot): AnnotDeleteInput {
  return {
    pageIndex: annot.pageIndex,
    objNum: annot.objNum,
    subtype: annot.type,
    rect: annot.rect,
    contents: annot.contents,
    quadPoints:
      'quads' in annot
        ? annot.type === 'caret' || annot.type === 'polygon'
          ? undefined
          : annot.quads.flat()
        : annot.quadPoints,
  }
}

export function findSavedAnnotation<T extends SavedNoteAnnot | SavedMarkupAnnot>(
  annotations: readonly T[],
  target: AnnotDeleteInput,
): T | undefined {
  return annotations.find((annotation) => {
    if (
      annotation.pageIndex !== target.pageIndex ||
      annotation.objNum !== target.objNum ||
      annotation.type !== target.subtype ||
      (target.contents !== undefined && annotation.contents !== target.contents)
    )
      return false
    return annotationGeometryMatches(savedAnnotationTarget(annotation), target, annotation.type)
  })
}
