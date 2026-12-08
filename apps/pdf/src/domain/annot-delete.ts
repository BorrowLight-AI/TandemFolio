// Modified by TandemFolio contributors for comments attached to saved PDF text markups.
import {
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFHexString,
  PDFName,
  PDFNumber,
  PDFRef,
  PDFString,
} from 'pdf-lib'
import { annotationGeometryMatches } from '../shared/annotation-geometry'
import type { AnnotDeleteInput } from '../shared/ipc'

const SUBTYPE: Record<AnnotDeleteInput['subtype'], string> = {
  highlight: 'Highlight',
  underline: 'Underline',
  strikeout: 'StrikeOut',
  squiggly: 'Squiggly',
  note: 'Text',
  caret: 'Caret',
  polygon: 'Polygon',
}
type AnnotationTarget = Omit<AnnotDeleteInput, 'pageIndex'>

function annotationIdentity(
  document: PDFDocument,
  annotations: PDFArray,
  index: number,
): {
  objectNumber: number | null
  subtype: string
  rect: number[]
  quadPoints?: number[]
  contents: string
} | null {
  const raw = annotations.get(index)
  const annotation = annotations.lookupMaybe(index, PDFDict)
  if (!annotation) return null
  const subtype = annotation.lookupMaybe(PDFName.of('Subtype'), PDFName)?.decodeText()
  const rect = annotation.lookupMaybe(PDFName.of('Rect'), PDFArray)
  if (!subtype || !rect) return null
  const quads = annotation.lookupMaybe(PDFName.of('QuadPoints'), PDFArray)
  return {
    objectNumber: raw instanceof PDFRef ? raw.objectNumber : null,
    subtype,
    ...(quads
      ? {
          quadPoints: quads
            .asArray()
            .map((entry) => document.context.lookup(entry, PDFNumber).asNumber()),
        }
      : {}),
    rect: rect.asArray().map((entry) => document.context.lookup(entry, PDFNumber).asNumber()),
    contents: (() => {
      const value = annotation.lookup(PDFName.of('Contents'))
      return value instanceof PDFString || value instanceof PDFHexString ? value.decodeText() : ''
    })(),
  }
}

function identityMatches(
  identity: NonNullable<ReturnType<typeof annotationIdentity>>,
  deletion: AnnotationTarget,
): boolean {
  return (
    identity.subtype === SUBTYPE[deletion.subtype] &&
    annotationGeometryMatches(identity, deletion, deletion.subtype) &&
    (deletion.contents === undefined || identity.contents === deletion.contents)
  )
}

function matchingIndex(
  document: PDFDocument,
  annotations: PDFArray,
  deletion: AnnotationTarget,
): number | null {
  const identities = Array.from({ length: annotations.size() }, (_, index) => ({
    index,
    identity: annotationIdentity(document, annotations, index),
  }))
  const guardedObject = identities.find(
    ({ identity }) =>
      identity?.objectNumber === deletion.objNum && identityMatches(identity, deletion),
  )
  if (guardedObject) return guardedObject.index
  const matches = identities.filter(
    ({ identity }) => identity !== null && identityMatches(identity, deletion),
  )
  return matches.length === 1 ? matches[0]!.index : null
}

/** Locate a saved comment for an in-place edit or a reply using the same identity as deletion. */
export function findSavedAnnotationRef(
  document: PDFDocument,
  annotations: PDFArray,
  target: AnnotationTarget,
): PDFRef | null {
  const index = matchingIndex(document, annotations, target)
  const reference = index === null ? null : annotations.get(index)
  return reference instanceof PDFRef ? reference : null
}

export async function applyAnnotDeletes(
  bytes: Uint8Array,
  deletions: AnnotDeleteInput[],
): Promise<Uint8Array> {
  if (deletions.length === 0) return bytes
  const document = await PDFDocument.load(bytes, { updateMetadata: false })
  let removed = 0
  for (const deletion of deletions) {
    const page = document.getPages()[deletion.pageIndex]
    if (!page) continue
    const annotations = page.node.lookupMaybe(PDFName.of('Annots'), PDFArray)
    if (!annotations) continue
    const index = matchingIndex(document, annotations, deletion)
    if (index === null) continue
    annotations.remove(index)
    removed += 1
  }
  return removed > 0 ? document.save({ useObjectStreams: false }) : bytes
}
