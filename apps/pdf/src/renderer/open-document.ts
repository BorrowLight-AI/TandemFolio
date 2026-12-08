// Modified by TandemFolio contributors for the browser PDF form detection path.
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs'
import { DOC_OPTS } from './view-config'

export function loadPdfForView(bytes: Uint8Array, password?: string) {
  // PDF.js takes ownership of the supplied buffer when it starts its worker.
  return getDocument({ data: bytes.slice(), password, ...DOC_OPTS })
}
