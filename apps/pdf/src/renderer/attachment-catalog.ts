// Modified by TandemFolio contributors for the mounted PDF embedded-files panel.
import type { PDFDocumentProxy } from 'pdfjs-dist'
import { inspectAttachmentStorage } from '../domain/attachments'
import type { PdfAttachmentEdit } from '../shared/ipc'

export interface AttachmentRow {
  name: string
  fileName: string
  description: string
  size?: number
  state: 'saved' | 'added' | 'removed'
}

export interface AttachmentCatalog {
  rows: AttachmentRow[]
  editError?: string
}

const indexes = new WeakMap<PDFDocumentProxy, Promise<AttachmentCatalog>>()

async function readCatalog(doc: PDFDocumentProxy): Promise<AttachmentCatalog> {
  const files = await doc.getAttachments()
  let sizes = new Map<string, number>()
  let editError: string | undefined
  try {
    const bytes = await doc.getData()
    sizes = await inspectAttachmentStorage(
      bytes instanceof Uint8Array ? bytes : Uint8Array.from(bytes),
    )
  } catch (error) {
    editError = error instanceof Error ? error.message : 'The PDF attachment tree cannot be edited.'
  }
  const rows: AttachmentRow[] = []
  for (const [name, file] of files ?? []) {
    const size = file.content?.byteLength ?? sizes.get(name)
    rows.push({
      name,
      fileName: file.filename || name,
      description: file.description,
      state: 'saved',
      ...(size !== undefined ? { size } : {}),
    })
  }
  return { rows, editError }
}

export function attachmentCatalog(doc: PDFDocumentProxy) {
  let pending = indexes.get(doc)
  if (!pending) {
    pending = readCatalog(doc).catch((error) => {
      indexes.delete(doc)
      throw error
    })
    indexes.set(doc, pending)
  }
  return pending
}

export function attachmentRows(catalog: AttachmentCatalog, edits: readonly PdfAttachmentEdit[]) {
  const rows = new Map(catalog.rows.map((row) => [row.name, row]))
  for (const edit of edits) {
    if (edit.kind === 'add') {
      rows.set(edit.name, {
        name: edit.name,
        fileName: edit.name,
        description: edit.description ?? '',
        size: edit.data.byteLength,
        state: 'added',
      })
    } else {
      const row = rows.get(edit.name)
      if (row) rows.set(edit.name, { ...row, state: 'removed' })
    }
  }
  return rows
}

export async function downloadAttachment(
  doc: PDFDocumentProxy,
  row: AttachmentRow,
  edits: readonly PdfAttachmentEdit[],
) {
  const added =
    row.state === 'added' ? [...edits].reverse().find((edit) => edit.name === row.name) : undefined
  const bytes = added?.kind === 'add' ? added.data : await doc.getAttachmentContent(row.name)
  if (!bytes) throw new Error('The embedded file has no readable content.')
  const url = URL.createObjectURL(
    new Blob([Uint8Array.from(bytes)], { type: 'application/octet-stream' }),
  )
  const link = document.createElement('a')
  link.href = url
  link.download = row.fileName
  link.click()
  window.setTimeout(() => URL.revokeObjectURL(url), 1000)
  return { fileName: row.fileName, size: bytes.byteLength }
}
