// Modified by TandemFolio contributors from the GenOffice community attachments panel.
import { useEffect, useRef, useState } from 'react'
import type { PDFDocumentProxy } from 'pdfjs-dist'
import type { PdfAttachmentEdit } from '../shared/ipc'
import { attachmentCatalog, attachmentRows, type AttachmentCatalog } from './attachment-catalog'
import type { TFunc } from './i18n/locale'

function humanBytes(n: number): string {
  if (n < 1024) return `${n} B`
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`
  return `${(n / (1024 * 1024)).toFixed(1)} MB`
}

export function AttachmentsPanel({
  doc,
  edits,
  readOnly,
  t,
  onAdd,
  onExport,
  onToggle,
  onError,
}: {
  doc: PDFDocumentProxy
  edits: PdfAttachmentEdit[]
  readOnly: boolean
  t: TFunc
  onAdd: (file: File) => Promise<void>
  onExport: (name: string) => Promise<unknown>
  onToggle: (kind: 'remove' | 'restore', name: string) => Promise<void>
  onError: (message: string) => void
}) {
  const input = useRef<HTMLInputElement>(null)
  const [catalog, setCatalog] = useState<AttachmentCatalog | null>(null)
  const [error, setError] = useState('')
  useEffect(() => {
    let active = true
    setCatalog(null)
    setError('')
    attachmentCatalog(doc).then(
      (value) => {
        if (active) setCatalog(value)
      },
      (cause) => {
        if (active) setError(String(cause))
      },
    )
    return () => {
      active = false
    }
  }, [doc])
  const rows = catalog ? [...attachmentRows(catalog, edits).values()] : []
  const locked = readOnly || !catalog || !!catalog.editError
  const run = (action: Promise<unknown>) => {
    void action.catch((cause) => onError(cause instanceof Error ? cause.message : String(cause)))
  }
  return (
    <section className="pdf-attachments" aria-label={t('attachments')}>
      <button
        type="button"
        className="pdf-modal-btn primary pdf-attachments-add"
        disabled={locked}
        onClick={() => input.current?.click()}
      >
        {t('attachmentsAdd')}
      </button>
      <input
        type="file"
        hidden
        ref={input}
        onChange={(event) => {
          const file = event.currentTarget.files?.[0]
          event.currentTarget.value = ''
          if (file) run(onAdd(file))
        }}
      />
      {(error || (catalog?.editError && !readOnly)) && (
        <div role="status">{error || catalog?.editError}</div>
      )}
      {catalog && rows.length === 0 && (
        <div className="pdf-modal-hint">{t('attachmentsEmpty')}</div>
      )}
      <ul className="pdf-attachments-list">
        {rows.map((row) => (
          <li
            key={row.name}
            className={row.state === 'removed' ? 'pdf-attachment removing' : 'pdf-attachment'}
          >
            <div className="pdf-attachment-name" title={row.description || row.name}>
              <span>{row.fileName}</span>
              {row.state !== 'saved' && (
                <span className="pdf-attachment-tag">
                  {t(row.state === 'added' ? 'attachmentsPendingAdd' : 'attachmentsPendingRemove')}
                </span>
              )}
            </div>
            {row.size !== undefined && (
              <span className="pdf-attachment-size">{humanBytes(row.size)}</span>
            )}
            {row.state !== 'removed' && (
              <button
                type="button"
                className="rb-icon"
                aria-label={t('attachmentsExport')}
                title={t('attachmentsExport')}
                onClick={() => run(onExport(row.name))}
              >
                ↓
              </button>
            )}
            <button
              type="button"
              className="rb-icon"
              disabled={locked}
              aria-label={t(row.state === 'removed' ? 'attachmentsKeep' : 'attachmentsRemove')}
              title={t(row.state === 'removed' ? 'attachmentsKeep' : 'attachmentsRemove')}
              onClick={() =>
                run(onToggle(row.state === 'removed' ? 'restore' : 'remove', row.name))
              }
            >
              {row.state === 'removed' ? '↺' : '×'}
            </button>
          </li>
        ))}
      </ul>
    </section>
  )
}
