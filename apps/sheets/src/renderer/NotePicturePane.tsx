/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import { useEffect, useState } from 'react'
import { useI18n } from './i18n/locale'
import { notePicture } from './note-pictures'
import { isThreadNote } from './threaded-comments'
import type { UniverWorksheet } from './univer-state'

export function NotePicturePane({
  sessionId,
  sheet,
  address,
  apply,
  close,
}: {
  sessionId: string
  sheet: UniverWorksheet
  address: string
  apply(file: File | null): Promise<void>
  close(): void
}) {
  const { t } = useI18n()
  const cell = sheet.getRange(address).getNote() ?? null
  const picture = notePicture(cell)
  const path = picture?.kind === 'part' ? picture.mediaPath : null
  const [loaded, setLoaded] = useState<{ path: string; sessionId: string; url: string } | null>(
    null,
  )
  const [error, setError] = useState('')
  useEffect(() => {
    let current = true
    setError('')
    if (path) {
      void window.desktopApi
        .readWorkbookMedia({ sessionId, visualId: 'note-picture:' + path })
        .then(
          (media) => {
            if (current)
              setLoaded({ path, sessionId, url: `data:${media.mediaType};base64,${media.base64}` })
          },
          (err) => {
            if (current) setError(String(err))
          },
        )
    }
    return () => {
      current = false
    }
  }, [sessionId, path, address])
  const src =
    picture?.kind === 'inline'
      ? `data:${picture.mediaType};base64,${picture.base64}`
      : path && loaded?.path === path && loaded.sessionId === sessionId
        ? loaded.url
        : null
  async function choose(file: File | null) {
    try {
      await apply(file)
      setError('')
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err))
    }
  }
  return (
    <aside
      className="xlsx-comments-pane xlsx-note-picture-pane"
      aria-label={t('appNotePicturesToggle')}
    >
      <header>
        <h2>{t('appNotePicturesToggle')}</h2>
        <button aria-label={t('appClose')} onClick={close}>
          ×
        </button>
      </header>
      <h3>
        {sheet.getSheetName()} · {address}
      </h3>
      {src && picture && <img src={src} alt={picture.name} />}
      {cell && !isThreadNote(cell) && <p>{cell.note}</p>}
      {isThreadNote(cell) ? (
        <p>{t('appNoteCellHasThread')}</p>
      ) : (
        <>
          <label>
            {t('appNoteInsertPicture')}
            <input
              type="file"
              accept="image/png,image/jpeg,image/gif"
              onChange={(event) => {
                const file = event.target.files?.[0]
                event.target.value = ''
                if (file) void choose(file)
              }}
            />
          </label>
          {picture && (
            <button onClick={() => void choose(null)}>{t('appNotePictureRemove')}</button>
          )}
        </>
      )}
      {error && <p role="alert">{error}</p>}
    </aside>
  )
}
