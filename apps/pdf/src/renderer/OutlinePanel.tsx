// Modified by TandemFolio contributors for mounted bookmark editing.
import { useState, type ReactElement } from 'react'
import type { BookmarkEdit } from '../shared/ipc'
import { useI18n } from './i18n/locale'

export interface OutlineNode {
  title: string
  bold?: boolean
  italic?: boolean
  dest?: unknown
  url?: string
  items?: OutlineNode[]
  addedPageIndex?: number
}

export function OutlinePanel({
  outline,
  onGoToDest,
  currentPageIndex,
  onGoToPage,
  onEdit,
  readOnly,
}: {
  outline: OutlineNode[]
  onGoToDest: (dest: unknown) => void
  currentPageIndex: number
  onGoToPage: (index: number) => void
  onEdit: (edit: BookmarkEdit) => void
  readOnly: boolean
}): ReactElement {
  const { t } = useI18n()
  const [draft, setDraft] = useState<{
    path?: number[]
    title: string
    original?: string
    pageIndex: number
  } | null>(null)
  const form = draft && !readOnly && (
    <form
      className="pdf-bookmark-form"
      onSubmit={(event) => {
        event.preventDefault()
        const title = draft.title.trim()
        if (!title) return
        onEdit(
          draft.path
            ? { kind: 'rename', path: draft.path, title, expectedTitle: draft.original }
            : { kind: 'add', title, pageIndex: draft.pageIndex },
        )
        setDraft(null)
      }}
    >
      <input
        autoFocus
        maxLength={4096}
        aria-label={t('propTitle')}
        value={draft.title}
        onChange={(event) => setDraft({ ...draft, title: event.target.value })}
        onKeyDown={(event) => {
          if (event.key === 'Escape') setDraft(null)
        }}
      />
      <button type="submit" disabled={!draft.title.trim()}>
        {t('ok')}
      </button>
      <button type="button" onClick={() => setDraft(null)}>
        {t('cancel')}
      </button>
    </form>
  )

  const items = (nodes: OutlineNode[], ancestors: number[]): ReactElement[] =>
    nodes.map((node, index) => {
      const path = [...ancestors, index]
      const id = path.join('.')
      return (
        <div key={id}>
          <div className="pdf-bookmark-row" style={{ paddingInlineStart: ancestors.length * 14 }}>
            <button
              className="pdf-outline-item"
              data-tip={node.title}
              style={{
                fontWeight: node.bold ? 600 : 400,
                fontStyle: node.italic ? 'italic' : 'normal',
              }}
              onClick={() => {
                if (node.addedPageIndex !== undefined) onGoToPage(node.addedPageIndex)
                else if (node.url) window.open(node.url, '_blank', 'noopener')
                else if (node.dest != null) onGoToDest(node.dest)
              }}
            >
              {node.title}
            </button>
            {!readOnly && (
              <>
                <button
                  type="button"
                  aria-label={t('bookmarkRename')}
                  title={t('bookmarkRename')}
                  onClick={() =>
                    setDraft({
                      path,
                      title: node.title,
                      original: node.title,
                      pageIndex: currentPageIndex,
                    })
                  }
                >
                  ✎
                </button>
                <button
                  type="button"
                  aria-label={t('bookmarkDelete')}
                  title={t('bookmarkDelete')}
                  onClick={() => {
                    setDraft(null)
                    onEdit({ kind: 'delete', path, expectedTitle: node.title })
                  }}
                >
                  ×
                </button>
              </>
            )}
          </div>
          {draft?.path?.join('.') === id && form}
          {node.items && items(node.items, path)}
        </div>
      )
    })
  return (
    <div className="pdf-outline">
      {!readOnly && (
        <button
          type="button"
          className="pdf-bookmark-add"
          disabled={currentPageIndex < 0}
          onClick={() => setDraft({ title: '', pageIndex: currentPageIndex })}
        >
          {t('bookmarkAdd')}
        </button>
      )}
      {draft && !draft.path && form}
      {items(outline, [])}
    </div>
  )
}
