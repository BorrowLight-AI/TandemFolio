// Modified by TandemFolio contributors for section-aware Word comparison.
import { Fragment } from 'react'
import type { CompareEntry } from '../editor/compare'
import { summarize } from '../editor/compare'
import { useI18n } from '../i18n/locale'
import { IconCompare } from './icons'

/**
 * Review → Compare result pane: paragraph-level differences between the open
 * document and a chosen second file. Unchanged stretches collapse to a count.
 */
export function ComparePanel({
  otherName,
  entries,
  onClose,
}: {
  otherName: string
  entries: CompareEntry[]
  onClose: () => void
}) {
  const { t } = useI18n()
  const { added, removed, changed } = summarize(entries)
  const moved = entries.filter(e => e.kind === 'moved').length
  const sideText = (entry: CompareEntry, side: 'left' | 'right') => {
    if (!entry.reference || !entry.story) return entry[side] || t('appEmptyParagraph')
    const section = entry.story.sectionIndex
    return (entry.reference === 'ins') === (side === 'right')
      ? t('appCompareSection', { n: section + 1 })
      : t(section ? 'appContinueFromPrev' : 'ribbonNone')
  }
  const rows: Array<{ key: number; entry?: CompareEntry; sameCount?: number }> = []
  let sameRun = 0
  entries.forEach((entry, i) => {
    if (entry.kind === 'same') {
      sameRun++
      return
    }
    if (sameRun > 0) {
      rows.push({ key: rows.length, sameCount: sameRun })
      sameRun = 0
    }
    rows.push({ key: rows.length, entry })
    void i
  })
  if (sameRun > 0) rows.push({ key: rows.length, sameCount: sameRun })

  return (
    <aside className="comments-pane compare-pane">
      <div className="comments-pane-head">
        <span className="comments-pane-title">
          <IconCompare size={14} /> {t('appCompareResult')}
        </span>
        <button
          className="comments-pane-close"
          data-tip={t('appClose')}
          aria-label={t('appClose')}
          onClick={onClose}
        >
          ✕
        </button>
      </div>
      <div className="compare-meta">
        {t('appCompareWithPrefix')}
        <b>{otherName}</b>
        {t('appCompareStats', { added, removed, changed })}
        {moved > 0 && <> · {t('ribbonTcMoves')} {moved}</>}
      </div>
      <div className="comments-pane-list">
        {added + removed + changed + moved === 0 && (
          <div className="comments-empty">{t('appCompareIdentical')}</div>
        )}
        {rows.map((row) => (
          <Fragment key={row.key}>
            {row.sameCount !== undefined && (
              <div className="compare-same">{t('appCompareSameRun', { n: row.sameCount })}</div>
            )}
            {row.entry && (
              <div className={`compare-card compare-${row.entry.kind}`}>
                {row.entry.move && <small>{t('ribbonTcMoves')} · {row.entry.move.from + 1} → {row.entry.move.to + 1}</small>}
                {row.entry.note && <small>{t(row.entry.note.kind === 'footnote' ? 'ribbonGroupFootnotes' : 'appEndnotesLabel')} {row.entry.note.number}</small>}
                {row.entry.story && (
                  <small>
                    {t('appCompareSection', { n: row.entry.story.sectionIndex + 1 })} ·{' '}
                    {t(row.entry.story.kind === 'header' ? 'ribbonHeader' : 'ribbonFooter')} ·{' '}
                    {t(
                      row.entry.story.variant === 'default'
                        ? 'ribbonDefault'
                        : row.entry.story.variant === 'first'
                          ? 'appFirstPage'
                          : 'appEvenPage',
                    )}
                  </small>
                )}
                {row.entry.kind !== 'added' && row.entry.kind !== 'moved' && (
                  <div className="compare-left">
                    {row.entry.pictures?.left ? (
                      <img
                        src={row.entry.pictures.left}
                        alt={t('ribbonPicture')}
                        style={{ maxWidth: '100%', maxHeight: 72 }}
                      />
                    ) : (
                      sideText(row.entry, 'left')
                    )}
                  </div>
                )}
                {row.entry.kind !== 'removed' && (
                  <div className="compare-right">
                    {row.entry.pictures?.right ? (
                      <img
                        src={row.entry.pictures.right}
                        alt={t('ribbonPicture')}
                        style={{ maxWidth: '100%', maxHeight: 72 }}
                      />
                    ) : (
                      sideText(row.entry, 'right')
                    )}
                  </div>
                )}
              </div>
            )}
          </Fragment>
        ))}
      </div>
    </aside>
  )
}
