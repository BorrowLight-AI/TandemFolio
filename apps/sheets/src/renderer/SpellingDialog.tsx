// Modified by TandemFolio contributors for the mounted browser workbook and local dictionary.
import { useEffect, useMemo, useState, useSyncExternalStore } from 'react'
import { useI18n } from './i18n/locale'
import {
  checkWorkbookSpelling,
  replaceAllWorkbookSpelling,
  replaceWorkbookSpelling,
  spellingLanguage,
  spellingSuggestions,
  type SpellFinding,
} from './spell-check'
import type { LazyWorkbookState, UniverRuntime } from './univer-state'
import {
  clearCellSpellingIgnores,
  ignoreSpelling,
  learnSpelling,
  spellingRevision,
  subscribeSpelling,
} from './spellcheck-pref'

export function SpellingDialog({
  runtime,
  state,
  close,
}: {
  runtime: UniverRuntime
  state: LazyWorkbookState
  close(): void
}) {
  const { t, lang } = useI18n()
  const [offset, setOffset] = useState(0)
  const [change, refresh] = useState(0)
  const [selected, select] = useState<SpellFinding | null>(null)
  const [message, setMessage] = useState('')
  const workbook = useMemo(() => runtime.univerAPI.getActiveWorkbook()!, [runtime, state])
  const reviewRevision = useSyncExternalStore(subscribeSpelling, spellingRevision)
  const pageSize = 25
  const page = useMemo(
    () => checkWorkbookSpelling(workbook, state, { offset, limit: pageSize }),
    [workbook, state, offset, change, reviewRevision],
  )
  useEffect(() => {
    if (offset && offset >= page.total) setOffset(0)
  }, [offset, page.total])
  const active =
    selected &&
    page.findings.find(
      (row) =>
        row.sheet === selected.sheet &&
        row.address === selected.address &&
        row.word === selected.word,
    )
  const suggestions = useMemo(
    () => (active ? spellingSuggestions(active.word) : []),
    [active?.word],
  )
  useEffect(() => {
    let frame = 0
    const events = runtime.univerAPI.addEvent(runtime.univerAPI.Event.CommandExecuted, (event) => {
      if (!event.id.startsWith('sheet.mutation.')) return
      cancelAnimationFrame(frame)
      frame = requestAnimationFrame(() => refresh((version) => version + 1))
    })
    return () => {
      events.dispose()
      cancelAnimationFrame(frame)
    }
  }, [runtime])
  const correct = (finding: SpellFinding, replacement: string, all = false) => {
    try {
      const sheet = workbook.getSheetByName(finding.sheet)
      if (!sheet) return
      if (all) replaceAllWorkbookSpelling(runtime, state, finding.word, replacement)
      else
        replaceWorkbookSpelling(runtime, state, sheet, finding.address, finding.word, replacement)
      setMessage('')
      select(null)
      setOffset(0)
      refresh((version) => version + 1)
    } catch (error) {
      setMessage(error instanceof Error ? error.message : String(error))
    }
  }
  return (
    <aside
      className="xlsx-comments-pane xlsx-spelling-pane"
      role="dialog"
      aria-label={t('appSpelling')}
      onKeyDown={(event) => {
        if (event.key === 'Escape') {
          event.stopPropagation()
          close()
        }
      }}
    >
      <header>
        <h2>{t('appSpelling')}</h2>
        <button type="button" onClick={close} aria-label={t('dlgClose')}>
          ×
        </button>
      </header>
      <p>{new Intl.DisplayNames([lang], { type: 'language' }).of(spellingLanguage)}</p>
      <p role="status">
        {page.total ? t('appSpellFindings', { count: String(page.total) }) : t('appSpellNone')}
        {page.loadedOnly && t('appLoadedRegionOnly')} {page.truncated && t('appSpellTruncated')}
      </p>
      {page.findings.map((row) => (
        <button
          className="xlsx-spelling-finding"
          key={JSON.stringify([row.sheet, row.address, row.word])}
          aria-pressed={row === active}
          onClick={() => {
            const sheet = workbook.getSheetByName(row.sheet)
            if (sheet) {
              workbook.setActiveSheet(sheet)
              sheet.getRange(row.address).activate()
            }
            setMessage('')
            select(row)
          }}
        >
          {row.sheet}!{row.address}　{row.word}
        </button>
      ))}
      {active && (
        <section>
          {suggestions.length
            ? suggestions.map((word) => (
                <button key={word} onClick={() => correct(active, word)}>
                  {word}
                </button>
              ))
            : t('appSpellNoSuggestions')}
          {suggestions[0] && (
            <button onClick={() => correct(active, suggestions[0]!, true)}>
              {t('appSpellReplaceAll', { suggestion: suggestions[0] })}
            </button>
          )}
          <button
            onClick={() =>
              ignoreSpelling(workbook, active.word, 'cell', active.sheet, active.address)
            }
          >
            {t('appSpellIgnore')}
          </button>
          <button onClick={() => ignoreSpelling(workbook, active.word, 'workbook')}>
            {t('appSpellIgnoreAll')}
          </button>
          <button onClick={() => learnSpelling(active.word)}>{t('appSpellLearn')}</button>
        </section>
      )}
      {message && <p role="alert">{message}</p>}
      <footer>
        {offset > 0 && (
          <button onClick={() => setOffset(Math.max(0, offset - pageSize))}>
            {t('appPrevious')}
          </button>
        )}
        {page.nextOffset !== null && (
          <button onClick={() => setOffset(page.nextOffset!)}>{t('appNext')}</button>
        )}
        <button
          onClick={() => {
            setOffset(0)
            select(null)
            clearCellSpellingIgnores()
          }}
        >
          {t('appSpellRecheck')}
        </button>
      </footer>
    </aside>
  )
}
