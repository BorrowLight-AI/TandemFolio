/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import { useState } from 'react'
import {
  TIMELINE_LEVELS, monthKeyParts, timelineCalendarRange, timelinePeriodDates, timelinePeriodKey,
  type CalendarRange, type MonthKey, type TimelineLevel, type TimelineMember, type TimelineRange,
} from '../domain/pivot-timeline'
import { useI18n } from './i18n/locale'

/// Timeline: a native date-range filter bound to one pivot date
/// field. Like slicers it drives the pivot's hidden entries (applyPivotSlicer)
/// and saves its native x15 control through the workbook journal.

export interface TimelineUiState {
  readonly id: string
  readonly sheetId: string
  /// Bound pivot part path (fileMeta.pivotTables[].path).
  readonly pivotPath: string
  readonly pivotPaths?: readonly string[] | undefined
  /// Cache-field index and display name of the filtered date field.
  readonly field: number
  readonly fieldName: string
  readonly caption?: string
  readonly name?: string
  readonly partPath?: string
  readonly cachePath?: string
  readonly cacheName?: string
  readonly members: readonly TimelineMember[]
  readonly minMonth: MonthKey
  readonly maxMonth: MonthKey
  readonly dateBounds?: CalendarRange | undefined
  readonly level?: TimelineLevel | undefined
  readonly selectionLevel?: TimelineLevel | undefined
  readonly range: TimelineRange | null
}

function monthLabel(key: MonthKey): string {
  const { year, month } = monthKeyParts(key)
  return `${year}-${String(month).padStart(2, '0')}`
}

/// Field picker when creating a timeline: lists the pivot's date fields.
export function TimelineFieldPicker({
  fields,
  onPick,
  onClose,
}: {
  readonly fields: readonly { readonly field: number; readonly name: string }[]
  /// Returns an error message; null = created successfully (the caller closes
  /// the dialog).
  readonly onPick: (field: number) => string | null
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog slicer-picker"
        role="dialog"
        aria-label={t('dlgTimelineInsertTitle')}
        onClick={(event) => event.stopPropagation()}
      >
        <header>{t('dlgTimelineInsertTitle')}</header>
        <p className="dialog-note">{t('dlgTimelinePickNote')}</p>
        <div className="slicer-picker-fields">
          {fields.map((entry) => (
            <button
              key={entry.field}
              className="slicer-picker-field"
              onClick={() => {
                if (onPick(entry.field) === null) onClose()
              }}
            >
              {entry.name}
            </button>
          ))}
        </div>
        <div className="dialog-actions">
          <button className="secondary" onClick={onClose}>
            {t('dlgCancel')}
          </button>
        </div>
      </div>
    </div>
  )
}

interface PanelActions {
  readonly onChange: (id: string, range?: TimelineRange | null, level?: TimelineLevel) => void
  readonly onRemove: (id: string) => void
  readonly connections: (panel: TimelineUiState) => React.ReactNode
}

export function TimelinePanels({ timelines, ...actions }: PanelActions & {
  readonly timelines: readonly TimelineUiState[]
}): React.JSX.Element | null {
  return timelines.length ? <>{timelines.map(timeline =>
    <TimelinePanel key={timeline.id} timeline={timeline} {...actions} />,
  )}</> : null
}

function TimelinePanel({ timeline, onChange, onRemove, connections }: PanelActions & { timeline: TimelineUiState }) {
  const { t, dateLocale } = useI18n()
  const [page, setPage] = useState<{ level: TimelineLevel; first: number } | null>(null)
  const level = timeline.level ?? 'month'
  const limits = timeline.dateBounds ?? timelineCalendarRange({ start: timeline.minMonth, end: timeline.maxMonth })
  const selection = timeline.range && timelineCalendarRange(timeline.range)
  const min = timelinePeriodKey(level, limits.start), max = timelinePeriodKey(level, limits.end)
  const size = 31
  const first = Math.max(min, Math.min(max - size + 1, page?.level === level ? page.first :
    timelinePeriodKey(level, selection?.start ?? limits.start)))
  const keys = Array.from({ length: Math.min(size, max - first + 1) }, (_, i) => first + i)
  const names = new Intl.DisplayNames(dateLocale, { type: 'dateTimeField' })
  const showing = selection ?? limits
  const label = (date: string) => level === 'month' && (timeline.selectionLevel ?? 'month') === 'month' ? date.slice(0, 7) : date
  const startLabel = label(showing.start), endLabel = label(showing.end)

  function pick(key: number, extend: boolean) {
    const dates = timelinePeriodDates(level, key)
    let start = dates.start < limits.start ? limits.start : dates.start
    let end = dates.end > limits.end ? limits.end : dates.end
    if (extend && selection) {
      if (selection.start < start) start = selection.start
      if (selection.end > end) end = selection.end
    }
    onChange(timeline.id, { start, end }, level)
  }

  return (
    <section className="slicer-panel timeline-panel" aria-label={t('dlgTimelineAria', { name: timeline.fieldName })}>
      <header>
        <span className="slicer-title" data-tip={timeline.pivotPath}>{timeline.caption ?? timeline.fieldName}</span>
        <select aria-label={t('dlgPivotGrouping')} value={level}
          onChange={event => { setPage(null); onChange(timeline.id, undefined, event.target.value as TimelineLevel) }}>
          {TIMELINE_LEVELS.map(unit => <option key={unit} value={unit}>{names.of(unit)}</option>)}
        </select>
        <button className="slicer-clear" data-tip={t('dlgTimelineClear')} aria-label={t('dlgTimelineClear')}
          disabled={!selection} onClick={() => onChange(timeline.id, null, level)}>⧉</button>
        <button className="slicer-close" data-tip={t('dlgTimelineRemove')} aria-label={t('dlgTimelineRemove')}
          onClick={() => onRemove(timeline.id)}>×</button>
      </header>
      <div className="timeline-range">
        {startLabel === endLabel ? startLabel : startLabel + ' – ' + endLabel}
        {max - min + 1 > size && <span className="timeline-pages">
          <button aria-label={t('appPrevious')} disabled={first === min} onClick={() => setPage({ level, first: first - size })}>‹</button>
          <button aria-label={t('appNext')} disabled={first + size > max} onClick={() => setPage({ level, first: first + size })}>›</button>
        </span>}
      </div>
      <div className="timeline-months">
        {keys.map(key => {
          const dates = timelinePeriodDates(level, key)
          const selected = !!selection && dates.end >= selection.start && dates.start <= selection.end
          const title = level === 'year' ? dates.start.slice(0, 4) : level === 'quarter'
            ? dates.start.slice(0, 4) + '-Q' + (key % 4 + 1) : level === 'month' ? monthLabel(key) : dates.start
          const compact = level === 'month' && monthKeyParts(key).month !== 1 ? String(monthKeyParts(key).month)
            : level === 'day' && !dates.start.endsWith('-01') ? dates.start.slice(-2) : title
          return <button key={key} className={selected ? 'timeline-month selected' : 'timeline-month'}
            aria-label={level === 'day' ? title : undefined} aria-pressed={selected} data-tip={title}
            onClick={event => pick(key, event.shiftKey)}>{compact}</button>
        })}
      </div>
      {connections(timeline)}
    </section>
  )
}
