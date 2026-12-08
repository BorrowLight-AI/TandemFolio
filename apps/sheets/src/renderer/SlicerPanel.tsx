// Modified by TandemFolio contributors: browser-host PivotChart and slicer integration.
import { useMemo, useState } from 'react'
import type { CachedOlapSlicer } from '../shared/desktop-api'
import { useI18n } from './i18n/locale'

/// Slicer: a visual filter control bound to one pivot dimension field. When
/// members are clicked, App writes the unselected members as the pivot's hidden
/// entries and recomputes (pivot-engine's applyPivotSlicer), matching how Excel
/// slicers drive pivotField hidden items.
///
/// Persistence: the panel materializes on save as xl/slicers/slicerN.xml +
/// xl/slicerCaches/slicerCacheN.xml (gateway xlsx-slicer); on open the
/// controls are restored from those parts carrying the file identity below,
/// so a re-save updates the parts in place instead of duplicating them.

export interface SlicerMember {
  /// fieldItems index (the member's entry position in the pivot cache, stable
  /// across layout growth).
  readonly member: number
  /// sharedItems index of the member — what slicerCache items/@x stores.
  readonly x: number
  readonly label: string
}

export interface SlicerUiState {
  readonly id: string
  readonly sheetId: string
  /// Bound pivot part path (fileMeta.pivotTables[].path).
  readonly pivotPath: string
  readonly pivotPaths?: readonly string[] | undefined
  /// Cache-field index and display name of the sliced field.
  readonly field: number
  readonly fieldName: string
  /// Header caption from the file: an Excel-authored caption can differ from
  /// the field name, and a rewrite must keep it. Absent for session controls
  /// (the field name is the default caption).
  readonly caption?: string
  readonly members: readonly SlicerMember[]
  /// Selected members (fieldItems indices); all selected = unfiltered.
  readonly selected: readonly number[]
  /// slicer@name — file identity from the restore (absent until the first
  /// save writes the parts).
  readonly name?: string
  readonly partPath?: string
  readonly cachePath?: string
  readonly cacheName?: string
}

/// Field picker when creating a slicer: lists the current pivot's dimension
/// fields (row/column/report filter).
export function SlicerFieldPicker({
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
        aria-label={t('dlgSlicerInsertTitle')}
        onClick={(event) => event.stopPropagation()}
      >
        <header>{t('dlgSlicerInsertTitle')}</header>
        <p className="dialog-note">{t('dlgSlicerPickNote')}</p>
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

export function ReportConnections({ options, connected, onChange }: {
  readonly options: readonly { path: string; label: string }[]
  readonly connected: readonly string[]
  readonly onChange: (paths: readonly string[]) => void
}) {
  const { t } = useI18n()
  if (options.length < 2) return null
  return <details className="report-connections">
    <summary>{t('dlgReportConnections')}</summary>
    {options.map(({ path, label }) => {
      const checked = connected.includes(path)
      return <label key={path}>
        <input type="checkbox" checked={checked} disabled={checked && connected.length === 1}
          onChange={() => onChange(checked ? connected.filter(item => item !== path) : [...connected, path])} />
        {label}
      </label>
    })}
  </details>
}

function CachedMemberList({ items, captions }: {
  readonly items: readonly { name: string; parents: string[]; noData?: boolean }[]
  readonly captions: ReadonlyMap<string, string>
}) {
  const { t } = useI18n()
  const [offset, setOffset] = useState(0)
  const pageSize = 32
  return <>
    <ul className="slicer-members">
      {items.slice(offset, offset + pageSize).map((item, index) =>
        <li key={offset + index} title={[...item.parents].reverse().concat(item.name).join(' / ')}>
          {captions.get(item.name) ?? item.name}{item.noData && ` · ${t('dlgOlapNoData')}`}
        </li>)}
    </ul>
    {items.length > pageSize && <nav>
      <button disabled={offset === 0} onClick={() => setOffset(offset - pageSize)}>{t('appPrevious')}</button>
      <span>{offset + 1}–{Math.min(offset + pageSize, items.length)}</span>
      <button disabled={offset + pageSize >= items.length} onClick={() => setOffset(offset + pageSize)}>{t('appNext')}</button>
    </nav>}
  </>
}

export function CachedOlapPanel({ caption, cache }: { readonly caption: string; readonly cache: CachedOlapSlicer }) {
  const { t } = useI18n()
  const captions = useMemo(() => new Map(cache.members.map(member => [member.name, member.caption])), [cache])
  return <section className="slicer-panel cached-olap" aria-label={t('dlgSlicerAria', { name: caption })}>
    <header>{caption}</header>
    <p>{t('dlgOlapCachedLevel', { level: cache.levelCaption, cached: cache.members.length, total: cache.totalMembers })}</p>
    <CachedMemberList items={cache.members} captions={captions} />
    <details className="report-connections">
      <summary>{t('dlgOlapSelections', { count: cache.selections.length })}</summary>
      <CachedMemberList items={cache.selections} captions={captions} />
    </details>
  </section>
}

/// Slicer overlay on the worksheet: one panel per slicer, with multi-select
/// toggle buttons for members.
export function SlicerPanels({
  slicers,
  onToggle,
  onSelectAll,
  onRemove,
  connections,
}: {
  readonly slicers: readonly SlicerUiState[]
  readonly onToggle: (slicerId: string, member: number) => void
  readonly onSelectAll: (slicerId: string) => void
  readonly onRemove: (slicerId: string) => void
  readonly connections: (panel: SlicerUiState) => React.ReactNode
}): React.JSX.Element | null {
  const { t } = useI18n()
  if (slicers.length === 0) return null
  return (
    <>
      {slicers.map((slicer) => {
        const selected = new Set(slicer.selected)
        const filtered = selected.size < slicer.members.length
        return (
          <section
            key={slicer.id}
            className="slicer-panel"
            aria-label={t('dlgSlicerAria', { name: slicer.caption ?? slicer.fieldName })}
          >
            <header>
              <span className="slicer-title" data-tip={slicer.pivotPath}>
                {slicer.caption ?? slicer.fieldName}
              </span>
              <button
                className="slicer-clear"
                data-tip={t('dlgSlicerClear')}
                aria-label={t('dlgSlicerClear')}
                disabled={!filtered}
                onClick={() => onSelectAll(slicer.id)}
              >
                ⧉
              </button>
              <button
                className="slicer-close"
                data-tip={t('dlgSlicerRemove')}
                aria-label={t('dlgSlicerRemove')}
                onClick={() => onRemove(slicer.id)}
              >
                ×
              </button>
            </header>
            <div className="slicer-members">
              {slicer.members.map((entry) => (
                <button
                  key={entry.member}
                  className={
                    selected.has(entry.member) ? 'slicer-member selected' : 'slicer-member'
                  }
                  onClick={() => onToggle(slicer.id, entry.member)}
                >
                  {entry.label}
                </button>
              ))}
            </div>
            {connections(slicer)}
          </section>
        )
      })}
    </>
  )
}
