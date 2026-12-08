// Modified by TandemFolio contributors: browser-host PivotChart and slicer integration.
import { PIVOT_AGGREGATIONS, type PivotAggregation } from '../domain/pivot-aggregation'
import { pushWorkbookUndo } from './univer-sync'
import type { WorkbookSlicerPart, WorkbookTimelinePart } from '../shared/desktop-api'
/**
 * Pivot-table and slicer actions (create/edit/refresh dialogs, slicer panels).
 * Extracted from App.tsx; the App component passes a PivotActionContext built
 * fresh per call so refs and state never go stale.
 */
import { columnLabel, parseRange } from '../domain/cell-address'
import type { AddPivotOperation } from '../domain/workbook-dsl'
import { applyPivotSlicer, growPivotDefinition, recomputePivotData } from '../domain/pivot-engine'
import { timelineCalendarRange, timelineDomainOf, timelinePeriodDates, timelinePeriodKey, timelineSelection, type TimelineLevel } from '../domain/pivot-timeline'
import type { WorkbookFile, WorkbookPivotDefinition } from '../shared/desktop-api'
import { journalSize, recordPivotCacheRefresh, recordPivotRefreshUpdate } from './edit-journal'
import { t } from './i18n/locale'
import type { OoXmlPivotConfig, PivotEditSeed, PivotField } from './PivotDialog'
import type { SlicerMember, SlicerUiState } from './SlicerPanel'
import type { TimelineUiState } from './TimelinePanel'
import type { LazyWorkbookState, UniverRuntime } from './univer-state'
import {
  applyAiPivotAdd,
  preparePivotOutput,
  pivotConfigToOpParts,
  readPivotSourceGrid,
} from './workbook-ops'

/// A3 editing of an existing pivot: context locked when the dialog opens, used
/// on Apply.
export interface PivotEditContext {
  sourceSheetId: string
  targetSheetId: string
  sourceRange: string
  pivotPath: string
  cachePath: string
  oldBounds: { startRow: number; startColumn: number; endRow: number; endColumn: number }
  fields: PivotField[]
}

/// Non-null while the "Insert Slicer" field picker is open.
export interface SlicerPickerState {
  sheetId: string
  pivotPath: string
  fields: readonly { field: number; name: string }[]
}

/// Non-null while the "Insert Timeline" field picker is open.
export interface TimelinePickerState {
  sheetId: string
  pivotPath: string
  fields: readonly { field: number; name: string }[]
}

/** The App refs/state the pivot actions need; built fresh per call. */
export interface PivotActionContext {
  univerRef: { readonly current: UniverRuntime | null }
  lazyWorkbookRef: { readonly current: LazyWorkbookState | null }
  pivotEditContextRef: { current: PivotEditContext | null }
  slicers: readonly SlicerUiState[]
  slicerUndo: { current: boolean }
  slicerPicker: SlicerPickerState | null
  setSlicers: (update: (current: readonly SlicerUiState[]) => readonly SlicerUiState[]) => void
  setSlicerPicker: (value: SlicerPickerState | null) => void
  timelines: readonly TimelineUiState[]
  timelinePicker: TimelinePickerState | null
  setTimelines: (
    update: (current: readonly TimelineUiState[]) => readonly TimelineUiState[],
  ) => void
  setTimelinePicker: (value: TimelinePickerState | null) => void
  setMessage: (message: string) => void
  setPendingEdits: (count: number) => void
}

export function findPivotAtSelection(ctx: PivotActionContext): {
  sheetId: string
  pivot: WorkbookFile['sheets'][number]['pivotTables'][number]
  definition: WorkbookPivotDefinition | undefined
} | null {
  const runtime = ctx.univerRef.current
  const state = ctx.lazyWorkbookRef.current
  if (!runtime || !state) return null
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getActiveSheet()
  const range = workbook?.getActiveRange()
  if (!worksheet || !range) return null
  const sheetId = worksheet.getSheetId()
  const sheetMeta = state.file.sheets.find((sheet) => sheet.id === sheetId)
  if (!sheetMeta) return null
  const selRow = range.getRow()
  const selCol = range.getColumn()
  const selEndRow = selRow + range.getHeight() - 1
  const selEndCol = selCol + range.getWidth() - 1
  for (const pivot of sheetMeta.pivotTables) {
    const bounds = parseRange(pivot.outputRef)
    if (
      selRow <= bounds.endRow &&
      selEndRow >= bounds.startRow &&
      selCol <= bounds.endColumn &&
      selEndCol >= bounds.startColumn
    ) {
      return { sheetId, pivot, definition: state.pivotDefinitions.get(pivot.path) }
    }
  }
  return null
}

/// Recomputes every pivot table on the sheet from fresh source values and
/// writes the data area back (journaled like manual edits). The layout is
/// the file's own — drift fails closed inside the engine.
export function refreshPivotTables(ctx: PivotActionContext, sheetId: string): number {
  const state = ctx.lazyWorkbookRef.current
  const runtime = ctx.univerRef.current
  if (!state || !runtime) throw new Error(t('appOpenXlsxFirst'))
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const sheetMeta = state.file.sheets.find((sheet) => sheet.id === sheetId)
  if (!workbook || !sheetMeta) throw new Error(`Unknown sheet: ${sheetId}`)
  if (sheetMeta.pivotTables.length === 0) {
    throw new Error(t('appSheetNoPivot'))
  }
  if (!state.formulaMode || !state.flags.preloadComplete) {
    throw new Error(t('appPivotNeedsFullLoad'))
  }
  const target = workbook.getSheetBySheetId(sheetId)
  if (!target) throw new Error(`Unknown sheet: ${sheetId}`)
  let refreshed = 0
  for (const pivot of sheetMeta.pivotTables) {
    const definition = state.pivotDefinitions.get(pivot.path)
    if (!definition) {
      throw new Error(t('appPivotDefNotLoaded'))
    }
    const sourceSheet = workbook
      .getSheets()
      .find((sheet) => sheet.getSheetName() === definition.sourceSheet)
    if (!sourceSheet) {
      throw new Error(t('appPivotSourceSheetMissing', { name: definition.sourceSheet }))
    }
    const sourceValues = readPivotSourceGrid(
      sourceSheet.getRange(definition.sourceRef),
      state.file.date1904 === true,
    )
    // (3) Automatic layout growth: when source data has new categories outside
    // the cache, first fold the new members into the layout (in memory), then
    // recompute; without new categories, take the existing data-area-only
    // write-back path.
    const growth = growPivotDefinition(definition, sourceValues)
    const grown = growth.definition
    const { data } = recomputePivotData(grown, sourceValues)
    const bounds = parseRange(definition.outputRef)
    if (!growth.grown) {
      const startRow = bounds.startRow + definition.firstDataRow
      const startColumn = bounds.startColumn + definition.firstDataCol
      if (
        startRow + data.length - 1 !== bounds.endRow ||
        startColumn + (data[0]?.length ?? 0) - 1 !== bounds.endColumn
      ) {
        throw new Error(t('appPivotLayoutMismatch'))
      }
      const dataRange =
        `${columnLabel(startColumn)}${startRow + 1}` +
        `:${columnLabel(bounds.endColumn)}${bounds.endRow + 1}`
      target
        .getRange(dataRange)
        .setValues(data.map((line) => line.map((value) => ({ v: value, f: null, si: null }))))
    } else {
      const output = preparePivotOutput(target, grown, data, bounds)
      output.write()
      const newOutputRef = output.outputRef
      if (pivot.cachePath !== null) {
        // On save, the pivotTableDefinition's location ref is widened to the
        // new area; OOXML write-back of rowItems/colItems and sharedItems is
        // deferred — refreshOnLoad makes Excel rebuild them on open (see the
        // pivot-engine TODO).
        recordPivotRefreshUpdate(state.editJournal, pivot.path, pivot.cachePath, sheetId, newOutputRef)
      }
      // The grown definition (with the new outputRef) takes over subsequent
      // refreshes and edit protection.
      state.pivotDefinitions.set(pivot.path, {
        ...grown,
        outputRef: newOutputRef,
      } as WorkbookPivotDefinition)
      const newBounds = parseRange(newOutputRef)
      const staleRange = sheetMeta.pivotRanges.find(
        (range) =>
          range.startRow === bounds.startRow &&
          range.startColumn === bounds.startColumn &&
          range.endRow === bounds.endRow &&
          range.endColumn === bounds.endColumn,
      )
      if (staleRange) {
        staleRange.endRow = newBounds.endRow
        staleRange.endColumn = newBounds.endColumn
      }
      pivot.outputRef = newOutputRef
    }
    if (pivot.cachePath !== null) {
      recordPivotCacheRefresh(state.editJournal, pivot.cachePath)
    }
    refreshed += 1
  }
  ctx.setPendingEdits(journalSize(state.editJournal))
  return refreshed
}

export function pivotFieldOptions(ctx: PivotActionContext): PivotField[] {
  const range = ctx.univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveRange()
  if (!range || range.getHeight() < 2) return []
  const grid = range.getValues()
  const headerRow = grid[0] ?? []
  const start = range.getColumn()
  return headerRow.slice(0, 26).map((header, offset) => ({
    label:
      header === null || header === undefined || header === ''
        ? t('appColumnLabel', { col: columnLabel(start + offset) })
        : String(header),
    colIndex: start + offset,
    members: [...new Set(grid.slice(1).map((row) => String(row[offset] ?? '')))],
  }))
}

export function handleCreatePivot(
  ctx: PivotActionContext,
  config: OoXmlPivotConfig,
): string | null {
  const runtime = ctx.univerRef.current
  if (!runtime) return t('appWorkbookNotReady')
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getActiveSheet()
  if (!workbook || !worksheet) return t('appOpenWorkbookFirst')
  const state = ctx.lazyWorkbookRef.current
  if (!state) return t('appOpenXlsxFirst')
  const sheetId = worksheet.getSheetId()
  const parts = pivotConfigToOpParts(config, pivotFieldOptions(ctx))
  if (typeof parts === 'string') return parts
  try {
    applyAiPivotAdd(runtime, state, {
      op: 'add_pivot',
      sheetId,
      sourceRange: config.sourceRange,
      targetCell: config.targetCell || 'A1',
      ...parts,
    })
    ctx.setPendingEdits(journalSize(state.editJournal))
    ctx.setMessage(t('appPivotCreated', { cell: config.targetCell || 'A1' }))
    return null
  } catch (e) {
    return e instanceof Error ? e.message : t('appPivotCreateFailed')
  }
}

/// A3 editing of an existing pivot: pivot under the cursor → dialog prefill
/// context. When it returns null, the reason was already shown via setMessage.
/// The context is also stored in a ref for Apply.
export function pivotEditInitial(ctx: PivotActionContext): PivotEditSeed | null {
  const state = ctx.lazyWorkbookRef.current
  if (!state) {
    ctx.setMessage(t('appOpenXlsxFirst'))
    return null
  }
  const found = findPivotAtSelection(ctx)
  if (!found) {
    ctx.setMessage(t('appPutCursorInPivot'))
    return null
  }
  const { sheetId, pivot, definition } = found
  if (pivot.cachePath === null) {
    ctx.setMessage(t('appPivotNoCacheDef'))
    return null
  }
  if (!definition) {
    ctx.setMessage(t('appPivotDefNotLoadedSave'))
    return null
  }
  if (definition.unsupported.length > 0) {
    ctx.setMessage(t('appPivotEditUnsupported', { reasons: definition.unsupported.join('; ') }))
    return null
  }
  // MVP boundary: existing grouping/filters/report filters/calculated fields
  // cannot be prefilled into the dialog, and a layout change would drop them —
  // fail closed.
  if (
    definition.fields.some(
      (field) => field.grouping !== undefined || field.formula !== undefined,
    ) ||
    definition.filters.length > 0 ||
    definition.pageFields.length > 0
  ) {
    ctx.setMessage(t('appPivotEditHasFeatures'))
    return null
  }
  if (definition.rowFields.some((field) => field < 0)) {
    ctx.setMessage(t('appPivotEditValuesOnRows'))
    return null
  }
  const supportedAggs = new Set<string>(PIVOT_AGGREGATIONS)
  if (definition.dataFields.some((dataField) => !supportedAggs.has(dataField.subtotal))) {
    ctx.setMessage(t('appPivotEditAggUnsupported'))
    return null
  }
  const sourceSheet = state.file.sheets.find((sheet) => sheet.name === definition.sourceSheet)
  if (
    !sourceSheet ||
    !ctx.univerRef.current?.univerAPI.getActiveWorkbook()?.getSheetBySheetId(sourceSheet.id)
  ) {
    ctx.setMessage(t('appPivotSourceSheetNotFound', { name: definition.sourceSheet }))
    return null
  }
  const sourceBounds = parseRange(definition.sourceRef)
  const bounds = parseRange(pivot.outputRef)
  // No calculated fields (guaranteed above), so cache-field indices map
  // one-to-one to dialog field indices.
  const fields: PivotField[] = definition.fields.map((field, index) => ({
    label: field.name,
    colIndex: sourceBounds.startColumn + index,
    members: field.sharedItems.map((item) => String(item ?? '')),
  }))
  ctx.pivotEditContextRef.current = {
    sourceSheetId: sourceSheet.id,
    targetSheetId: sheetId,
    sourceRange: definition.sourceRef,
    pivotPath: pivot.path,
    cachePath: pivot.cachePath,
    oldBounds: {
      startRow: bounds.startRow,
      startColumn: bounds.startColumn,
      endRow: bounds.endRow,
      endColumn: bounds.endColumn,
    },
    fields,
  }
  return {
    fields,
    sourceRange: definition.sourceRef,
    initial: {
      rowFieldIndices: definition.rowFields.filter((field) => field >= 0),
      colFieldIndices: definition.colFields.filter((field) => field >= 0),
      values: definition.dataFields.map((dataField) => ({
        fieldIndex: dataField.field,
        agg: dataField.subtotal as PivotAggregation,
        ...(dataField.baseField === undefined ? {} : { baseField: fields[dataField.baseField]?.label }),
        ...(dataField.baseField === undefined || dataField.baseItem === undefined ? {} : {
          baseItem: String(definition.fields[dataField.baseField]?.sharedItems[
            definition.fieldItems[dataField.baseField]?.[dataField.baseItem]?.x ?? -1
          ] ?? ''),
        }),
        ...(dataField.showDataAs !== undefined ? { showDataAs: dataField.showDataAs } : {}),
      })),
      targetCell: `${columnLabel(bounds.startColumn)}${bounds.startRow + 1}`,
    },
  }
}

export function handleEditPivotApply(
  ctx: PivotActionContext,
  config: OoXmlPivotConfig,
): string | null {
  const runtime = ctx.univerRef.current
  const state = ctx.lazyWorkbookRef.current
  const context = ctx.pivotEditContextRef.current
  if (!runtime || !state || !context) return t('appWorkbookNotReady')
  const parts = pivotConfigToOpParts(config, context.fields)
  if (typeof parts === 'string') return parts
  try {
    applyAiPivotAdd(
      runtime,
      state,
      {
        op: 'add_pivot',
        sheetId: context.sourceSheetId,
        ...(context.targetSheetId === context.sourceSheetId
          ? {}
          : { targetSheetId: context.targetSheetId }),
        sourceRange: context.sourceRange,
        targetCell: config.targetCell,
        ...parts,
      },
      {
        pivotPath: context.pivotPath,
        cachePath: context.cachePath,
        oldBounds: context.oldBounds,
      },
    )
    ctx.setPendingEdits(journalSize(state.editJournal))
    ctx.setMessage(t('appPivotLayoutUpdated'))
    return null
  } catch (error) {
    return error instanceof Error ? error.message : t('appPivotEditFailed')
  }
}

export function updatePivotLayout(
  ctx: PivotActionContext,
  input: {
    readonly pivotId: string
    readonly targetCell: string
    readonly rowFields: readonly string[]
    readonly columnField?: readonly string[]
    readonly pageFields?: readonly string[]
    readonly values: AddPivotOperation['values']
  },
): void {
  const runtime = ctx.univerRef.current
  const state = ctx.lazyWorkbookRef.current
  if (!runtime || !state) throw new Error('Open a file-backed XLSX workbook first.')
  if (!state.formulaMode || !state.flags.preloadComplete) {
    throw new Error('xlsx.pivot.update requires a fully loaded workbook.')
  }
  const targetMeta = state.file.sheets.find((sheet) =>
    sheet.pivotTables.some((pivot) => pivot.path === input.pivotId),
  )
  const pivot = targetMeta?.pivotTables.find((entry) => entry.path === input.pivotId)
  if (!targetMeta || !pivot) throw new Error(`Unknown XLSX pivot: ${input.pivotId}`)
  if (pivot.cachePath === null) throw new Error('The XLSX pivot has no editable cache definition.')
  const definition = state.pivotDefinitions.get(pivot.path)
  if (!definition) throw new Error('The XLSX pivot definition is not loaded.')
  if (
    definition.unsupported.length > 0 ||
    definition.fields.some((field) => field.grouping !== undefined || field.formula !== undefined) ||
    definition.filters.length > 0
  ) {
    throw new Error('The XLSX pivot contains unsupported layout features and cannot be replaced.')
  }
  const sourceMeta = state.file.sheets.find((sheet) => sheet.name === definition.sourceSheet)
  if (!sourceMeta) throw new Error(`Unknown XLSX pivot source sheet: ${definition.sourceSheet}`)
  const bounds = parseRange(pivot.outputRef)
  applyAiPivotAdd(
    runtime,
    state,
    {
      op: 'add_pivot',
      sheetId: sourceMeta.id,
      ...(targetMeta.id === sourceMeta.id ? {} : { targetSheetId: targetMeta.id }),
      sourceRange: definition.sourceRef,
      targetCell: input.targetCell,
      rowFields: [...input.rowFields],
      ...(input.columnField === undefined ? {} : { columnField: [...input.columnField] }),
      ...(input.pageFields === undefined ? {} : { pageFields: [...input.pageFields] }),
      values: input.values,
    },
    {
      pivotPath: pivot.path,
      cachePath: pivot.cachePath,
      oldBounds: {
        startRow: bounds.startRow,
        startColumn: bounds.startColumn,
        endRow: bounds.endRow,
        endColumn: bounds.endColumn,
      },
    },
  )
  ctx.setPendingEdits(journalSize(state.editJournal))
}

export function setPivotMemberFilter(
  ctx: PivotActionContext,
  input: {
    readonly pivotId: string
    readonly field: string
    readonly selectedValues: readonly (string | number | boolean | null)[] | null
  },
): number {
  const state = ctx.lazyWorkbookRef.current
  if (!state) throw new Error('Open a file-backed XLSX workbook first.')
  const sheetMeta = state.file.sheets.find((sheet) =>
    sheet.pivotTables.some((pivot) => pivot.path === input.pivotId),
  )
  const pivot = sheetMeta?.pivotTables.find((entry) => entry.path === input.pivotId)
  if (!sheetMeta || !pivot) throw new Error(`Unknown XLSX pivot: ${input.pivotId}`)
  const definition = state.pivotDefinitions.get(pivot.path)
  if (!definition) throw new Error('The XLSX pivot definition is not loaded.')
  const field = definition.fields.findIndex((candidate) => candidate.name === input.field)
  if (field < 0) throw new Error(`Unknown XLSX pivot field: ${input.field}`)
  const dimensionFields = new Set([
    ...definition.rowFields,
    ...definition.colFields,
    ...definition.pageFields.map((page) => page.field),
  ])
  if (!dimensionFields.has(field)) {
    throw new Error(`XLSX pivot field "${input.field}" is not a filterable dimension.`)
  }
  if (definition.filters.some((filter) => filter.field === field)) {
    throw new Error(`XLSX pivot field "${input.field}" already has a value or label filter.`)
  }
  const valueKey = (value: string | number | boolean | null): string =>
    `${typeof value}:${String(value)}`
  const memberValues = new Map<string, number>()
  for (const [member, item] of (definition.fieldItems[field] ?? []).entries()) {
    if (item.x === null) continue
    const value = definition.fields[field]?.sharedItems[item.x]
    if (value !== undefined) memberValues.set(valueKey(value), member)
  }
  if (memberValues.size === 0) {
    throw new Error(`XLSX pivot field "${input.field}" has no filterable members.`)
  }
  const selectedMembers =
    input.selectedValues === null
      ? null
      : input.selectedValues.map((value) => {
          const member = memberValues.get(valueKey(value))
          if (member === undefined) {
            throw new Error(`Unknown XLSX pivot member for "${input.field}": ${String(value)}`)
          }
          return member
        })
  const matches = (panel: FilterPanel) => reportPaths(panel).includes(pivot.path) && panel.fieldName === input.field
  const panels = ctx.slicers.filter(matches)
  if (panels.length > 1) throw new Error('Multiple slicers bind this pivot field.')
  if (panels[0]) {
    const ownerItems = state.pivotDefinitions.get(panels[0].pivotPath)!.fieldItems[panels[0].field]!
    const selected = reportSelection(definition.fieldItems[field]!, ownerItems, selectedMembers)
      ?? panels[0].members.map(member => member.member)
    updateSlicerSelection(ctx, panels[0], selected)
    return selected.length
  }
  const timeline = ctx.timelines.find(matches)
  if (timeline) {
    const domain = reportDateDomain(definition, field, state.file.date1904 === true)
    if (!domain) throw new Error(t('appTimelineNoDateFields'))
    const selected = selectedMembers && new Set(selectedMembers)
    const unit = timeline.selectionLevel ?? 'month'
    let range: TimelineRange = null
    if (selected && selected.size !== memberValues.size) {
      const periods = domain.members
        .filter((member) => selected.has(member.member))
        .map((member) => timelinePeriodKey(unit, member.date))
      if (!periods.length) throw new Error(t('appTimelineEmptyRange'))
      const first = periods.reduce((a, b) => Math.min(a, b)), last = periods.reduce((a, b) => Math.max(a, b))
      range = unit === 'month' ? { start: first, end: last } : {
        start: timelinePeriodDates(unit, first).start, end: timelinePeriodDates(unit, last).end,
      }
      const included = timelineSelection(domain, range) ?? []
      if (included.length !== selected.size || included.some((member) => !selected.has(member))) {
        throw new Error('A timeline filter must select a contiguous range of complete periods.')
      }
    }
    setPivotTimeline(ctx, { pivotId: timeline.pivotPath, field: input.field, enabled: true, range, level: timeline.level, selectionLevel: unit })
    return selected?.size ?? memberValues.size
  }
  const runtime = ctx.univerRef.current
  if (!runtime) throw new Error(t('appOpenXlsxFirst'))
  const before = visibleMemberSelection(definition.fieldItems[field]!)
  const apply = (selected: readonly number[] | null) => {
    if (ctx.lazyWorkbookRef.current !== state) return false
    return writeReportSelections(ctx, [{ path: pivot.path, field, selected }])
  }
  if (apply(selectedMembers)) pushWorkbookUndo(runtime, { undo: () => { apply(before) }, redo: () => { apply(selectedMembers) } })
  return selectedMembers?.length ?? memberValues.size
}

export function getSourceRange(ctx: PivotActionContext): string {
  const range = ctx.univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveRange()
  if (!range) return ''
  const start = `${columnLabel(range.getColumn())}${range.getRow() + 1}`
  const end = `${columnLabel(range.getColumn() + range.getWidth() - 1)}${range.getRow() + range.getHeight() - 1 + 1}`
  return `${start}:${end}`
}

export function isSelectionInPivot(ctx: PivotActionContext): boolean {
  const runtime = ctx.univerRef.current
  const state = ctx.lazyWorkbookRef.current
  if (!runtime || !state) return false
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getActiveSheet()
  const range = workbook?.getActiveRange()
  if (!worksheet || !range) return false
  const sheetId = worksheet.getSheetId()
  const sheetMeta = state.file.sheets.find((sheet) => sheet.id === sheetId)
  if (!sheetMeta) return false
  const selRow = range.getRow()
  const selCol = range.getColumn()
  const selEndRow = selRow + range.getHeight() - 1
  const selEndCol = selCol + range.getWidth() - 1
  return sheetMeta.pivotRanges.some(
    (pivot) =>
      selRow <= pivot.endRow &&
      selEndRow >= pivot.startRow &&
      selCol <= pivot.endColumn &&
      selEndCol >= pivot.startColumn,
  )
}

export function handleRefreshPivot(ctx: PivotActionContext): string | null {
  const runtime = ctx.univerRef.current
  const state = ctx.lazyWorkbookRef.current
  if (!runtime || !state) return t('appOpenXlsxFirst')
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getActiveSheet()
  if (!worksheet) return t('appNoActiveSheet')
  const sheetId = worksheet.getSheetId()
  const sheetMeta = state.file.sheets.find((sheet) => sheet.id === sheetId)
  if (!sheetMeta || sheetMeta.pivotTables.length === 0) {
    return t('appCurrentSheetNoPivot')
  }
  try {
    const count = refreshPivotTables(ctx, sheetId)
    ctx.setMessage(t('appPivotsRefreshed', { count }))
    return null
  } catch (e) {
    return e instanceof Error ? e.message : t('appRefreshFailed')
  }
}

/// Slicers and timelines both apply through the pivot's per-field hidden-items
/// state, so a field can carry at most one filter panel: a second one on the
/// same field would silently overwrite (and on removal, wholesale clear) the
/// first one's selection. Both pickers exclude fields already taken.
function fieldsWithFilterPanel(ctx: PivotActionContext, pivotPath: string): Set<number> {
  const taken = new Set<number>()
  for (const slicer of ctx.slicers) {
    if (reportPaths(slicer).includes(pivotPath)) taken.add(slicer.field)
  }
  for (const timeline of ctx.timelines) {
    if (reportPaths(timeline).includes(pivotPath)) taken.add(timeline.field)
  }
  return taken
}

/// Insert slicer: when the cursor hits a pivot, open the field picker
/// (row/column/report-filter dimension fields).
export function handleOpenSlicerPicker(ctx: PivotActionContext): void {
  const state = ctx.lazyWorkbookRef.current
  if (!state) {
    ctx.setMessage(t('appSlicerNeedsFile'))
    return
  }
  const found = findPivotAtSelection(ctx)
  if (!found) {
    ctx.setMessage(t('appCursorNotInPivot'))
    return
  }
  if (!found.definition) {
    ctx.setMessage(t('appPivotDefNotLoaded'))
    return
  }
  const definition = found.definition
  const taken = fieldsWithFilterPanel(ctx, found.pivot.path)
  const seen = new Set<number>()
  const fields: { field: number; name: string }[] = []
  for (const field of [
    ...definition.rowFields,
    ...definition.colFields,
    ...definition.pageFields.map((page) => page.field),
  ]) {
    if (field < 0 || seen.has(field)) continue
    seen.add(field)
    fields.push({
      field,
      name: definition.fields[field]?.name ?? t('appFieldN', { n: field + 1 }),
    })
  }
  if (fields.length === 0) {
    ctx.setMessage(t('appPivotNoSlicerFields'))
    return
  }
  const available = fields.filter((entry) => !taken.has(entry.field))
  if (available.length === 0) {
    ctx.setMessage(t('appFieldFilterTaken'))
    return
  }
  ctx.setSlicerPicker({ sheetId: found.sheetId, pivotPath: found.pivot.path, fields: available })
}

type FilterPanel = SlicerUiState | TimelineUiState
type FieldItems = WorkbookPivotDefinition['fieldItems'][number]

function reportPaths(panel: FilterPanel): readonly string[] {
  return panel.pivotPaths ?? [panel.pivotPath]
}

function reportDateDomain(def: WorkbookPivotDefinition, field: number, date1904: boolean) {
  const meta = def.fields[field]
  return meta && !meta.grouping ? timelineDomainOf(meta.sharedItems, def.fieldItems[field] ?? [], date1904) : null
}

function sameReports(a: readonly string[], b: readonly string[]) {
  return a.length === b.length && a.every(path => b.includes(path))
}

function worksheetRangeRef(ref: string) {
  return ref.replaceAll('$', '').toUpperCase()
}

export function availableReportConnections(ctx: PivotActionContext, panel: FilterPanel) {
  const state = ctx.lazyWorkbookRef.current
  const base = state?.pivotDefinitions.get(panel.pivotPath)
  if (!state || !base) return []
  const sheets = state.file.sheets
  const owner = sheets.flatMap(sheet => sheet.pivotTables).find(pivot => pivot.path === panel.pivotPath)
  return sheets.flatMap(sheet => sheet.pivotTables.flatMap(pivot => {
    const target = state.pivotDefinitions.get(pivot.path)
    if (!target || !pivot.cachePath || !owner?.cachePath) return []
    const sameSource = 'range' in panel
      ? !!base.sourceSheet && !!base.sourceRef && target.sourceSheet.toLowerCase() === base.sourceSheet.toLowerCase() &&
        worksheetRangeRef(target.sourceRef) === worksheetRangeRef(base.sourceRef)
      : pivot.cachePath === owner.cachePath
    const field = target.fields.findIndex(meta => meta.name === panel.fieldName)
    const dimension = target.rowFields.includes(field) || target.colFields.includes(field) ||
      target.pageFields.some(page => page.field === field)
    if (!sameSource || field < 0 || !dimension || target.filters.some(filter => filter.field === field)) return []
    if ('range' in panel && !reportDateDomain(target, field, state.file.date1904 === true)) return []
    if ([...ctx.slicers, ...ctx.timelines].some(other => other.id !== panel.id &&
      other.fieldName === panel.fieldName && reportPaths(other).includes(pivot.path))) return []
    return [{ path: pivot.path, label: sheet.name + ' · ' + (pivot.name ?? pivot.outputRef) }]
  }))
}

function checkedReportPaths(ctx: PivotActionContext, panel: FilterPanel, paths: readonly string[]) {
  const available = new Set(availableReportConnections(ctx, panel).map(report => report.path))
  if (!paths.length || paths.length > 100 || new Set(paths).size !== paths.length || paths.some(path => !available.has(path))) {
    throw new Error('Choose distinct compatible PivotTables for this report filter.')
  }
  return paths
}

function slicerMembers(definition: WorkbookPivotDefinition, field: number): SlicerMember[] {
  return (definition.fieldItems[field] ?? []).flatMap((item, member) => {
    if (item.x === null) return []
    const value = definition.fields[field]?.sharedItems[item.x]
    return [{ member, x: item.x, label: value === '' || value == null ? t('appBlank') : String(value) }]
  })
}

function connectSlicer(ctx: PivotActionContext, panel: SlicerUiState, paths: readonly string[]): SlicerUiState {
  const pivotPaths = checkedReportPaths(ctx, panel, paths)
  if (sameReports(pivotPaths, reportPaths(panel))) return panel
  const pivotPath = pivotPaths[0]!
  const definition = ctx.lazyWorkbookRef.current!.pivotDefinitions.get(pivotPath)!
  const field = definition.fields.findIndex(meta => meta.name === panel.fieldName)
  const members = slicerMembers(definition, field)
  const selected = new Set(panel.selected)
  const keys = new Set(panel.members.filter(member => selected.has(member.member)).map(member => member.x))
  const filtered = selected.size < panel.members.length
  const visible = filtered ? members.filter(member => keys.has(member.x)) : members
  if (filtered && visible.length !== keys.size) throw new Error('The connected report does not contain all selected members.')
  return { ...panel, pivotPath, pivotPaths, field, members, selected: visible.map(member => member.member) }
}

/** Pivot reports may list their field items in different orders. Their shared cache indices agree. */
function reportSelection(from: FieldItems, to: FieldItems, selected: readonly number[] | null): number[] | null {
  if (selected === null) return null
  const keys = new Set(selected.map(index => from[index]?.x))
  const translated = to.flatMap((item, index) => item.x !== null && keys.has(item.x) ? [index] : [])
  if (translated.length !== keys.size) throw new Error('The connected report does not contain all selected members.')
  return translated
}

function visibleMemberSelection(items: FieldItems) {
  return items.some(item => item.hidden)
    ? items.flatMap((item, member) => item.x !== null && !item.hidden ? [member] : []) : null
}

function writeReportSelections(ctx: PivotActionContext, reports: readonly {
  path: string; field: number; selected: readonly number[] | null
}[]): boolean {
  const updates = reports.flatMap(report => {
    const update = preparePivotSelection(ctx, report.path, report.field, report.selected)
    return update ? [update] : []
  })
  if (!updates.length) return false
  const journal = ctx.lazyWorkbookRef.current!.editJournal
  const sheetIds = new Set(updates.map(update => update.sheetId))
  const previousCells = new Map([...sheetIds].map(id => [id, journal.cells.has(id) ? new Map(journal.cells.get(id)) : null]))
  const originals = updates.length > 1 ? updates.map(({ output }) => output.range.getCellDataGrid()) : []
  // Cell writes still populate the save journal. One native history entry covers the entire filter edit.
  const suppressed = ctx.slicerUndo.current
  ctx.slicerUndo.current = true
  let written = 0
  try {
    for (const update of updates) {
      update.output.write()
      written++
    }
  } catch (error) {
    // Each native range write is one command. Restore the completed writes before publishing any report metadata.
    for (let i = written - 1; i >= 0; i--) {
      const range = updates[i]!.output.range
      range.setValues(originals[i] as Parameters<typeof range.setValues>[0])
    }
    for (const [id, cells] of previousCells) {
      if (cells) journal.cells.set(id, cells)
      else journal.cells.delete(id)
    }
    ctx.setPendingEdits(journalSize(journal))
    throw error
  } finally {
    ctx.slicerUndo.current = suppressed
  }
  for (const update of updates) update.commit()
  ctx.setPendingEdits(journalSize(journal))
  return true
}

/** Use the existing native undo stack for the complete control and its connected reports. */
function changeFilterPanel<T extends SlicerUiState | TimelineUiState>(
  ctx: PivotActionContext,
  journal: { current: readonly T[] },
  render: (update: (current: readonly T[]) => readonly T[]) => void,
  previous: T | null,
  next: T | null,
  selection: readonly number[] | null,
  changeFilter: boolean,
): void {
  const runtime = ctx.univerRef.current
  const state = ctx.lazyWorkbookRef.current
  const panel = next ?? previous
  if (!runtime || !state || !panel) throw new Error(t('appSlicerPivotStale'))
  const index = previous ? journal.current.indexOf(previous) : journal.current.length
  const ownerItems = state.pivotDefinitions.get(panel.pivotPath)?.fieldItems[panel.field] ?? []
  const reports = changeFilter ? reportPaths(panel).map(path => {
    const definition = state.pivotDefinitions.get(path)
    const field = definition?.fields.findIndex(meta => meta.name === panel.fieldName) ?? -1
    const items = definition?.fieldItems[field]
    if (!items) throw new Error(t('appPivotDefNotLoaded'))
    const before = visibleMemberSelection(items)
    let after: readonly number[] | null
    if ('range' in panel) {
      const domain = definition && reportDateDomain(definition, field, state.file.date1904 === true)
      if (!domain) throw new Error(t('appTimelineNoDateFields'))
      after = timelineSelection(domain, next && 'range' in next ? next.range : null)
    } else {
      after = reportSelection(ownerItems, items, selection)
    }
    return { path, field, before, after }
  }) : []
  function install(value: T | null, direction: 'before' | 'after') {
    if (ctx.lazyWorkbookRef.current !== state || !state || !panel) return
    if (reports.length) writeReportSelections(ctx, reports.map(report => ({ ...report, selected: report[direction] })))
    const panels = journal.current.filter((entry) => entry.id !== panel.id)
    if (value) panels.splice(index, 0, value)
    journal.current = panels
    render(() => panels)
    ctx.setPendingEdits(journalSize(state.editJournal))
  }
  install(next, 'after')
  pushWorkbookUndo(runtime, {
    undo: () => install(previous, 'before'),
    redo: () => install(next, 'after'),
  })
}

function changeSlicerPanel(
  ctx: PivotActionContext,
  previous: SlicerUiState | null,
  next: SlicerUiState | null,
  changeFilter: boolean,
): void {
  const state = ctx.lazyWorkbookRef.current
  if (!state) throw new Error(t('appSlicerPivotStale'))
  changeFilterPanel(
    ctx,
    state.editJournal.slicers,
    ctx.setSlicers,
    previous,
    next,
    next && next.selected.length < next.members.length ? next.selected : null,
    changeFilter,
  )
}

function updateSlicerSelection(
  ctx: PivotActionContext,
  slicer: SlicerUiState,
  selected: readonly number[],
): void {
  const previous = new Set(slicer.selected)
  if (selected.length === previous.size && selected.every((member) => previous.has(member))) return
  changeSlicerPanel(ctx, slicer, { ...slicer, selected }, true)
}

export function setPivotSlicer(
  ctx: PivotActionContext,
  input: { pivotId: string; field: string; enabled: boolean; connectedPivotIds?: readonly string[] },
): void {
  const state = ctx.lazyWorkbookRef.current
  const sheet = state?.file.sheets.find((sheet) =>
    sheet.pivotTables.some((pivot) => pivot.path === input.pivotId),
  )
  const definition = state?.pivotDefinitions.get(input.pivotId)
  if (!sheet || !definition) throw new Error(t('appPivotDefNotLoaded'))
  const field = definition.fields.findIndex((meta) => meta.name === input.field)
  if (
    field < 0 ||
    ![
      ...definition.rowFields,
      ...definition.colFields,
      ...definition.pageFields.map((page) => page.field),
    ].includes(field)
  ) {
    throw new Error('Expected an existing PivotTable dimension field.')
  }
  const panels = ctx.slicers.filter(
    (slicer) => reportPaths(slicer).includes(input.pivotId) && slicer.fieldName === input.field,
  )
  if (panels.length > 1) throw new Error('Multiple slicers bind this pivot field.')
  if (panels[0]) {
    const panel = panels[0]
    if (!input.enabled) changeSlicerPanel(ctx, panel, null, panel.selected.length !== panel.members.length)
    else if (input.connectedPivotIds) {
      const connected = connectSlicer(ctx, panel, input.connectedPivotIds)
      if (connected !== panel) changeSlicerPanel(ctx, panel, connected, true)
    }
    return
  }
  if (!input.enabled) return
  if (fieldsWithFilterPanel(ctx, input.pivotId).has(field))
    throw new Error(t('appFieldFilterTaken'))
  const problem = handleCreateSlicer(
    {
      ...ctx,
      slicerPicker: {
        sheetId: sheet.id,
        pivotPath: input.pivotId,
        fields: [{ field, name: input.field }],
      },
    },
    field,
    input.connectedPivotIds,
  )
  if (problem) throw new Error(problem)
}

/// Creates the slicer panel after field selection: members come from the pivot
/// cache's sharedItems; initial selection = currently visible (unhidden)
/// members. Returns an error message; null = success.
export function handleCreateSlicer(ctx: PivotActionContext, field: number, connected?: readonly string[]): string | null {
  const state = ctx.lazyWorkbookRef.current
  const picker = ctx.slicerPicker
  if (!state || !picker) return t('appSlicerPivotStale')
  const definition = state.pivotDefinitions.get(picker.pivotPath)
  if (!definition) return t('appPivotDefNotLoaded')
  const members = slicerMembers(definition, field)
  const selected = members.filter(member => !definition.fieldItems[field]![member.member]!.hidden).map(member => member.member)
  if (members.length === 0) return t('appFieldNoMembers')
  const slicer: SlicerUiState = {
    id: `slicer-${Date.now().toString(36)}-${ctx.slicers.length + 1}`,
    sheetId: picker.sheetId,
    pivotPath: picker.pivotPath,
    field,
    fieldName: definition.fields[field]?.name ?? t('appFieldN', { n: field + 1 }),
    members,
    selected,
  }
  const panel = connected ? connectSlicer(ctx, slicer, connected) : slicer
  changeSlicerPanel(ctx, null, panel, panel !== slicer)
  ctx.setMessage(t('appSlicerCreated', { name: slicer.fieldName }))
  return null
}

/** Prepare the complete grid change before writing any of a control's connected reports. */
function preparePivotSelection(
  ctx: PivotActionContext,
  pivotPath: string,
  field: number,
  selectedMembers: readonly number[] | null,
) {
  const state = ctx.lazyWorkbookRef.current
  const workbook = ctx.univerRef.current?.univerAPI.getActiveWorkbook()
  if (!state || !workbook) throw new Error(t('appOpenXlsxFirst'))
  if (!state.formulaMode || !state.flags.preloadComplete) throw new Error(t('appSlicerNeedsFullLoad'))
  const sheet = state.file.sheets.find(sheet => sheet.pivotTables.some(pivot => pivot.path === pivotPath))
  const pivot = sheet?.pivotTables.find(pivot => pivot.path === pivotPath)
  if (!sheet || !pivot) throw new Error(t('appSlicerPivotMissing'))
  const target = workbook.getSheetBySheetId(sheet.id)
  if (!target) throw new Error(t('appSlicerSheetMissing'))
  const definition = state.pivotDefinitions.get(pivotPath)
  if (!definition) throw new Error(t('appPivotDefNotLoaded'))
  const source = workbook.getSheets().find(sheet => sheet.getSheetName().toLowerCase() === definition.sourceSheet.toLowerCase())
  if (!source) throw new Error(t('appPivotSourceSheetMissing', { name: definition.sourceSheet }))
  const values = readPivotSourceGrid(source.getRange(worksheetRangeRef(definition.sourceRef)), state.file.date1904 === true)
  const next = applyPivotSlicer(definition, values, field, selectedMembers)
  if (next === definition) return
  const bounds = parseRange(definition.outputRef)
  const { data } = recomputePivotData(next, values)
  const output = preparePivotOutput(target, next, data, bounds)
  const newBounds = parseRange(output.outputRef)
  const commit = () => {
    if (pivot.cachePath) {
      const hiddenItems = next.fieldItems[field]!.flatMap((item, member) => item.hidden ? [member] : [])
      recordPivotRefreshUpdate(state.editJournal, pivotPath, pivot.cachePath, sheet.id, output.outputRef, undefined, {
        ...(next.rowLines !== definition.rowLines ? { rowLines: next.rowLines } : {}),
        ...(next.colLines !== definition.colLines ? { colLines: next.colLines } : {}),
        memberHiddenItems: [{ field, hiddenItems }],
      })
      recordPivotCacheRefresh(state.editJournal, pivot.cachePath)
    }
    state.pivotDefinitions.set(pivotPath, { ...next, outputRef: output.outputRef } as WorkbookPivotDefinition)
    const stale = sheet.pivotRanges.find(range => range.startRow === bounds.startRow &&
      range.startColumn === bounds.startColumn && range.endRow === bounds.endRow && range.endColumn === bounds.endColumn)
    if (stale) Object.assign(stale, newBounds)
    pivot.outputRef = output.outputRef
  }
  return { sheetId: sheet.id, output, commit }
}

export function handleSlicerToggle(
  ctx: PivotActionContext,
  slicerId: string,
  member: number,
): void {
  const slicer = ctx.slicers.find((entry) => entry.id === slicerId)
  if (!slicer) return
  const next = slicer.selected.includes(member)
    ? slicer.selected.filter((entry) => entry !== member)
    : [...slicer.selected, member].sort((a, b) => a - b)
  if (next.length === 0) {
    ctx.setMessage(t('appSlicerKeepOne'))
    return
  }
  try {
    updateSlicerSelection(ctx, slicer, next)
  } catch (error) {
    ctx.setMessage(error instanceof Error ? error.message : t('appSlicerFilterFailed'))
    return
  }
  ctx.setMessage(t('appSlicerApplied', { name: slicer.fieldName }))
}

export function handleSlicerSelectAll(ctx: PivotActionContext, slicerId: string): void {
  const slicer = ctx.slicers.find((entry) => entry.id === slicerId)
  if (!slicer) return
  try {
    updateSlicerSelection(
      ctx,
      slicer,
      slicer.members.map((member) => member.member),
    )
  } catch (error) {
    ctx.setMessage(error instanceof Error ? error.message : t('appSlicerFilterFailed'))
    return
  }
  ctx.setMessage(t('appSlicerCleared', { name: slicer.fieldName }))
}

export function handleRemoveSlicer(ctx: PivotActionContext, slicerId: string): void {
  const slicer = ctx.slicers.find((entry) => entry.id === slicerId)
  if (!slicer) return
  try {
    changeSlicerPanel(ctx, slicer, null, slicer.selected.length !== slicer.members.length)
  } catch (error) {
    ctx.setMessage(error instanceof Error ? error.message : t('appSlicerFilterFailed'))
    return
  }
  ctx.setMessage(t('appSlicerRemoved', { name: slicer.fieldName }))
}

/// Insert timeline: like the slicer picker, but only ungrouped fields whose
/// non-blank cache items all parse as dates qualify.
export function handleOpenTimelinePicker(ctx: PivotActionContext): void {
  const state = ctx.lazyWorkbookRef.current
  if (!state) {
    ctx.setMessage(t('appSlicerNeedsFile'))
    return
  }
  const found = findPivotAtSelection(ctx)
  if (!found) {
    ctx.setMessage(t('appCursorNotInPivot'))
    return
  }
  if (!found.definition) {
    ctx.setMessage(t('appPivotDefNotLoaded'))
    return
  }
  const definition = found.definition
  const taken = fieldsWithFilterPanel(ctx, found.pivot.path)
  const seen = new Set<number>()
  const fields: { field: number; name: string }[] = []
  for (const field of [
    ...definition.rowFields,
    ...definition.colFields,
    ...definition.pageFields.map((page) => page.field),
  ]) {
    if (field < 0 || seen.has(field)) continue
    seen.add(field)
    const meta = definition.fields[field]
    if (!meta || meta.grouping !== undefined) continue
    if (timelineDomainOf(meta.sharedItems, definition.fieldItems[field] ?? [], state.file.date1904 === true) === null) continue
    fields.push({ field, name: meta.name || t('appFieldN', { n: field + 1 }) })
  }
  if (fields.length === 0) {
    ctx.setMessage(t('appTimelineNoDateFields'))
    return
  }
  const available = fields.filter((entry) => !taken.has(entry.field))
  if (available.length === 0) {
    ctx.setMessage(t('appFieldFilterTaken'))
    return
  }
  ctx.setTimelinePicker({ sheetId: found.sheetId, pivotPath: found.pivot.path, fields: available })
}

type TimelineRange = TimelineUiState['range']

export function setPivotTimeline(
  ctx: PivotActionContext,
  input: {
    pivotId: string
    field: string
    enabled: boolean
    connectedPivotIds?: readonly string[]
    range?: TimelineRange | undefined
    level?: TimelineLevel | undefined
    selectionLevel?: TimelineLevel
  },
): void {
  const state = ctx.lazyWorkbookRef.current
  const matches = ctx.timelines.filter(panel => reportPaths(panel).includes(input.pivotId) && panel.fieldName === input.field)
  if (matches.length > 1) throw new Error('Multiple timelines bind this pivot field.')
  const previous = matches[0] ?? null
  const owner = previous?.pivotPath ?? input.pivotId
  const definition = state?.pivotDefinitions.get(owner)
  const host = state?.file.sheets.find((sheet) =>
    sheet.pivotTables.some((p) => p.path === owner),
  )
  if (!state || !definition || !host) throw new Error(t('appPivotDefNotLoaded'))
  const field = definition.fields.findIndex((meta) => meta.name === input.field)
  const meta = definition.fields[field]
  const dimensions = [
    ...definition.rowFields,
    ...definition.colFields,
    ...definition.pageFields.map((p) => p.field),
  ]
  const domain =
    meta && meta.grouping === undefined && dimensions.includes(field)
      ? timelineDomainOf(meta.sharedItems, definition.fieldItems[field] ?? [], state.file.date1904 === true)
      : null
  if (!domain) throw new Error(t('appTimelineNoDateFields'))
  if (!input.enabled && !previous) return
  const level = input.level ?? previous?.level ?? 'month'
  const selectionLevel = input.range === undefined ? previous?.selectionLevel ?? level : input.selectionLevel ?? input.level ?? 'month'
  let range = input.enabled ? input.range === undefined ? previous?.range ?? null : input.range : null
  let dates = range && timelineCalendarRange(range)
  const limits = previous?.dateBounds ?? timelineCalendarRange({ start: domain.minMonth, end: domain.maxMonth })
  if (dates && (dates.start < limits.start || dates.end > limits.end)) {
    if (!['year', 'quarter'].includes(selectionLevel) || dates.end < limits.start || dates.start > limits.end)
      throw new Error(t('appTimelineEmptyRange'))
    dates = range = { start: dates.start < limits.start ? limits.start : dates.start, end: dates.end > limits.end ? limits.end : dates.end }
  }
  const prior = previous?.range && timelineCalendarRange(previous.range)
  const changeFilter = prior?.start !== dates?.start || prior?.end !== dates?.end
  if (!previous && fieldsWithFilterPanel(ctx, input.pivotId).has(field))
    throw new Error(t('appFieldFilterTaken'))
  const selection = timelineSelection(domain, range)
  if (selection?.length === 0) throw new Error(t('appTimelineEmptyRange'))
  let next: TimelineUiState | null = input.enabled
    ? {
        ...domain,
        id: previous?.id ?? crypto.randomUUID(),
        sheetId: host.id,
        pivotPath: owner,
        field,
        fieldName: input.field,
        ...previous,
        level, selectionLevel, range,
      }
    : null
  let connectionsChanged = false
  if (next && input.connectedPivotIds) {
    const paths = checkedReportPaths(ctx, next, input.connectedPivotIds)
    connectionsChanged = !sameReports(paths, reportPaths(next))
    if (connectionsChanged) {
      const pivotPath = paths[0]!
      const target = state.pivotDefinitions.get(pivotPath)!
      const field = target.fields.findIndex(meta => meta.name === input.field)
      const domain = reportDateDomain(target, field, state.file.date1904 === true)!
      next = { ...next, ...domain, pivotPath, field, pivotPaths: paths }
    }
  }
  if (previous && next && !changeFilter && !connectionsChanged && level === (previous.level ?? 'month') &&
      selectionLevel === (previous.selectionLevel ?? 'month')) return
  changeFilterPanel(
    ctx,
    state.editJournal.timelines,
    ctx.setTimelines,
    previous,
    next,
    selection,
    changeFilter || connectionsChanged,
  )
}

export function handleCreateTimeline(ctx: PivotActionContext, field: number): string | null {
  const picker = ctx.timelinePicker
  const name = picker?.fields.find((option) => option.field === field)?.name
  if (!picker || !name) return t('appSlicerPivotStale')
  try {
    setPivotTimeline(ctx, { pivotId: picker.pivotPath, field: name, enabled: true, range: null })
    ctx.setMessage(t('appTimelineCreated', { name }))
    return null
  } catch (error) {
    return error instanceof Error ? error.message : t('appSlicerFilterFailed')
  }
}

function updateTimeline(
  ctx: PivotActionContext,
  id: string,
  enabled: boolean,
  range: TimelineRange | undefined,
  level?: TimelineLevel,
): void {
  const panel = ctx.timelines.find((entry) => entry.id === id)
  if (!panel) return
  try {
    setPivotTimeline(ctx, { pivotId: panel.pivotPath, field: panel.fieldName, enabled, range, level: level ?? panel.level })
    if (range === undefined) return
    ctx.setMessage(
      t(!enabled ? 'appTimelineRemoved' : range ? 'appTimelineApplied' : 'appTimelineCleared', {
        name: panel.caption ?? panel.fieldName,
      }),
    )
  } catch (error) {
    ctx.setMessage(error instanceof Error ? error.message : t('appSlicerFilterFailed'))
  }
}

export function handleTimelineRange(
  ctx: PivotActionContext,
  id: string,
  range: TimelineRange | undefined,
  level?: TimelineLevel,
): void {
  updateTimeline(ctx, id, true, range, level)
}

export function handleRemoveTimeline(ctx: PivotActionContext, id: string): void {
  updateTimeline(ctx, id, false, null)
}

export function restoreTimelinePanels(
  state: LazyWorkbookState,
  entries: readonly WorkbookTimelinePart[],
): TimelineUiState[] {
  return entries.flatMap((entry) => {
    const definition = state.pivotDefinitions.get(entry.pivotPath)
    const field = definition?.fields.findIndex((meta) => meta.name === entry.sourceName) ?? -1
    const meta = definition?.fields[field]
    if (!meta || !definition) return []
    const domain = timelineDomainOf(meta.sharedItems, definition.fieldItems[field] ?? [], state.file.date1904 === true)
    if (!domain) return []
    return [
      {
        ...entry,
        members: domain.members,
        id: crypto.randomUUID(),
        field,
        fieldName: entry.sourceName,
      },
    ]
  })
}

/// Restores slicer panels from the file's x14 parts after the pivot
/// definitions have loaded (open flow). Best effort: an entry whose pivot,
/// field, or member list cannot be resolved is skipped — its parts stay in
/// the file untouched (and invisible) rather than blocking the open.
export function restoreSlicerPanels(
  state: LazyWorkbookState,
  entries: readonly WorkbookSlicerPart[],
): SlicerUiState[] {
  const slicers: SlicerUiState[] = []
  for (const entry of entries) {
    if (entry.olap || entry.pivotCacheDefinitionPath === null) continue
    const reports = state.file.sheets.flatMap(sheet => sheet.pivotTables
      .filter(pivot => pivot.cachePath === entry.pivotCacheDefinitionPath)
      .map(pivot => ({ sheet, pivot })))
    const paths = entry.pivotPaths ?? (reports.length === 1 ? [reports[0]!.pivot.path] : [])
    if (!paths.every(path => reports.some(report => report.pivot.path === path))) continue
    const host = reports.find(report => report.pivot.path === paths[0])
    if (!host) continue
    const definition = state.pivotDefinitions.get(host.pivot.path)
    if (!definition) continue
    const field = definition.fields.findIndex((meta) => meta.name === entry.sourceName)
    if (field < 0) continue
    const fieldName = definition.fields[field]?.name || t('appFieldN', { n: field + 1 })
    const members = slicerMembers(definition, field)
    if (members.length === 0) continue
    const selectedX = entry.selectedItems === null ? null : new Set(entry.selectedItems)
    const selected =
      selectedX === null
        ? members.map((item) => item.member)
        : members.filter((item) => selectedX.has(item.x)).map((item) => item.member)
    // The control lives on the sheet its worksheet rel names, which for
    // dashboard files is not the pivot's sheet. Saving uses this id to wire
    // the rel/ext/frame; the pivot's sheet would strand the original control
    // and leave one slicer part referenced from two sheets.
    const panelSheetId =
      entry.sheetId !== '' && state.file.sheets.some((sheet) => sheet.id === entry.sheetId)
        ? entry.sheetId
        : host.sheet.id
    slicers.push({
      id: `slicer-${Date.now().toString(36)}-${slicers.length + 1}`,
      sheetId: panelSheetId,
      pivotPath: host.pivot.path,
      pivotPaths: paths,
      field,
      fieldName,
      caption: entry.caption,
      members,
      // A cache with no readable selection (or an all-empty one) restores
      // unfiltered rather than hiding everything.
      selected: selected.length === 0 ? members.map((item) => item.member) : selected,
      name: entry.name,
      partPath: entry.partPath,
      cachePath: entry.cachePath,
      cacheName: entry.cacheName,
    })
  }
  return slicers
}
