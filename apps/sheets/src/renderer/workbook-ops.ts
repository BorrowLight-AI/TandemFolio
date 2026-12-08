// Modified by TandemFolio contributors for native statistical PivotTable aggregations.
/**
 * Workbook operation appliers for the sheets renderer.
 *
 * AI DSL operations (pivot / table / table-column adds) and pivot dialog
 * helpers applied against the live Univer runtime. Extracted from App.tsx;
 * every function receives its runtime and state explicitly.
 */
import { readTableStyleMetadata } from '../host/xlsx-pivot-style'
import { resolveTableStyle } from '../shared/table-styles'
import { buildPivotLayout, PivotLayoutError, type PivotLayoutErrorCode } from '../domain/pivot-layout'
import { IUndoRedoService, isDefaultFormat, numfmt } from '@univerjs/core'
import { RangeThemeStyle, SheetRangeThemeService } from '@univerjs/sheets'
import { TableColumnDataTypeEnum } from '@univerjs/sheets-table'
import type {
  AddPivotOperation,
  AddTableColumnOperation,
  AddTableOperation,
  AddTableRowOperation,
  DeleteTableColumnOperation,
  DeleteTableRowOperation,
} from '../domain/workbook-dsl'
import { columnLabel, parseAddress, parseRange } from '../domain/cell-address'
import { renameRefSheet } from '../domain/chart-visual'
import type { WorkbookVisualObject } from '../shared/desktop-api'
import {
  recordPivotAdd,
  recordPivotCacheRefresh,
  recordPivotRefreshUpdate,
  recordTableAdd,
  removeTableAdd,
  updateTableAdd,
} from './edit-journal'
import { t, type StringKey } from './i18n/locale'
import type { OoXmlPivotConfig, PivotField } from './PivotDialog'
import type { PivotDefinition } from '../gateway/xlsx-pivot'
import {
  applyFormatPatchToRange,
  nextSessionPivotName,
  pushWorkbookUndo,
  nextSessionTableName,
} from './univer-sync'
import type { LazyWorkbookState, UniverRuntime, UniverWorksheet } from './univer-state'
import { DATE_1904_OFFSET, isCalendarDatePattern } from './numfmt-fix'

/** Register a palette once on this Univer workbook. The table itself owns the undoable style selection. */
export function nativeTableTheme(
  runtime: UniverRuntime,
  unitId: string,
  file: LazyWorkbookState['file'] | undefined,
  style: string = 'TableStyleMedium2',
  bandedRows = true,
): string {
  const name = `xlsx-table-${bandedRows ? 'banded' : 'plain'}-${style}`
  const themes = runtime.univer.__getInjector().get(SheetRangeThemeService)
  if (themes.getALLRegisterThemes(unitId).includes(name)) return name
  const palette = readTableStyleMetadata(style, file?.themeColors, file?.customTableStyles)
  const band = (background?: string, color?: string) => ({
    ...(background && { bg: { rgb: background } }),
    ...(color && { cl: { rgb: color } }),
  })
  themes.registerRangeTheme(unitId, new RangeThemeStyle(name, {
    wholeStyle: band(palette.wholeTableFill, palette.bodyFontColor),
    headerRowStyle: band(palette.headerFill, palette.headerFontColor),
    ...(bandedRows && {
      firstRowStyle: band(palette.stripeFill),
      secondRowStyle: band(palette.secondRowStripeFill ?? palette.wholeTableFill),
    }),
  }))
  return name
}

export async function applyWorkbookTableAdd(
  runtime: UniverRuntime,
  state: Pick<LazyWorkbookState, 'editJournal'> & Partial<Pick<LazyWorkbookState, 'file'>>,
  op: AddTableOperation,
): Promise<void> {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const worksheet = workbook?.getSheetBySheetId(op.sheetId)
  if (!workbook || !worksheet) throw new Error(`Unknown sheet: ${op.sheetId}`)
  const style = op.style === undefined ? undefined : resolveTableStyle(op.style, state.file?.customTableStyles)
  const bounds = parseRange(op.range)
  if (bounds.endRow <= bounds.startRow) {
    throw new Error(t('appTableNeedsRows'))
  }
  const width = bounds.endColumn - bounds.startColumn + 1
  if (width > 1_000) throw new Error(t('appTableTooWide'))
  const fileTables = (state.file?.sheets ?? []).flatMap(sheet => sheet.tables.map(table => ({
    name: table.name, sheetId: sheet.id, area: table.range,
  })))
  const existing = [...fileTables, ...state.editJournal.tableAdds]
  const name = op.name ?? nextSessionTableName(state.editJournal, fileTables.flatMap(table => table.name ? [table.name] : []))
  if (existing.some(table => table.name?.toLowerCase() === name.toLowerCase())) {
    throw new Error(t('appTableNameUsed', { name }))
  }
  for (const table of existing) {
    if (table.sheetId !== op.sheetId) continue
    const apart =
      bounds.endRow < table.area.startRow ||
      table.area.endRow < bounds.startRow ||
      bounds.endColumn < table.area.startColumn ||
      table.area.endColumn < bounds.startColumn
    if (!apart) {
      throw new Error(t('appTableOverlapsSession', { name: table.name ?? '' }))
    }
  }
  const headerValues =
    worksheet.getRange(bounds.startRow, bounds.startColumn, 1, width).getValues()[0] ?? []
  const columnNames: string[] = []
  const changedHeaders: number[] = []
  const used = new Set<string>()
  for (let index = 0; index < width; index += 1) {
    const raw = String(headerValues[index] ?? '')
    const base = raw.trim().slice(0, 255) || `Column${index + 1}`
    let candidate = base
    for (let suffix = 2; used.has(candidate.toLowerCase()); suffix += 1) {
      candidate = `${base.slice(0, 255 - String(suffix).length)}${suffix}`
    }
    used.add(candidate.toLowerCase())
    columnNames.push(candidate)
    if (candidate !== raw) changedHeaders.push(index)
  }
  const tableId = `table-${crypto.randomUUID()}`
  const bandedRows = op.bandedRows ?? true
  const addition = { sheetId: op.sheetId, area: bounds, name, columnNames, ...(style && { style }), bandedRows }
  const journal = state.editJournal
  const batch = runtime.univer.__getInjector().get(IUndoRedoService).__tempBatchingUndoRedo(workbook.getId())
  let created = false
  try {
    const added = await worksheet.addTable(name, bounds, tableId, {
      tableStyleId: nativeTableTheme(runtime, workbook.getId(), state.file, style, bandedRows),
      columns: columnNames.map((displayName, index) => ({
        id: `${tableId}-col-${index}`,
        displayName,
        dataType: TableColumnDataTypeEnum.None,
        formula: '',
        meta: {},
        style: {},
      })),
    })
    if (!added) throw new Error(t('appTableCreateFailed'))
    created = true
    for (const index of changedHeaders) worksheet.getRange(bounds.startRow, bounds.startColumn + index).setValue(columnNames[index]!)
    recordTableAdd(journal, addition)
    pushWorkbookUndo(runtime, {
      undo: () => { removeTableAdd(journal, op.sheetId, name) },
      redo: () => recordTableAdd(journal, addition),
    })
  } catch (error) {
    batch.dispose()
    if (created && runtime.univerAPI.getActiveWorkbook()?.getId() === workbook.getId()) await runtime.univerAPI.undo()
    throw error
  }
  batch.dispose()
}

/// AI add_table_row: inserts one or more rows into a session-added table.
/// The row index is 1-based within the data region (header = row 0).
export function applyAiTableRowAdd(
  runtime: UniverRuntime,
  state: LazyWorkbookState,
  op: AddTableRowOperation,
): void {
  const tableEntry = state.editJournal.tableAdds.find(
    (t) => t.sheetId === op.sheetId && t.name.toLowerCase() === op.tableName.toLowerCase(),
  )
  if (!tableEntry) throw new Error(`Table "${op.tableName}" not found in session journal.`)
  const worksheet = runtime.univerAPI.getActiveWorkbook()?.getSheetBySheetId(op.sheetId)
  if (!worksheet) throw new Error(`Unknown sheet: ${op.sheetId}`)
  const count = op.count ?? 1
  const dataRows = tableEntry.area.endRow - tableEntry.area.startRow
  // row is 1-based within data region; default = append at end
  const insertDataRow = op.row ?? dataRows + 1
  // Absolute sheet row: header is tableEntry.area.startRow (0-based),
  // data starts at startRow + 1.  Insert before this row in the sheet.
  const sheetRow = tableEntry.area.startRow + insertDataRow
  worksheet.insertRowsBefore(sheetRow, count)
  // Expand the journal entry's area
  updateTableAdd(state.editJournal, op.sheetId, op.tableName, {
    area: { ...tableEntry.area, endRow: tableEntry.area.endRow + count },
  })
}

/// AI delete_table_row: removes one or more rows from a session-added table.
export function applyAiTableRowDelete(
  runtime: UniverRuntime,
  state: LazyWorkbookState,
  op: DeleteTableRowOperation,
): void {
  const tableEntry = state.editJournal.tableAdds.find(
    (t) => t.sheetId === op.sheetId && t.name.toLowerCase() === op.tableName.toLowerCase(),
  )
  if (!tableEntry) throw new Error(`Table "${op.tableName}" not found in session journal.`)
  const worksheet = runtime.univerAPI.getActiveWorkbook()?.getSheetBySheetId(op.sheetId)
  if (!worksheet) throw new Error(`Unknown sheet: ${op.sheetId}`)
  const count = op.count ?? 1
  const sheetRow = tableEntry.area.startRow + op.row // 1-based data row → absolute
  worksheet.deleteRows(sheetRow, count)
  updateTableAdd(state.editJournal, op.sheetId, op.tableName, {
    area: { ...tableEntry.area, endRow: tableEntry.area.endRow - count },
  })
}

/// AI delete_table_column: removes one or more columns from a session-added table.
export function applyAiTableColumnDelete(
  runtime: UniverRuntime,
  state: LazyWorkbookState,
  op: DeleteTableColumnOperation,
): void {
  const tableEntry = state.editJournal.tableAdds.find(
    (t) => t.sheetId === op.sheetId && t.name.toLowerCase() === op.tableName.toLowerCase(),
  )
  if (!tableEntry) throw new Error(`Table "${op.tableName}" not found in session journal.`)
  const worksheet = runtime.univerAPI.getActiveWorkbook()?.getSheetBySheetId(op.sheetId)
  if (!worksheet) throw new Error(`Unknown sheet: ${op.sheetId}`)
  const count = op.count ?? 1
  const sheetCol = tableEntry.area.startColumn + op.column - 1
  worksheet.deleteColumns(sheetCol, count)
  const newCols = [...tableEntry.columnNames]
  newCols.splice(op.column - 1, count)
  updateTableAdd(state.editJournal, op.sheetId, op.tableName, {
    area: { ...tableEntry.area, endColumn: tableEntry.area.endColumn - count },
    columnNames: newCols,
  })
}

export function applyAiTableColumnAdd(
  runtime: UniverRuntime,
  state: LazyWorkbookState,
  op: AddTableColumnOperation,
): void {
  const tableEntry = state.editJournal.tableAdds.find(
    (t) => t.sheetId === op.sheetId && t.name.toLowerCase() === op.tableName.toLowerCase(),
  )
  if (!tableEntry) throw new Error(`Table "${op.tableName}" not found in session journal.`)
  const worksheet = runtime.univerAPI.getActiveWorkbook()?.getSheetBySheetId(op.sheetId)
  if (!worksheet) throw new Error(`Unknown sheet: ${op.sheetId}`)
  const count = op.count ?? 1
  const tableCols = tableEntry.area.endColumn - tableEntry.area.startColumn + 1
  const insertTableCol = op.column ?? tableCols + 1
  const sheetCol = tableEntry.area.startColumn + insertTableCol - 1
  worksheet.insertColumnsBefore(sheetCol, count)
  // Update column names list (insert placeholder(s) before insertTableCol-1)
  const newCols = [...tableEntry.columnNames]
  for (let i = 0; i < count; i += 1) {
    const colName = i === 0 ? op.columnName : `${op.columnName}${i + 1}`
    newCols.splice(insertTableCol - 1 + i, 0, colName)
  }
  // Write the header cell(s) so the worksheet reflects the new name(s)
  for (let i = 0; i < count; i += 1) {
    worksheet
      .getRange(tableEntry.area.startRow, sheetCol + i)
      .setValue(newCols[insertTableCol - 1 + i] ?? '')
  }
  updateTableAdd(state.editJournal, op.sheetId, op.tableName, {
    area: { ...tableEntry.area, endColumn: tableEntry.area.endColumn + count },
    columnNames: newCols,
  })
}

/**
 * Reads pivot inputs from the model rather than the rendered grid. Rendered
 * values can be clipped to #### or shortened to the column width. Calendar
 * serials loaded from a 1904 workbook are shifted only when they are static;
 * formula results already use Univer's 1900-based calculation epoch.
 */
export function readPivotSourceGrid(
  range: {
    getRawValues(): unknown[][]
    getNumberFormats(): string[][]
    getFormulas(): string[][]
  },
  date1904: boolean,
): (string | number | boolean | null)[][] {
  const patterns = range.getNumberFormats()
  const formulas = date1904 ? range.getFormulas() : null
  return (range.getRawValues() as (string | number | boolean | null)[][]).map((row, rowOffset) =>
    row.map((value, columnOffset) => {
      if (typeof value !== 'number') return value
      const pattern = patterns[rowOffset]?.[columnOffset] ?? ''
      if (pattern === '' || isDefaultFormat(pattern)) return value
      const shift =
        formulas !== null &&
        isCalendarDatePattern(pattern) &&
        (formulas[rowOffset]?.[columnOffset] ?? '') === ''
          ? DATE_1904_OFFSET
          : 0
      try {
        return numfmt.format(pattern, value + shift, { nbsp: true, throws: false })
      } catch {
        return value
      }
    }),
  )
}

const PIVOT_ERROR_LABELS: Record<PivotLayoutErrorCode, StringKey> = {
  sourceNeedsRows: 'appPivotSourceNeedsRows',
  sourceRowLimit: 'appPivotSourceRowLimit',
  sourceColLimit: 'appPivotSourceColLimit',
  headerBlank: 'appPivotHeaderBlank',
  headerDuplicate: 'appPivotHeaderDuplicate',
  fieldNotHeader: 'appPivotFieldNotHeader',
  calcFieldNameClash: 'appCalcFieldNameClash',
  calcFieldNameDuplicate: 'appCalcFieldNameDuplicate',
  valueFilterFieldMissing: 'appValueFilterFieldMissing',
  tooManyRowItems: 'appPivotTooManyRowItems',
  tooManyColItems: 'appPivotTooManyColItems',
  tooManyColLines: 'appPivotTooManyColLines',
  tooManyRowLines: 'appPivotTooManyRowLines',
  needsValues: 'appPivotNeedsValues',
  baseFieldMissing: 'appPivotBaseFieldMissing',
  baseFieldNotAxis: 'appPivotBaseFieldNotAxis',
  baseItemMissing: 'appPivotBaseItemMissing',
}

export function applyAiPivotAdd(
  runtime: UniverRuntime,
  state: LazyWorkbookState,
  op: AddPivotOperation,
  relayout?: {
    readonly pivotPath: string
    readonly cachePath: string
    readonly oldBounds: {
      startRow: number
      startColumn: number
      endRow: number
      endColumn: number
    }
  },
): string | void {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const sourceSheet = workbook?.getSheetBySheetId(op.sheetId)
  const targetSheetId = op.targetSheetId ?? op.sheetId
  const targetSheet = workbook?.getSheetBySheetId(targetSheetId)
  if (!sourceSheet) throw new Error(`Unknown sheet: ${op.sheetId}`)
  if (!targetSheet) throw new Error(`Unknown sheet: ${targetSheetId}`)
  if (
    state.editJournal.sheets.added.has(op.sheetId) ||
    state.editJournal.sheets.added.has(targetSheetId)
  ) {
    throw new Error(t('appPivotOnAddedSheet'))
  }
  const source = parseRange(op.sourceRange)
  const sourceRows = source.endRow - source.startRow + 1
  const sourceColumns = source.endColumn - source.startColumn + 1
  if (sourceRows < 2) throw new Error(t('appPivotSourceNeedsRows'))
  if (sourceRows > 10_001) throw new Error(t('appPivotSourceRowLimit'))
  if (sourceColumns > 200) throw new Error(t('appPivotSourceColLimit'))

  // Univer's Nullable<CellValue> narrows to the scalar union we aggregate
  // over; undefined behaves like an empty cell throughout.
  const grid = readPivotSourceGrid(
    sourceSheet.getRange(source.startRow, source.startColumn, sourceRows, sourceColumns),
    state.file.date1904 === true,
  )
  let layout: ReturnType<typeof buildPivotLayout>
  try {
    layout = buildPivotLayout(grid, op, {
      subtotal: t('appPivotSubtotal'),
      grandTotal: 'Grand Total',
    })
  } catch (error) {
    if (error instanceof PivotLayoutError)
      throw new Error(t(PIVOT_ERROR_LABELS[error.code], error.params))
    throw error
  }
  const { matrix, definition } = layout
  const anchor = parseAddress(op.targetCell)
  const height = matrix.length
  const width = matrix[0]?.length ?? 0
  const location = {
    startRow: anchor.row,
    startColumn: anchor.column,
    endRow: anchor.row + height - 1,
    endColumn: anchor.column + width - 1,
  }
  if (
    targetSheetId === op.sheetId &&
    location.startRow <= source.endRow &&
    source.startRow <= location.endRow &&
    location.startColumn <= source.endColumn &&
    source.startColumn <= location.endColumn
  ) {
    throw new Error(t('appPivotOverlapSource'))
  }
  const targetMeta = state.file.sheets.find((sheet) => sheet.id === targetSheetId)
  for (const existing of targetMeta?.pivotRanges ?? []) {
    // When editing itself, overlapping the old output area is expected.
    if (
      relayout &&
      existing.startRow === relayout.oldBounds.startRow &&
      existing.startColumn === relayout.oldBounds.startColumn &&
      existing.endRow === relayout.oldBounds.endRow &&
      existing.endColumn === relayout.oldBounds.endColumn
    ) {
      continue
    }
    if (
      location.startRow <= existing.endRow &&
      existing.startRow <= location.endRow &&
      location.startColumn <= existing.endColumn &&
      existing.startColumn <= location.endColumn
    ) {
      throw new Error(t('appPivotOverlapExisting'))
    }
  }
  for (const pivot of state.editJournal.pivotAdds) {
    if (pivot.sheetId !== targetSheetId) continue
    if (
      location.startRow <= pivot.location.endRow &&
      pivot.location.startRow <= location.endRow &&
      location.startColumn <= pivot.location.endColumn &&
      pivot.location.startColumn <= location.endColumn
    ) {
      throw new Error(t('appPivotOverlapSession', { name: pivot.name }))
    }
  }

  // When editing an existing pivot, name is just a placeholder — the saver
  // keeps the original name from the file.
  const name = relayout ? 'PivotEdit' : (op.name ?? nextSessionPivotName(state.editJournal))
  if (
    !relayout &&
    state.editJournal.pivotAdds.some((pivot) => pivot.name.toLowerCase() === name.toLowerCase())
  ) {
    throw new Error(t('appPivotNameUsed', { name }))
  }

  let output = matrix
  if (relayout) {
    const old = relayout.oldBounds
    // Grown parts must be empty (same criteria as refresh growth); shrunken
    // parts are cleared via the union write.
    const assertEmpty = (row: number, column: number, rows: number, columns: number): void => {
      if (rows <= 0 || columns <= 0) return
      const values = targetSheet.getRange(row, column, rows, columns).getValues() as (
        string | number | boolean | null | undefined
      )[][]
      if (
        values.some((line) =>
          line.some((value) => value !== null && value !== undefined && value !== ''),
        )
      ) {
        throw new Error(t('appPivotRelayoutOverlap'))
      }
    }
    assertEmpty(old.endRow + 1, old.startColumn, location.endRow - old.endRow, width)
    assertEmpty(
      old.startRow,
      old.endColumn + 1,
      Math.min(old.endRow, location.endRow) - old.startRow + 1,
      location.endColumn - old.endColumn,
    )
    const totalRows = Math.max(height, old.endRow - old.startRow + 1)
    const totalColumns = Math.max(width, old.endColumn - old.startColumn + 1)
    const padded = Array.from({ length: totalRows }, (_, rowIndex) => {
      const row = matrix[rowIndex] ?? []
      return Array.from({ length: totalColumns }, (_, colIndex) => row[colIndex] ?? null)
    })
    output = padded
  }
  const additionPayload: Parameters<typeof recordPivotAdd>[1] = {
    sheetId: targetSheetId,
    sourceSheetId: op.sheetId,
    sourceArea: {
      startRow: source.startRow,
      startColumn: source.startColumn,
      endRow: source.endRow,
      endColumn: source.endColumn,
    },
    location,
    name,
    ...definition,
  }
  const journal = state.editJournal
  const batch = runtime.univer
    .__getInjector()
    .get(IUndoRedoService)
    .__tempBatchingUndoRedo(workbook!.getId())
  try {
    targetSheet
      .getRange(anchor.row, anchor.column, output.length, output[0]!.length)
      .setValues(
        output as unknown as Parameters<ReturnType<UniverWorksheet['getRange']>['setValues']>[0],
      )
    // Apply numFmt to value columns (data rows, skip header and grand total).
    // Only applicable when there is no column field.
    for (const { columnOffset, format } of layout.numberFormats) {
      const dataHeight = height - 2
      if (dataHeight <= 0) continue
      const column = columnLabel(anchor.column + columnOffset)
      const first = anchor.row + 2
      applyFormatPatchToRange(
        targetSheet.getRange(`${column}${first}:${column}${first + dataHeight - 1}`),
        { numberFormat: format },
      )
    }

    if (!relayout) {
      const append = () => recordPivotAdd(journal, additionPayload)
      append()
      pushWorkbookUndo(runtime, {
        undo: () => {
          const index = journal.pivotAdds.indexOf(additionPayload)
          if (index >= 0) journal.pivotAdds.splice(index, 1)
        },
        redo: append,
      })
      return name
    }

    const { pivotPath, cachePath, oldBounds } = relayout
    const priorDefinition = state.pivotDefinitions.get(pivotPath)
    const priorUpdate = journal.pivotRefreshUpdates.get(pivotPath)
    const priorRefresh = journal.pivotCacheRefresh.has(cachePath)
    const bounds = targetMeta?.pivotRanges.find(
      (range) =>
        range.startRow === oldBounds.startRow &&
        range.startColumn === oldBounds.startColumn &&
        range.endRow === oldBounds.endRow &&
        range.endColumn === oldBounds.endColumn,
    )
    const pivot = targetMeta?.pivotTables.find((entry) => entry.path === pivotPath)
    const previousRef = pivot?.outputRef
    const newRef = `${columnLabel(location.startColumn)}${location.startRow + 1}:${columnLabel(location.endColumn)}${location.endRow + 1}`
    const apply = () => {
      recordPivotCacheRefresh(journal, cachePath)
      recordPivotRefreshUpdate(journal, pivotPath, cachePath, targetSheetId, newRef, additionPayload)
      state.pivotDefinitions.delete(pivotPath)
      if (bounds) Object.assign(bounds, location)
      if (pivot) pivot.outputRef = newRef
    }
    apply()
    pushWorkbookUndo(runtime, {
      undo: () => {
        if (!priorRefresh) journal.pivotCacheRefresh.delete(cachePath)
        if (priorUpdate) journal.pivotRefreshUpdates.set(pivotPath, priorUpdate)
        else journal.pivotRefreshUpdates.delete(pivotPath)
        if (priorDefinition) state.pivotDefinitions.set(pivotPath, priorDefinition)
        if (bounds) Object.assign(bounds, oldBounds)
        if (pivot && previousRef !== undefined) pivot.outputRef = previousRef
      },
      redo: apply,
    })
  } finally {
    batch.dispose()
  }
}

export function pivotConfigToOpParts(
  config: OoXmlPivotConfig,
  fields: readonly PivotField[],
):
  | string
  | Pick<AddPivotOperation, 'rowFields' | 'columnField' | 'groupings' | 'filters' | 'values'> {
  // Multi-level rows: mapped to field captions in the dialog's order (outer
  // first).
  const rowFieldLabels: string[] = []
  for (const rowFieldIndex of config.rowFieldIndices) {
    const label = fields[rowFieldIndex]?.label
    if (!label) return t('appInvalidRowField')
    rowFieldLabels.push(label)
  }
  if (rowFieldLabels.length === 0) return t('appNeedRowField')
  // Multi-level columns: mapped to field captions in the dialog's order (outer
  // first); empty array = no column dimension.
  const columnFieldLabels: string[] = []
  for (const colFieldIndex of config.colFieldIndices) {
    const label = fields[colFieldIndex]?.label
    if (!label) return t('appInvalidColumnField')
    columnFieldLabels.push(label)
  }
  // Grouping modes: field index → field caption (DSL groupings reference
  // fields by caption).
  const groupingEntries: NonNullable<AddPivotOperation['groupings']> = []
  for (const { fieldIndex: groupedField, rule } of config.groupings) {
    const label = fields[groupedField]?.label
    if (!label) return t('appInvalidGroupField')
    groupingEntries.push(
      rule.kind === 'date'
        ? { kind: 'date', field: label, dateUnit: rule.dateUnit }
        : { kind: 'range', field: label, rangeStep: rule.rangeStep },
    )
  }
  // Filters: label filters by field caption; value filters apply to the
  // level-1 row field.
  const filterOps: NonNullable<AddPivotOperation['filters']> = []
  for (const { fieldIndex: filteredField, rule } of config.labelFilters) {
    const label = fields[filteredField]?.label
    if (!label) return t('appInvalidLabelFilterField')
    filterOps.push({ kind: 'label', field: label, op: rule.op, value: rule.value.trim() })
  }
  for (const { valueIndex, rule } of config.valueFilters) {
    filterOps.push({
      kind: 'value',
      field: rowFieldLabels[0]!,
      valueIndex,
      op: rule.op,
      ...(rule.count !== undefined ? { count: rule.count } : {}),
      ...(rule.from !== undefined ? { from: rule.from } : {}),
      ...(rule.to !== undefined ? { to: rule.to } : {}),
    })
  }
  let valueFields: AddPivotOperation['values']
  try {
    valueFields = config.values.map((v) => {
      // Calculated fields: field is the new field name, aggregation fixed to
      // sum, formula passed to the DSL verbatim.
      if (v.formula !== undefined) {
        return {
          field: (v.calcName ?? '').trim(),
          agg: 'sum' as const,
          formula: v.formula.trim(),
          ...(v.showDataAs !== undefined ? { showDataAs: v.showDataAs, baseField: v.baseField, baseItem: v.baseItem } : {}),
        }
      }
      const label = fields[v.fieldIndex]?.label
      if (!label) throw new Error(t('appInvalidValueFieldIndex', { index: v.fieldIndex }))
      return {
        field: label,
        agg: v.agg,
        ...(v.showDataAs !== undefined ? { showDataAs: v.showDataAs, baseField: v.baseField, baseItem: v.baseItem } : {}),
      }
    })
  } catch (error) {
    return error instanceof Error ? error.message : t('appInvalidValueField')
  }
  return {
    rowFields: rowFieldLabels,
    ...(columnFieldLabels.length > 0 ? { columnField: columnFieldLabels } : {}),
    ...(groupingEntries.length > 0 ? { groupings: groupingEntries } : {}),
    ...(filterOps.length > 0 ? { filters: filterOps } : {}),
    values: valueFields,
  }
}

export function renameChartRefsForSheet(
  state: LazyWorkbookState,
  oldName: string,
  newName: string,
): void {
  const renameSeries = <
    T extends {
      valuesRef?: string | undefined
      categoriesRef?: string | undefined
    },
  >(
    entry: T,
  ): T => ({
    ...entry,
    ...(entry.valuesRef === undefined
      ? {}
      : { valuesRef: renameRefSheet(entry.valuesRef, oldName, newName) }),
    ...(entry.categoriesRef === undefined
      ? {}
      : { categoriesRef: renameRefSheet(entry.categoriesRef, oldName, newName) }),
  })
  const renameVisual = (visual: WorkbookVisualObject): WorkbookVisualObject =>
    visual.chart
      ? { ...visual, chart: { ...visual.chart, series: visual.chart.series.map(renameSeries) } }
      : visual
  state.file.visuals.forEach((visual, at) => {
    state.file.visuals[at] = renameVisual(visual)
  })
  state.editJournal.visualAdds.forEach((visual, at) => {
    state.editJournal.visualAdds[at] = renameVisual(visual)
  })
  for (const [chartPath, edit] of state.editJournal.chartEdits) {
    if (edit.series === undefined && edit.seriesSet === undefined) continue
    state.editJournal.chartEdits.set(chartPath, {
      ...edit,
      ...(edit.series === undefined ? {} : { series: edit.series.map(renameSeries) }),
      ...(edit.seriesSet === undefined ? {} : { seriesSet: edit.seriesSet.map(renameSeries) }),
    })
  }
}

export function pivotMemberCaption(
  definition: PivotDefinition,
  field: number,
  member: number,
): string {
  const item = definition.fieldItems[field]?.[member]
  if (!item || item.x === null) return ''
  return String(definition.fields[field]?.sharedItems[item.x] ?? '')
}

export function pivotColLineLabel(
  definition: PivotDefinition,
  line: PivotDefinition['colLines'][number],
): string {
  if (line.t === 'grand') return 'Grand Total'
  if (line.t === 'blank') return ''
  const levels = line.t === 'data' ? definition.colFields.length : line.depth
  const parts: string[] = []
  for (let level = 0; level < levels; level += 1) {
    const field = definition.colFields[level]
    const member = line.members[level]
    if (field === undefined || member === null || member === undefined) continue
    parts.push(
      field === -2
        ? (definition.dataFields[member]?.name ?? '')
        : pivotMemberCaption(definition, field, member),
    )
  }
  if (line.t === 'default') parts.push(t('appPivotSubtotal'))
  // Without column dimensions, the single data column's caption is the
  // data-field name.
  if (parts.length === 0) return definition.dataFields[line.dataField]?.name ?? ''
  return parts.join(' ')
}

export function preparePivotOutput(
  target: UniverWorksheet,
  grown: PivotDefinition,
  data: readonly (readonly (number | null)[])[],
  oldBounds: { startRow: number; startColumn: number; endRow: number; endColumn: number },
) {
  const labelCols = Math.max(1, grown.rowFields.length)
  if (grown.firstDataRow !== 1 || grown.firstDataCol !== labelCols) {
    throw new Error(t('appPivotGrowUnsupported'))
  }
  const width = labelCols + (data[0]?.length ?? 0)
  const height = 1 + data.length

  // Newly occupied areas (the downward/rightward growth) must be empty to
  // avoid overwriting user content.
  const assertAreaEmpty = (row: number, column: number, rows: number, columns: number): void => {
    if (rows <= 0 || columns <= 0) return
    const area = target.getRange(row, column, rows, columns)
    const values = area.getValues() as (
      string | number | boolean | null | undefined
    )[][]
    if (
      values.some((line) =>
        line.some((value) => value !== null && value !== undefined && value !== ''),
      ) || area.getFormulas().some(line => line.some(Boolean))
    ) {
      throw new Error(t('appPivotGrowConflict'))
    }
  }
  const newEndRow = oldBounds.startRow + height - 1
  const newEndColumn = oldBounds.startColumn + width - 1
  assertAreaEmpty(oldBounds.endRow + 1, oldBounds.startColumn, newEndRow - oldBounds.endRow, width)
  assertAreaEmpty(
    oldBounds.startRow,
    oldBounds.endColumn + 1,
    Math.min(oldBounds.endRow, newEndRow) - oldBounds.startRow + 1,
    newEndColumn - oldBounds.endColumn,
  )

  // Header row: row-field names + each column line's caption.
  const headerRow: (string | number | null)[] = [
    ...(grown.rowFields.length === 0
      ? ['']
      : grown.rowFields.map((field) =>
          field === -2 ? 'Values' : (grown.fields[field]?.name ?? ''),
        )),
    ...grown.colLines.map((line) => pivotColLineLabel(grown, line)),
  ]

  // Row labels: data rows match the baked form (prefix members equal to the
  // previous data row stay blank), subtotal rows write the subtotal label at
  // their depth, and the grand-total row writes "Grand Total" in column 1.
  const block: (string | number | null)[][] = [headerRow]
  let previousMembers: readonly (number | null)[] | null = null
  grown.rowLines.forEach((line, index) => {
    const labels: (string | null)[] = new Array(labelCols).fill(null)
    if (line.t === 'grand') {
      labels[0] = 'Grand Total'
      previousMembers = null
    } else if (line.t === 'default') {
      for (let level = 0; level < line.depth && level < labelCols; level += 1) {
        const field = grown.rowFields[level]
        const member = line.members[level]
        if (field === undefined || member === null || member === undefined) continue
        labels[level] =
          field === -2
            ? (grown.dataFields[member]?.name ?? '')
            : pivotMemberCaption(grown, field, member)
      }
      if (line.depth < labelCols) labels[line.depth] = t('appPivotSubtotal')
    } else if (line.t === 'data') {
      for (let level = 0; level < labelCols; level += 1) {
        const field = grown.rowFields[level]
        const member = line.members[level]
        if (field === undefined || member === null || member === undefined) continue
        if (previousMembers !== null && level < labelCols - 1) {
          let samePrefix = true
          for (let k = 0; k <= level; k += 1) {
            if (previousMembers[k] !== line.members[k]) {
              samePrefix = false
              break
            }
          }
          if (samePrefix) continue
        }
        labels[level] =
          field === -2
            ? (grown.dataFields[member]?.name ?? '')
            : pivotMemberCaption(grown, field, member)
      }
      previousMembers = line.members
    }
    block.push([...labels, ...(data[index] ?? [])])
  })

  // The write area is the union of old and new: when the layout shrinks, the
  // old area's extra rows/columns are cleared too.
  const totalRows = Math.max(height, oldBounds.endRow - oldBounds.startRow + 1)
  const totalColumns = Math.max(width, oldBounds.endColumn - oldBounds.startColumn + 1)
  const padded = Array.from({ length: totalRows }, (_, rowIndex) => {
    const row = block[rowIndex] ?? []
    return Array.from({ length: totalColumns }, (_, colIndex) => row[colIndex] ?? null)
  })
  const outputRef = `${columnLabel(oldBounds.startColumn)}${oldBounds.startRow + 1}:${columnLabel(newEndColumn)}${newEndRow + 1}`
  const range = target.getRange(oldBounds.startRow, oldBounds.startColumn, totalRows, totalColumns)
  return {
    outputRef,
    range,
    write: () => range.setValues(padded as unknown as Parameters<typeof range.setValues>[0]),
  }
}
