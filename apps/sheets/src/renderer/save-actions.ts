/**
 * Modified by TandemFolio contributors: persist explicit clean saves and support forced import checkpoints.
 *
 * The ⌘S save flow: serializes the edit journal and Univer-owned states
 * (filters, CF, DV, notes, defined names) into one saveWorkbookEdits call,
 * with the two-phase split when structural changes entangle additions.
 * Extracted from App.tsx; the App component passes a SaveContext built fresh
 * per call so refs and state never go stale.
 */
import type { WorkbookFile, WorkbookFilterState } from '../shared/desktop-api'
import { ERROR_TYPE_SET, type ErrorType } from '@univerjs/engine-formula'
import {
  isSheetRemoved,
  toSaveChartEdits,
  toSaveEdits,
  toSaveHyperlinkEdits,
  toSavePageSetupStates,
  toSavePivotAdds,
  toSaveSlicers,
  toSaveTimelines,
  toSaveSheetOps,
  toSaveSparklineAdds,
  toSaveStructuralOps,
  toSaveTableAdds,
  toSaveVisualAdds,
  toSaveVisualEdits,
} from './edit-journal'
import { t } from './i18n/locale'
import { showToast } from './toast-bus'
import { captureUndoCarry, hasPendingUndoCarry, stashUndoCarry } from './undo-carry'
import {
  collectCfStates,
  collectDefinedNamesState,
  collectDvStates,
  collectFilterStates,
  collectNoteStates,
} from './univer-sync'
import type { LazyWorkbookState, UniverRuntime, UniverWorksheet } from './univer-state'

/** The App refs/state the save flow needs; built fresh per call. */
export interface SaveContext {
  univerRef: { readonly current: UniverRuntime | null }
  lazyWorkbookRef: { readonly current: LazyWorkbookState | null }
  setMessage: (message: string) => void
  openLazyWorkbook: (opened: WorkbookFile) => void
}

export interface SaveActionSuccess {
  readonly ok: true
  readonly fileName: string
}

export interface SaveActionFailure {
  readonly ok: false
  readonly message: string
}

export interface SaveRecoverySuccess {
  readonly ok: true
  readonly fileName: string
  readonly data: ArrayBuffer
}

export type SaveActionResult = SaveActionSuccess | SaveRecoverySuccess | SaveActionFailure

/**
 * mode 'recovery': assemble the very same payload but hand it to the
 * crash-recovery writer instead of the save pipeline — no dialogs, no status
 * messages, no session swap, the opened file untouched.
 */
export async function handleSave(
  ctx: SaveContext,
  mode: 'save' | 'save-as' | 'recovery',
  quiet = false,
  forceRecovery = false,
): Promise<SaveActionResult | undefined> {
  const state = ctx.lazyWorkbookRef.current
  if (!state) {
    if (mode !== 'recovery') ctx.setMessage(t('appDemoNoSave'))
    return
  }
  const workbook = ctx.univerRef.current?.univerAPI.getActiveWorkbook()
  const edits = toSaveEdits(state.editJournal).map((edit) => {
    if (edit.formula === undefined) return edit
    const live = workbook
      ?.getSheetBySheetId(edit.sheetId)
      ?.getRange(edit.row, edit.column, 1, 1)
      .getValue()
    return live === null ||
      typeof live === 'string' ||
      typeof live === 'boolean' ||
      (typeof live === 'number' && Number.isFinite(live))
      ? { ...edit, value: live }
      : edit
  })
  const structuralOps = toSaveStructuralOps(state.editJournal)
  const chartEdits = toSaveChartEdits(state.editJournal)
  const visualEdits = toSaveVisualEdits(state.editJournal)
  const visualAdditions = toSaveVisualAdds(state.editJournal)
  const tableStyles = [...state.editJournal.tableStyles.values()].filter(
    (edit) => !isSheetRemoved(state.editJournal, edit.sheetId),
  )
  const tableAdditions = toSaveTableAdds(state.editJournal)
  const timelineState = toSaveTimelines(state.editJournal)
  const slicerState = toSaveSlicers(state.editJournal)
  const pivotAdditions = toSavePivotAdds(state.editJournal)
  const sheetOps = toSaveSheetOps(state.editJournal)
  const hyperlinkEdits = toSaveHyperlinkEdits(state.editJournal)
  let filterStates: WorkbookFilterState[]
  try {
    filterStates = collectFilterStates(ctx.univerRef.current, state)
  } catch (error: unknown) {
    const failed = error instanceof Error ? error.message : t('appFilterSnapshotFailed')
    ctx.setMessage(failed)
    if (mode !== 'recovery' && !quiet) showToast(failed, 'error')
    return
  }
  const cfStates = collectCfStates(ctx.univerRef.current, state)
  const dvStates = collectDvStates(ctx.univerRef.current, state)
  const sheetProtections = [...state.editJournal.sheetProtection]
    .filter(([sheetId]) => !isSheetRemoved(state.editJournal, sheetId))
    .map(([sheetId, isProtected]) => ({ sheetId, protected: isProtected }))
  const pageSetupStates = toSavePageSetupStates(state.editJournal)
  const noteStates = collectNoteStates(ctx.univerRef.current, state)
  const pivotCacheRefreshPaths = [...state.editJournal.pivotCacheRefresh]
  // Output-area expansion after layout growth (location ref write-back); the
  // count folds into cacheRefresh.
  const pivotRefreshUpdates = [...state.editJournal.pivotRefreshUpdates.values()].map(
    (update) => ({
      cachePath: update.cachePath,
      sheetId: update.sheetId,
      newOutputRef: update.newOutputRef,
      ...(update.relayout === undefined ? {} : { relayout: update.relayout }),
      pivotPath: update.pivotPath,
      ...(update.rowLines && { rowLines: update.rowLines.map(line => ({ ...line, members: [...line.members] })) }),
      ...(update.colLines && { colLines: update.colLines.map(line => ({ ...line, members: [...line.members] })) }),
      ...(update.memberHiddenItems === undefined
        ? {}
        : {
            memberHiddenItems: update.memberHiddenItems.map(({ field, hiddenItems }) => ({
              field,
              hiddenItems: [...hiddenItems],
            })),
          }),
    }),
  )
  const definedNamesState = collectDefinedNamesState(ctx.univerRef.current, state)
  const themeState =
    state.editJournal.theme.colors === undefined && state.editJournal.theme.fonts === undefined
      ? null
      : {
          ...(state.editJournal.theme.colors === undefined
            ? {}
            : { colors: state.editJournal.theme.colors }),
          ...(state.editJournal.theme.fonts === undefined
            ? {}
            : { fonts: state.editJournal.theme.fonts }),
        }
  const workbookProtectionState =
    state.editJournal.workbookProtection.desired === null
      ? null
      : { lockStructure: state.editJournal.workbookProtection.desired }
  const protectedRangeStates = [...state.editJournal.protectedRangesDirty]
    .filter((sheetId) => !isSheetRemoved(state.editJournal, sheetId))
    .map((sheetId) => ({
      sheetId,
      ranges: (state.sheetProtectedRanges.get(sheetId) ?? []).map(({ name, sqref }) => ({
        name,
        sqref,
      })),
    }))
  // Recalculated formula results: the engine's values are on screen but
  // deliberately kept out of the journal (they must not become literals). Send them
  // separately so the save refreshes each formula cell's cached <v>, keeping its <f>.
  const formulaValues = [...(state.recalc?.overlay ?? [])].flatMap(([sheetId, cells]) =>
    isSheetRemoved(state.editJournal, sheetId)
      ? []
      : [...cells].flatMap(([key, cell]) => {
          if (cell.v === undefined) return []
          const [row, column] = key.split(':').map(Number)
          if (row === undefined || column === undefined) return []
          return [{ sheetId, row, column, value: cell.v }]
        }),
  )
  if (
    workbook &&
    (edits.some((edit) => edit.writeValue) || structuralOps.length || sheetOps.length)
  ) {
    const collect = (sheet: UniverWorksheet, row: number, column: number, original: unknown) => {
      const sheetId = sheet.getSheetId()
      const key = `${row}:${column}`
      if (state.editJournal.cells.get(sheetId)?.get(key)?.hasValue || state.recalc?.overlay.get(sheetId)?.has(key)) return
      const range = sheet.getRange(row, column, 1, 1)
      if (!range.getFormula()) return
      const value = range.getRawValue()
      if (value == null || value === original ||
          (typeof value === 'number' && !Number.isFinite(value)) ||
          (typeof value === 'string' && (value.length > 10_000 || ERROR_TYPE_SET.has(value as ErrorType)))) return
      formulaValues.push({ sheetId, row, column, value })
    }
    if (state.formulaMode && state.flags.preloadComplete) {
      for (const sheet of workbook.getSheets()) {
        const id = sheet.getSheetId()
        if (isSheetRemoved(state.editJournal, id)) continue
        const cached = state.cachedFormulaValues.get(id)
        sheet.getSheet().getCellMatrix().forValue((row, column, cell) => {
          if (cell?.f) collect(sheet, row, column, cached?.get(`${row}:${column}`))
        })
      }
    } else {
      for (const [sheetId, pins] of state.closure?.pinned ?? []) {
        const sheet = workbook.getSheetBySheetId(sheetId)
        if (!sheet || isSheetRemoved(state.editJournal, sheetId)) continue
        for (const [key, pin] of pins) {
          if (!pin.f) continue
          const [row, column] = key.split(':').map(Number)
          collect(sheet, row!, column!, pin.v)
        }
      }
    }
  }
  // The gateway fails closed when these additions ride with structural or
  // sheet changes (their coordinates entangle). Instead of bouncing the
  // user, hold them back and save in two sequential phases: structure
  // first, then the additions against the reopened session. Pre-existing
  // sheet ids are stable across saves (`sheet-<sheetId attr>`), so the
  // held ops stay addressable — ops on sheets created this session are
  // the exception and keep the explicit error.
  const hasShifts = structuralOps.length > 0 || sheetOps.length > 0
  const heldPivots = hasShifts ? pivotAdditions : []
  const heldTables = structuralOps.length > 0 ? tableAdditions : []
  const heldNames = hasShifts ? definedNamesState : null
  const splitSave = heldPivots.length > 0 || heldTables.length > 0 || heldNames !== null
  if (splitSave) {
    const addedSheetIds = state.editJournal.sheets.added
    const strandedHeld = [
      ...heldPivots.flatMap((pivot) => [pivot.sheetId, pivot.sourceSheetId]),
      ...heldTables.map((table) => table.sheetId),
    ].some((sheetId) => addedSheetIds.has(sheetId))
    if (strandedHeld) {
      if (mode !== 'recovery') {
        ctx.setMessage(t('appSaveHeldStranded'))
        if (!quiet) showToast(t('appSaveHeldStranded'), 'error')
      }
      return
    }
  }
  const total =
    (timelineState ? 1 : 0) +
    (slicerState ? 1 : 0) +
    edits.length +
    structuralOps.length +
    chartEdits.length +
    sheetOps.length +
    filterStates.length +
    hyperlinkEdits.length +
    cfStates.length +
    dvStates.length +
    pageSetupStates.length +
    noteStates.length +
    pivotCacheRefreshPaths.length +
    sheetProtections.length +
    (definedNamesState === null ? 0 : 1) +
    (themeState === null ? 0 : 1) +
    (workbookProtectionState === null ? 0 : 1) +
    protectedRangeStates.length +
    visualAdditions.length +
    visualEdits.length +
    tableStyles.length +
    tableAdditions.length +
    pivotAdditions.length
  if (total === 0 && mode === 'recovery' && !forceRecovery) return
  // Sheet ops rebuild workbook.xml's tab list, so the save needs the final
  // on-screen order.
  const sheetOrder =
    sheetOps.length === 0
      ? []
      : (ctx.univerRef.current?.univerAPI
          .getActiveWorkbook()
          ?.getSheets()
          .map((sheet) => sheet.getSheetId()) ?? [])
  if (sheetOps.length > 0 && sheetOrder.length === 0) {
    if (mode !== 'recovery') {
      ctx.setMessage(t('appSheetOrderReadFailed'))
      if (!quiet) showToast(t('appSheetOrderReadFailed'), 'error')
    }
    return
  }
  const payload = {
    sessionId: state.file.sessionId,
    mode: mode === 'recovery' ? ('save' as const) : mode,
    edits,
    structuralOps,
    chartEdits,
    visualEdits,
    visualAdditions,
    tableAdditions,
    tableStyles,
    pivotAdditions,
    sheetOps,
    sheetOrder,
    filterStates,
    hyperlinkEdits,
    cfStates,
    dvStates,
    pageSetupStates,
    noteStates,
    pivotCacheRefreshPaths,
    pivotRefreshUpdates,
    sheetProtections,
    sparklineAdditions: toSaveSparklineAdds(state.editJournal),
    formulaValues,
    definedNamesState,
    themeState,
    workbookProtectionState,
    protectedRangeStates,
    slicerState,
    timelineState,
  }
  if (mode === 'recovery') {
    // Best-effort; a failure only means this tick's copy is skipped
    const recovery = await window.desktopApi
      .writeWorkbookRecovery(payload)
      .catch(() => ({ ok: false as const }))
    return recovery.ok ? recovery : undefined
  }
  try {
    ctx.setMessage(t('appSavingEdits', { count: total }))
    const result = await window.desktopApi.saveWorkbookEdits({
      sessionId: state.file.sessionId,
      mode,
      edits,
      structuralOps,
      chartEdits,
      visualEdits,
      visualAdditions,
      tableStyles,
      tableAdditions: splitSave && heldTables.length > 0 ? [] : tableAdditions,
      pivotAdditions: splitSave && heldPivots.length > 0 ? [] : pivotAdditions,
      sheetOps,
      sheetOrder,
      filterStates,
      hyperlinkEdits,
      cfStates,
      dvStates,
      pageSetupStates,
      noteStates,
      pivotCacheRefreshPaths,
      pivotRefreshUpdates,
      sheetProtections,
      sparklineAdditions: toSaveSparklineAdds(state.editJournal),
      formulaValues,
      definedNamesState: splitSave ? null : definedNamesState,
      themeState,
      workbookProtectionState,
      protectedRangeStates,
      slicerState,
      timelineState,
    })
    if (ctx.lazyWorkbookRef.current !== state) return
    if (result.canceled) {
      const canceled = t('appSaveCanceled')
      ctx.setMessage(canceled)
      return { ok: false, message: canceled }
    }
    if (!splitSave) {
      // Saving replaces the workbook unit. Carry serializable native history
      // to the reopened unit when sheet identities remain stable.
      stashUndoCarry(
        sheetOps.length === 0 && !hasPendingUndoCarry()
          ? captureUndoCarry(ctx.univerRef.current, result.file.sha256)
          : null,
      )
      ctx.openLazyWorkbook(result.file)
      const saved = t('appSaved', {
        name: result.file.name,
        touched: result.touchedEntries.length,
        total: result.file.entryCount,
      })
      ctx.setMessage(saved)
      if (!quiet) showToast(saved)
      return { ok: true, fileName: result.file.name }
    }
    // Two-phase saves reopen across structural changes, so their coordinates
    // and assigned sheet ids cannot safely carry history.
    stashUndoCarry(null)
    try {
      const second = await window.desktopApi.saveWorkbookEdits({
        sessionId: result.file.sessionId,
        mode: 'save',
        edits: [],
        structuralOps: [],
        chartEdits: [],
        visualEdits: [],
        visualAdditions: [],
        tableAdditions: heldTables,
        pivotAdditions: heldPivots,
        sheetOps: [],
        sheetOrder: [],
        filterStates: [],
        hyperlinkEdits: [],
        cfStates: [],
        dvStates: [],
        pageSetupStates: [],
        noteStates: [],
        pivotCacheRefreshPaths: [],
        pivotRefreshUpdates: [],
        sheetProtections: [],
        sparklineAdditions: [],
        // The first phase already refreshed the cached values
        formulaValues: [],
        definedNamesState: heldNames,
        themeState: null,
        workbookProtectionState: null,
        protectedRangeStates: [],
      })
      if (ctx.lazyWorkbookRef.current !== state) return
      if (second.canceled) {
        ctx.openLazyWorkbook(result.file)
        ctx.setMessage(t('appSaveSecondCanceled'))
        return
      }
      ctx.openLazyWorkbook(second.file)
      const saved = t('appSavedTwoPhase', { name: second.file.name })
      ctx.setMessage(saved)
      if (!quiet) showToast(saved)
      return { ok: true, fileName: second.file.name }
    } catch (error: unknown) {
      if (ctx.lazyWorkbookRef.current !== state) return
      ctx.openLazyWorkbook(result.file)
      const failed = t('appSaveSecondFailed', {
        reason: error instanceof Error ? error.message : String(error),
      })
      ctx.setMessage(failed)
      if (!quiet) showToast(failed, 'error')
    }
  } catch (error: unknown) {
    const message = error instanceof Error ? error.message : ''
    const failed = localizeSaveError(message) ?? (message || t('appSaveFailed'))
    ctx.setMessage(failed)
    if (!quiet) showToast(failed, 'error')
    return { ok: false, message: failed }
  }
}

/// Gateway save errors users can trigger through normal editing, keyed by a
/// stable substring; unmatched messages surface verbatim (English) as before.
const SAVE_ERROR_PATTERNS = [
  ['cannot shift here', 'appStructuralShiftBlocked'],
  ['extended (x14) data validation', 'appSaveErrX14Dv'],
  ['Multi-select list rules', 'appSaveErrMultiSelectList'],
  ['extended conditional formatting (x14)', 'appSaveErrX14Cf'],
  ['data-bar extension format (x14)', 'appSaveErrX14Cf'],
  ['A new pivot cannot be saved together with sheet management', 'appSaveErrPivotWithSheetOps'],
  ['A new pivot cannot be saved together with row/column', 'appSaveErrPivotWithRowCol'],
  ['A new table cannot be saved together with row/column', 'appSaveErrTableWithRowCol'],
  ['Defined-name edits cannot be saved together', 'appSaveErrNamesWithStructural'],
  ['The workbook changed on disk', 'appSaveErrChangedOnDisk'],
  ['style edits cannot be saved', 'appSaveErrStylesheetLimited'],
  ['Saving would change the workbook package structure', 'appSaveErrPackageGuard'],
  ['charts support', 'appSaveErrChartUnsupported'],
  ['Converting a', 'appSaveErrChartUnsupported'],
  ['Replacing series on a', 'appSaveErrChartUnsupported'],
  ['overlaps the moved rows', 'appSaveErrMoveOverlap'],
  ['Moving the header row of table', 'appSaveErrMoveOverlap'],
  ['Moving the totals row of table', 'appSaveErrMoveOverlap'],
] as const

export function localizeSaveError(message: string): string | null {
  const hit = SAVE_ERROR_PATTERNS.find(([pattern]) => message.includes(pattern))
  return hit ? t(hit[1]) : null
}
