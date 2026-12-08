// Modified by TandemFolio contributors: exact-session document replacement and recovery.
import { selectedFileTableDesign, setWorkbookTableDesign, setWorkbookTableStyle } from './data-tools-actions'
import { resetWorkbookSpelling, spellingEnabled, subscribeSpelling } from './spellcheck-pref'
import {
  absRangeRef,
  activateFormulaClosure,
  formulaClosureStatus,
  applyDefinedNames,
  applyWorkbookNotes,
  cellValueBounds,
  clearLazyState,
  columnLetter,
  disposeVisuals,
  ensureLazyRangeLoaded,
  journalRangeSnapshot,
  loadSnapshotIntoUniver,
  loadVisibleRange,
  loadWorkbookSkeleton,
  matrixBounds,
  navigateToAnchor,
  preloadEntireWorkbook,
  pushWorkbookUndo,
  queueFormulaRecalc,
  queueSparklineInstall,
  RECALC_MAX_FAILURES,
  recalcOverBudgetAtOpen,
  queueVisualInstall,
  sheetOutline,
  univerDefinedNames,
} from './univer-sync'
import {
  installLoadAutoHeightGate,
  journalSuppression,
  type ActiveWorkbook,
  type LazyWorkbookState,
  type UniverRuntime,
} from './univer-state'
import { consumePendingUndoCarry } from './undo-carry'
import {
  applyAiPivotAdd,
  applyAiTableColumnAdd,
  applyAiTableColumnDelete,
  applyAiTableRowAdd,
  applyAiTableRowDelete,
  renameChartRefsForSheet,
} from './workbook-ops'
import { isNumericIdentifierText } from './cell-warning'
import {
  lazy,
  Suspense,
  useCallback,
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  useSyncExternalStore,
} from 'react'

import {
  attachMcpLiveSession,
  replaceLiveEditorDocument,
  getLiveEditorActivity,
  getLiveEditorDisplayMode,
  readSafeStorageItem,
  subscribeLiveEditorActivity,
  subscribeLiveEditorDisplayMode,
  toggleLiveEditorFullscreen,
  waitForRendererCommit,
  writeSafeStorageItem,
  type LiveEditorAdapter,
  type LiveEditorStartupTrace,
} from '@tandemfolio/host-bridge'

import {
  CellValueType,
  getNumfmtParseValueFilter,
  InterceptorEffectEnum,
  isRealNum,
  IUndoRedoService,
  LocaleType,
  mergeLocales,
  ThemeService,
  type IRange,
  type IStyleData,
} from '@univerjs/core'
import { UniverSheetsConditionalFormattingPreset } from '@univerjs/preset-sheets-conditional-formatting'
import UniverPresetSheetsConditionalFormattingEnUS from '@univerjs/preset-sheets-conditional-formatting/locales/en-US'
import {
  INTERCEPTOR_POINT,
  SheetInterceptorService,
  UniverSheetsCorePreset,
} from '@univerjs/preset-sheets-core'
import UniverPresetSheetsCoreEnUS from '@univerjs/preset-sheets-core/locales/en-US'
import { UniverSheetsDataValidationPreset } from '@univerjs/preset-sheets-data-validation'
import UniverPresetSheetsDataValidationEnUS from '@univerjs/preset-sheets-data-validation/locales/en-US'
import { UniverSheetsDrawingPreset } from '@univerjs/preset-sheets-drawing'
import { UniverSheetsFindReplacePreset } from '@univerjs/preset-sheets-find-replace'
import UniverPresetSheetsFindReplaceEnUS from '@univerjs/preset-sheets-find-replace/locales/en-US'
import { UniverSheetsFilterPreset } from '@univerjs/preset-sheets-filter'
import UniverPresetSheetsFilterEnUS from '@univerjs/preset-sheets-filter/locales/en-US'
import { UniverSheetsNotePreset } from '@univerjs/preset-sheets-note'
import UniverPresetSheetsNoteEnUS from '@univerjs/preset-sheets-note/locales/en-US'
import { UniverSheetsSortPreset } from '@univerjs/preset-sheets-sort'
import UniverPresetSheetsSortEnUS from '@univerjs/preset-sheets-sort/locales/en-US'
import { UniverSheetsTablePreset } from '@univerjs/preset-sheets-table'
import UniverPresetSheetsTableEnUS from '@univerjs/preset-sheets-table/locales/en-US'
import { greenTheme } from '@univerjs/themes'
import { installSortFormulaRefs } from './sort-formula-refs'
import { createUniver } from './create-univer'
import { BrowserWorkbookDesktopApi } from './browser-desktop-api'
import { structuralDeleteFormulaErrorSync } from './structural-delete-guard'
import { installCenterContinuousRender } from './center-continuous'
import { installMergeBorderFix } from './merge-border-fix'
import { installThickBorderFix } from './thick-border-fix'
import { installCellClipAnchorFix } from './cell-clip-anchor-fix'
import { installRichTextBidiFix } from './rich-text-bidi-fix'
import { installRtlGridMirror } from './rtl-grid-mirror'
import { installRtlTextDirectionFix } from './rtl-text-fix'
import { applyDataTable } from './data-table'
import { solveGoalSeek } from './goal-seek'
import { workbookStructureLocked } from './workbook-protection'
import { applyWorkbookProtectedRanges } from './protected-range-actions'
import { mapProtectedRanges } from './protected-ranges'
import {
  CLEAR_SELECTION_CONTENT_COMMAND,
  shouldInterceptClearSelection,
} from './clear-selection-keyboard'

import { columnIndex, columnLabel, parseRange } from '../domain/cell-address'
import {
  applyChartStateEdit,
  chartSupportsDataLabels,
  chartSupportsSeriesReplace,
  withDefaultBarLabels,
  type CellBounds,
} from '../domain/chart-visual'
import { InMemoryWorkbookAdapter } from '../domain/in-memory-workbook'
import { cfRuleUnsaveableReason, iconSetSaveable } from '../gateway/xlsx-cf'
import type { MenuAction, WorkbookFile, WorkbookOpeningPreview, WorkbookVisualObject } from '../shared/desktop-api'
import type { PageSetupJournalState, StructuralJournalOp } from './edit-journal'
import {
  AUTO_FILL_COMMAND,
  AXIS_ATTR_MUTATIONS,
  BLOCKED_COMMAND_PATTERN,
  CF_MUTATIONS,
  CF_RULE_COMMAND_PATTERN,
  COPY_SHEET_COMMAND,
  DEFINED_NAME_MUTATIONS,
  DV_EDIT_COMMAND_PATTERN,
  DV_MUTATIONS,
  EMPTY_CHART_EDITS,
  FILTER_COMMAND_PATTERN,
  FILTER_MUTATIONS,
  FORMULA_MODE_MAX_CELLS,
  initialSnapshot,
  MERGE_MUTATIONS,
  MOVE_RANGE_COMMAND,
  MOVE_ROWS_COMMAND,
  MOVE_ROWS_MUTATION,
  MOVE_RANGE_MUTATION,
  NOTE_MUTATIONS,
  pixelsToCharacterWidth,
  REMOVE_NUMFMT_MUTATION,
  REORDER_RANGE_MUTATION,
  ROW_COLUMN_MUTATIONS,
  SET_FROZEN_MUTATION,
  SET_RANGE_VALUES_COMMAND,
  SET_NUMFMT_MUTATION,
  SET_TAB_COLOR_MUTATION,
  TOGGLE_GRIDLINES_MUTATION,
  SET_RANGE_VALUES_MUTATION,
  SHEET_LIFECYCLE_MUTATIONS,
  SORT_COMMAND_PATTERN,
  STRUCTURAL_EDIT_COMMAND_PATTERN,
} from './app-constants'
import { collectCellFormulaTexts, quadraticFormulaError } from './formula-cost'
import {
  getSourceRange as getSourceRangeImpl,
  handleCreatePivot as handleCreatePivotImpl,
  restoreSlicerPanels,
  restoreTimelinePanels,
  availableReportConnections,
  setPivotTimeline,
  setPivotSlicer,
  handleCreateSlicer as handleCreateSlicerImpl,
  handleEditPivotApply as handleEditPivotApplyImpl,
  handleRefreshPivot as handleRefreshPivotImpl,
  handleCreateTimeline as handleCreateTimelineImpl,
  handleRemoveSlicer as handleRemoveSlicerImpl,
  handleRemoveTimeline as handleRemoveTimelineImpl,
  handleSlicerSelectAll as handleSlicerSelectAllImpl,
  handleSlicerToggle as handleSlicerToggleImpl,
  handleTimelineRange as handleTimelineRangeImpl,
  isSelectionInPivot as isSelectionInPivotImpl,
  pivotEditInitial as pivotEditInitialImpl,
  pivotFieldOptions as pivotFieldOptionsImpl,
  refreshPivotTables as refreshPivotTablesImpl,
  setPivotMemberFilter as setPivotMemberFilterImpl,
  updatePivotLayout as updatePivotLayoutImpl,
  type PivotActionContext,
  type PivotEditContext,
  type SlicerPickerState,
  type TimelinePickerState,
} from './pivot-actions'
import type { ChartRecommendations } from '../domain/chart-recommend'
import {
  handleInsertChart as handleInsertChartImpl,
  handleInsertEquation as handleInsertEquationImpl,
  handleInsertIcon as handleInsertIconImpl,
  handleInsertScreenshot,
  handleRecommendedCharts as handleRecommendedChartsImpl,
  insertAiChartVisual,
  insertAiImageVisual,
  insertAiPivotChartVisual,
  insertAiShapeVisual,
  type VisualActionContext,
} from './visual-actions'
import {
  activeCellLabel as activeCellLabelImpl,
  applyWorkbookConsolidation,
  applyWorkbookSubtotals,
  consolidateDefaultReference as consolidateDefaultReferenceImpl,
  goToReference as goToReferenceImpl,
  handleApplyAdvancedFilter as handleApplyAdvancedFilterImpl,
  handleApplyFormula as handleApplyFormulaImpl,
  createWorkbookNamesFromSelection,
  handleCreateConsolidate as handleCreateConsolidateImpl,
  handleCreateSubtotal as handleCreateSubtotalImpl,
  handleInsertSymbol as handleInsertSymbolImpl,
  listDefinedNames as listDefinedNamesImpl,
  type DataToolsContext,
} from './data-tools-actions'
import { installTsvClipboardFix } from './clipboard-tsv'
import { installFilteredCopyHook } from './filtered-copy'
import {
  applyShowFormulasView,
  installFormulaTextInterceptor,
  installFormulaViewInterceptor,
} from './formula-view'
import { installCellFilenameFunction } from './cell-function'
import { installFormulaLexerFix } from './formula-lexer-fix'
import { installSheetRenameFix } from './sheet-rename-fix'
import { installSelectionWrapGuard } from './selection-wrap-fix'
import { installMultiRowAutofit } from './autofit-multi-row'
import { registerExcelShortcuts } from './excel-shortcuts'
import { registerExcelJumpNav } from './excel-jump-nav'
import { installCopyMaterialize } from './copy-materialize'
import { installLazyFindBridge } from './lazy-find'
import {
  mergeWorkbookBytesIntoCurrent,
  mergeWorkbookFilesIntoCurrent,
} from './merge-workbooks'
import {
  installCrossHighlight,
  loadCrossHighlightPreference,
  storeCrossHighlightPreference,
  type CrossHighlightHandle,
} from './cross-highlight'
import {
  WatchWindowPanel,
  appendWatchSelection,
  removeWatch,
  type WatchCell,
  type WatchRowValue,
} from './WatchWindowPanel'
import { installCfFormulaFold } from './cf-formula-fold'
import { applyUniverLocale } from './univer-locales'
import { installRuleDetail } from './univer-rule-detail'
import { installActiveCellDataValidationChrome } from './data-validation-dropdown'
import { installFormulaNullResultFix } from './formula-null-result'
import { installCachedValueFallbackInterceptor } from './formula-cached-fallback'
import { installIfsEmptySetFix } from './ifs-empty-set'
import { installExcel365Aggregators } from './excel-365-aggregators'
import { installExcel365Functions } from './excel-365-functions'
import { installCriteriaCompareCacheFix } from './criteria-compare-cache'
import { installSupportedFunctionProbe } from './function-registry-probe'
import { installFormulaBarAutosize } from './formula-bar-autosize'
import { installNumberFormatFix } from './numfmt-fix'
import { installRateFallback } from './rate-function'
import {
  applyCalculationMode,
  calculateNow,
  calculateSheet,
  resetCalculationMode,
} from './calc-options'
import {
  handleRibbonCommand as handleRibbonCommandImpl,
  type RibbonCommandContext,
} from './ribbon-actions'
import {
  handleApplyHeaderFooter as handleApplyHeaderFooterImpl,
  handleExportPdf as handleExportPdfImpl,
  handlePageLayoutCommand as handlePageLayoutCommandImpl,
  type PageLayoutContext,
} from './page-layout-actions'
import { effectivePageBreaks, installPageBreakPreview } from './page-break-preview'
import { resolveEffectivePageSetup } from './print-settings'
import {
  handleSave as handleSaveImpl,
  type SaveActionResult,
  type SaveContext,
} from './save-actions'
import { listWorkbookConditionalFormats } from './conditional-format-actions'
import {
  applyChartEdit as applyChartEditImpl,
  applyShapeEdit as applyShapeEditImpl,
  queueChartDataSync as queueChartDataSyncImpl,
  readChartVector as readChartVectorImpl,
  type VisualSyncContext,
} from './visual-edit-sync'

import {
  createEditJournal,
  isSheetRemoved,
  hyperlinkEditAt,
  journalSize,
  recordCfChange,
  recordPageSetup,
  recordDefinedNamesChange,
  recordDvChange,
  recordNoteChange,
  recordSheetProtection,
  recordFilterChange,
  recordSetNumfmt,
  recordSetRangeValues,
  recordSheetHidden,
  recordSheetDuplicate,
  recordSheetInsert,
  recordSheetOrderChange,
  recordSheetRemove,
  recordSheetRename,
  recordStructuralOp,
  removeTableAdd,
  shiftVisualForStructuralOp,
} from './edit-journal'
import { shiftPinnedCells } from './formula-closure'
import { t, useI18n } from './i18n/locale'
import { netAxisDelta, screenToFile } from './view-transform'
import { formatAddress } from '../domain/cell-address'
import { stagedImagePayload, decodeImageBase64 } from './image-data'
import { NotePicturePane } from './NotePicturePane'
import { notePicture, pictureForNote, setNotePicture } from './note-pictures'
import { cellPictureFromFile, detachOverwrittenCellMetadata, setCellPicture } from './cell-pictures'
import { ThreadedCommentsPane } from './ThreadedCommentsPane'
import { changeWorksheetComment, isThreadNote, worksheetThreads, type CommentChange } from './threaded-comments'
import { selectionFormatEquals, toSelectionFormat, type SelectionFormat } from './selection-format'
import { applyWorkbookTextReplacement } from './text-replace'
import { ExcelShell } from './ExcelShell'
import { ToastHost } from './toast'
import type { AdvancedFilterColumn } from './AdvancedFilterDialog'
import { CachedOlapPanel, ReportConnections, SlicerFieldPicker, SlicerPanels, type SlicerUiState } from './SlicerPanel'
import { TimelineFieldPicker, TimelinePanels, type TimelineUiState } from './TimelinePanel'
import type { DefinedNameAction, DefinedNameRow } from './NameManagerDialog'
import { applyWorkbookDefinedNameAction } from './defined-name-actions'
import {
  clearVisualSelection,
  convertibleType,
  getChartElementSelection,
  installWorkbookVisuals,
  isVisualDragActive,
  setChartDialogListener,
  setVisualSelectionListener,
  subscribeChartElementSelection,
  type ChartDialogKind,
  type ChartEditData,
  type ChartVectorRead,
  type ShapeEditChanges,
} from './WorkbookVisuals'

const SpellingDialog = lazy(() => import('./SpellingDialog').then(({ SpellingDialog }) => ({ default: SpellingDialog })))
const AdvancedFilterDialog = lazy(() =>
  import('./AdvancedFilterDialog').then(({ AdvancedFilterDialog }) => ({
    default: AdvancedFilterDialog,
  })),
)
const EquationDialog = lazy(() =>
  import('./EquationDialog').then(({ EquationDialog }) => ({ default: EquationDialog })),
)
const IconsDialog = lazy(() =>
  import('./IconsDialog').then(({ IconsDialog }) => ({ default: IconsDialog })),
)
const RecommendedChartsDialog = lazy(() =>
  import('./RecommendedChartsDialog').then(({ RecommendedChartsDialog }) => ({
    default: RecommendedChartsDialog,
  })),
)
const ScreenshotDialog = lazy(() =>
  import('./ScreenshotDialog').then(({ ScreenshotDialog }) => ({ default: ScreenshotDialog })),
)
const SymbolDialog = lazy(() =>
  import('./SymbolDialog').then(({ SymbolDialog }) => ({ default: SymbolDialog })),
)
const ChartFormatPane = lazy(() =>
  import('./ChartPanels').then(({ ChartFormatPane }) => ({ default: ChartFormatPane })),
)
const SelectDataDialog = lazy(() =>
  import('./ChartPanels').then(({ SelectDataDialog }) => ({ default: SelectDataDialog })),
)

// Source sheet id of an in-flight copy-sheet command; the next insert-sheet
// mutation is that copy and must journal as a duplicate, not a blank add.
let pendingCopySource: string | undefined

export function App(): React.JSX.Element {
  // Subscribe the shell to the deferred locale catalog revision. Most child
  // controls consume the context directly; App also renders translated labels.
  const { lang } = useI18n()
  const adapterRef = useRef(new InMemoryWorkbookAdapter(initialSnapshot))
  const univerRef = useRef<UniverRuntime | null>(null)
  useEffect(() => {
    const runtime = univerRef.current
    if (runtime) void applyUniverLocale(runtime, lang)
  }, [lang])
  const lazyWorkbookRef = useRef<LazyWorkbookState | null>(null)
  const initialWorkbookLoadRef = useRef<Promise<void>>(Promise.resolve())
  const workbookReadyRef = useRef<Promise<void>>(Promise.resolve())
  const pendingFileOpenRef = useRef<Promise<void> | null>(null)
  const workbookOpenId = useRef(0)
  const [openingPreview, setOpeningPreview] = useState<WorkbookOpeningPreview | null>(null)
  const openingDialog = useRef<HTMLDialogElement>(null)
  useEffect(() => {
    const dialog = openingDialog.current
    if (!openingPreview || !dialog) return
    dialog.showModal()
    return () => { if (dialog.open) dialog.close() }
  }, [openingPreview])
  const startupTraceRef = useRef<{
    promise: Promise<LiveEditorStartupTrace>
    resolve: (trace: LiveEditorStartupTrace) => void
  } | null>(null)
  if (!startupTraceRef.current) {
    let resolve!: (trace: LiveEditorStartupTrace) => void
    const promise = new Promise<LiveEditorStartupTrace>((complete) => {
      resolve = complete
    })
    startupTraceRef.current = { promise, resolve }
  }
  /// Univer undo/redo stack occupancy (subscribed at mount): drives the QAT button gray states
  const [univerHist, setUniverHist] = useState({ canUndo: false, canRedo: false })
  /// True while Univer's in-cell editor is open (AutoSave must not save-reload then).
  const editingCellRef = useRef(false)
  const visualDisposablesRef = useRef<{ dispose(): void }[]>([])
  const traceArrowsRef = useRef<{ disposables: { dispose(): void }[]; nextId: number }>({
    disposables: [],
    nextId: 0,
  })
  const [pageBreakPreviewSheets, setPageBreakPreviewSheets] = useState<ReadonlySet<string>>(
    new Set(),
  )
  const pageBreakLayersRef = useRef<Map<string, { dispose(): void }[]>>(new Map())
  const pageBreakIdRef = useRef(0)
  const [crossHighlightVisible, setCrossHighlightVisible] = useState(loadCrossHighlightPreference)
  const crossHighlightRef = useRef<CrossHighlightHandle | null>(null)
  const visualInstallTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null)
  const sparklineDisposablesRef = useRef<{ dispose(): void }[]>([])
  const sparklineTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null)
  const visualViewportKeyRef = useRef('')
  const canvasBackingStoresRef = useRef(
    new Map<HTMLCanvasElement, { width: number; height: number }>(),
  )
  const demoVisualDisposablesRef = useRef<{ dispose(): void }[]>([])
  const demoVisualInstallTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null)
  const [_revision, setRevision] = useState(0)
  const [pendingEdits, setPendingEditsState] = useState(0)
  const [blankBackingReady, setBlankBackingReady] = useState(false)
  const recoveryVersionRef = useRef(0)
  const setPendingEdits = useCallback((count: number) => {
    if (count > 0) recoveryVersionRef.current += 1
    setPendingEditsState(count)
  }, [])
  const fileInputRef = useRef<HTMLInputElement>(null)
  const mergeFileInputRef = useRef<HTMLInputElement>(null)
  const pendingFilePickerRef = useRef<((file: File | null) => void) | null>(null)
  const browserHostRef = useRef<BrowserWorkbookDesktopApi | null>(null)
  if (!browserHostRef.current) {
    browserHostRef.current = new BrowserWorkbookDesktopApi(
      () =>
        new Promise<File | null>((resolve) => {
          pendingFilePickerRef.current?.(null)
          pendingFilePickerRef.current = resolve
          fileInputRef.current?.click()
        }),
    )
    Object.defineProperty(window, 'desktopApi', {
      configurable: true,
      value: browserHostRef.current,
    })
  }
  const display = useSyncExternalStore(
    subscribeLiveEditorDisplayMode,
    getLiveEditorDisplayMode,
    getLiveEditorDisplayMode,
  )
  const editorActive = useSyncExternalStore(
    subscribeLiveEditorActivity,
    getLiveEditorActivity,
    () => true,
  )

  useEffect(() => {
    const container = document.getElementById('univer-container')
    if (!container) return
    const backingStores = canvasBackingStoresRef.current
    if (editorActive) {
      for (const [canvas, size] of backingStores) {
        if (!canvas.isConnected) continue
        canvas.width = size.width
        canvas.height = size.height
      }
      backingStores.clear()
      window.requestAnimationFrame(() => window.dispatchEvent(new Event('resize')))
      return
    }
    const releaseBackingStores = () => {
      for (const canvas of container.querySelectorAll('canvas')) {
        if (canvas.width === 0 && canvas.height === 0) continue
        if (!backingStores.has(canvas)) {
          backingStores.set(canvas, { width: canvas.width, height: canvas.height })
        }
        canvas.width = 0
        canvas.height = 0
      }
    }
    releaseBackingStores()
    const observer = new MutationObserver(releaseBackingStores)
    observer.observe(container, {
      attributes: true,
      attributeFilter: ['width', 'height'],
      childList: true,
      subtree: true,
    })
    return () => observer.disconnect()
  }, [editorActive])

  useEffect(() => {
    const adapter: LiveEditorAdapter = {
      startupTrace: () => startupTraceRef.current!.promise,
      snapshot: (revision) => {
        const workbook = univerRef.current?.univerAPI.getActiveWorkbook()
        const activeRange = workbook?.getActiveRange()
        let style: ReturnType<typeof toSelectionFormat> | undefined
        if (activeRange) {
          try {
            style = toSelectionFormat(
              activeRange.getCellStyleData() ?? {},
              activeRange.getNumberFormat(),
            )
          } catch {
            // The workbook can briefly dispose between polling and reading.
          }
        }
        const state = lazyWorkbookRef.current
        const visibleVisuals = state
          ? [...state.file.visuals, ...state.editJournal.visualAdds]
              .filter((visual) => !state.editJournal.visualEdits.get(visual.id)?.remove)
              .slice(0, 100)
              .map((visual) => ({
                id: visual.id,
                sheet: state.file.sheets.find((sheet) => sheet.id === visual.sheetId)?.name ?? null,
                kind: visual.kind,
                ...(visual.chart === undefined
                  ? {}
                  : { title: visual.chart.title, chartTypes: visual.chart.chartTypes }),
              }))
          : []
        let conditionalFormats: ReturnType<typeof listWorkbookConditionalFormats> = []
        try {
          conditionalFormats = listWorkbookConditionalFormats(workbook ?? null)
        } catch {
          // The workbook can briefly dispose between polling and reading.
        }
        const activeSheetId = workbook?.getActiveSheet()?.getSheetId()
        const publishedSheet = state?.file.sheets.find(sheet => sheet.id === activeSheetId)
        const publishedPivots = publishedSheet?.pivotTables.slice(0, 20) ?? []
        const publishedIds = new Set(publishedPivots.map(pivot => pivot.path))
        const editableControls = state ? [...state.editJournal.slicers.current, ...state.editJournal.timelines.current]
          .filter(panel => (panel.pivotPaths ?? [panel.pivotPath]).some(path => publishedIds.has(path)))
          .slice(0, 32).map(panel => ({
            kind: 'range' in panel ? 'timeline' : 'slicer', field: panel.fieldName,
            connectedPivotIds: panel.pivotPaths ?? [panel.pivotPath],
          })) : []
        const cachedControls = (state?.file.slicers ?? []).flatMap(control => {
          const cache = control.olap
          if (!cache || (control.sheetId !== publishedSheet?.id && !control.pivotPaths?.some(path => publishedIds.has(path)))) return []
          return [{ kind: 'olap-slicer', name: control.name, caption: control.caption, field: control.sourceName,
            readOnly: true, connectedPivotIds: control.pivotPaths ?? [], level: cache.level, levelName: cache.levelName,
            levelCaption: cache.levelCaption, totalMembers: cache.totalMembers, cachedMembers: cache.members.length,
            members: cache.members.slice(0, 16), selectionCount: cache.selections.length, selections: cache.selections.slice(0, 16) }]
        })
        const pivotControls = [...editableControls, ...cachedControls].slice(0, 32)
        return {
          revision,
          fileName: state?.file.name ?? null,
          dirty: state ? journalSize(state.editJournal) > 0 : false,
          conditionalFormats,
          selection: activeRange
            ? {
                sheet: activeRange.getSheetName(),
                range: activeRange.getA1Notation(),
                sheets: workbook?.getSheets().map((sheet) => sheet.getSheetName()) ?? [],
                visuals: visibleVisuals,
                pivotControls,
                pivots: publishedPivots.map((pivot) => {
                      const definition = state?.pivotDefinitions.get(pivot.path)
                      const fields = new Set([
                        ...(definition?.rowFields ?? []),
                        ...(definition?.colFields ?? []),
                        ...(definition?.pageFields.map((page) => page.field) ?? []),
                      ])
                      return {
                        pivotId: pivot.path,
                        ...(pivot.name && { name: pivot.name }),
                        outputRange: pivot.outputRef,
                        fields: [...fields]
                          .slice(0, 32)
                          .flatMap((index) =>
                            definition?.fields[index] ? [definition.fields[index]!.name] : [],
                          ),
                        timelines: state?.editJournal.timelines.current.filter(panel => (panel.pivotPaths ?? [panel.pivotPath]).includes(pivot.path))
                          .slice(0, 32).map(panel => ({ field: panel.fieldName, range: panel.range })) ?? [],
                        slicerFields: state?.editJournal.slicers.current
                          .filter(panel => (panel.pivotPaths ?? [panel.pivotPath]).includes(pivot.path))
                          .slice(0, 32)
                          .map((panel) => panel.fieldName) ?? [],
                      }
                    }),
                activeCell: {
                  address: activeRange.getA1Notation().split(':')[0],
                  value: activeRange.getValue(),
                  ...(style ? { style } : {}),
                },
              }
            : null,
        }
      },
      recoverySnapshot: async (force) => {
        if (
          !lazyWorkbookRef.current ||
          (!force && journalSize(lazyWorkbookRef.current.editJournal) === 0)
        ) {
          return null
        }
        const recovery = await handleSaveRef.current('recovery', true, force)
        return recovery?.ok && 'data' in recovery
          ? { fileName: recovery.fileName, data: recovery.data }
          : null
      },
      recoveryVersion: () => recoveryVersionRef.current,
      execute: async (command) => {
        try {
          if (
            command.operation !== 'open_local_file' &&
            command.operation !== 'xlsx.document.load_staged'
          ) {
            // The startup workbook may finish mounting while the selected file is still being read.
            if (pendingFileOpenRef.current) await pendingFileOpenRef.current
            await workbookReadyRef.current
          }
          const { executeXlsxOperation } = await import('./operations/registry')
          const registered = await executeXlsxOperation(command, {
            runtime: () => univerRef.current,
            state: () => lazyWorkbookRef.current,
            loadCell: async (worksheet, address) => {
              const state = lazyWorkbookRef.current
              const runtime = univerRef.current
              if (!state || !runtime) throw new Error('Open an XLSX workbook first.')
              const bounds = worksheet.getRange(address).getRange()
              const source = state.file.sheets.find(sheet => sheet.id === worksheet.getSheetId())
              if (source && !state.flags.preloadComplete && bounds.startRow < source.rowCount && bounds.startColumn < source.columnCount) {
                if (!await ensureLazyRangeLoaded(runtime, lazyWorkbookRef, worksheet, bounds, setMessage))
                  throw new Error('The addressed cell could not be loaded.')
              }
              if (lazyWorkbookRef.current !== state) throw new Error('The open workbook changed during the read.')
            },
            setPendingEdits,
            isSheetDataComplete: (sheetId) => {
              const state = lazyWorkbookRef.current
              return (
                !state ||
                state.editJournal.sheets.added.has(sheetId) ||
                (state.formulaMode && state.flags.preloadComplete)
              )
            },
            duplicateSheet: (worksheet, name) => {
              const workbook = univerRef.current?.univerAPI.getActiveWorkbook()
              if (!workbook) throw new Error('Open an XLSX workbook first.')
              const duplicated = workbook.duplicateSheet(worksheet)
              duplicated.setName(name)
              return duplicated
            },
            mutateTable: async (operation) => {
              const runtime = univerRef.current
              const state = lazyWorkbookRef.current
              const workbook = runtime?.univerAPI.getActiveWorkbook()
              if (!runtime || !state || !workbook) {
                throw new Error('Open a file-backed XLSX workbook first.')
              }
              if (operation.op === 'add_table_row') {
                applyAiTableRowAdd(runtime, state, operation)
              } else if (operation.op === 'delete_table_row') {
                applyAiTableRowDelete(runtime, state, operation)
              } else if (operation.op === 'add_table_column') {
                applyAiTableColumnAdd(runtime, state, operation)
              } else if (operation.op === 'delete_table_column') {
                applyAiTableColumnDelete(runtime, state, operation)
              } else {
                const table = workbook.getTableInfoByName(operation.tableName)
                if (table && table.subUnitId === operation.sheetId) {
                  await workbook.removeTable(table.id)
                }
                if (!removeTableAdd(state.editJournal, operation.sheetId, operation.tableName)) {
                  throw new Error(`Unknown session-created table: ${operation.tableName}`)
                }
              }
              setPendingEdits(journalSize(state.editJournal))
            },
            replaceText: ({ sheetId, range, find, replace, matchCase, wholeCell }) => {
              const runtime = univerRef.current
              const worksheet = runtime?.univerAPI.getActiveWorkbook()?.getSheetBySheetId(sheetId)
              if (!runtime || !worksheet) throw new Error('Open an XLSX workbook first.')
              return applyWorkbookTextReplacement(runtime, worksheet.getRange(range), {
                find,
                replace,
                matchCase,
                wholeCell,
              })
            },
            createNamesFromSelection: ({ sheetId, range, labels }) => {
              const runtime = univerRef.current
              const state = lazyWorkbookRef.current
              const worksheet = runtime?.univerAPI.getActiveWorkbook()?.getSheetBySheetId(sheetId)
              if (!runtime || !state || !worksheet) {
                throw new Error('Open a file-backed XLSX workbook first.')
              }
              const result = createWorkbookNamesFromSelection(
                runtime,
                state,
                worksheet,
                worksheet.getRange(range).getRange(),
                labels,
              )
              if (result === 'needs_data') {
                throw new Error('The selected range must include labels and data.')
              }
              return result
            },
            mergeStaged: ({ name, data }) => {
              const runtime = univerRef.current
              const host = browserHostRef.current
              if (!runtime || !host) throw new Error('Open an XLSX workbook first.')
              return mergeWorkbookBytesIntoCurrent({ runtime, host, lazyWorkbookRef, setMessage }, [
                { name, data },
              ])
            },
            createSubtotals: ({ sheetId, range, groupColumn, valueColumn, aggregation }) => {
              const worksheet = univerRef.current?.univerAPI
                .getActiveWorkbook()
                ?.getSheetBySheetId(sheetId)
              if (!worksheet) throw new Error('Open an XLSX workbook first.')
              return applyWorkbookSubtotals(worksheet, worksheet.getRange(range), {
                groupCol: groupColumn,
                valueCol: valueColumn,
                agg: aggregation,
              })
            },
            consolidate: ({ targetSheetId, targetCell, sources, aggregation, leftLabels }) => {
              const workbook = univerRef.current?.univerAPI.getActiveWorkbook()
              const targetWorksheet = workbook?.getSheetBySheetId(targetSheetId)
              if (!workbook || !targetWorksheet) throw new Error('Open an XLSX workbook first.')
              const target = parseRange(targetCell)
              return applyWorkbookConsolidation(
                targetWorksheet,
                { row: target.startRow, column: target.startColumn },
                sources.map((source) => {
                  const worksheet = workbook.getSheetBySheetId(source.sheetId)
                  if (!worksheet) throw new Error(`Unknown XLSX worksheet: ${source.sheetId}`)
                  const range = parseRange(source.range)
                  return {
                    worksheet,
                    area: {
                      sheetName: worksheet.getSheetName(),
                      startRow: range.startRow,
                      startColumn: range.startColumn,
                      rows: range.endRow - range.startRow + 1,
                      columns: range.endColumn - range.startColumn + 1,
                    },
                  }
                }),
                aggregation,
                leftLabels,
              )
            },
            readSourceFormulaText: async ({ sheetId, range }) => {
              const state = lazyWorkbookRef.current
              if (!state) return new Map()
              const result = await window.desktopApi.readWorkbookRange({
                sessionId: state.file.sessionId,
                sheetId,
                range,
              })
              return new Map(
                result.cells.flatMap((cell) =>
                  cell.formula ? [[`${cell.row}:${cell.column}`, cell.formula] as const] : [],
                ),
              )
            },
            readCachedFormulaValue: ({ sheetId, row, column }) =>
              lazyWorkbookRef.current?.cachedFormulaValues.get(sheetId)?.get(`${row}:${column}`),
            refreshSparklines: (sheetId) => {
              const runtime = univerRef.current
              if (!runtime) return
              queueSparklineInstall(
                runtime,
                lazyWorkbookRef,
                sparklineDisposablesRef,
                sparklineTimerRef,
                sheetId,
              )
            },
            addChart: async (operation) => {
              const runtime = univerRef.current
              const state = lazyWorkbookRef.current
              if (!runtime || !state) throw new Error('Open a file-backed XLSX workbook first.')
              const visualId = await insertAiChartVisual(visualContext(), runtime, state, operation)
              setPendingEdits(journalSize(state.editJournal))
              return visualId
            },
            addPivot: (operation) => {
              const runtime = univerRef.current
              const state = lazyWorkbookRef.current
              if (!runtime || !state) throw new Error('Open a file-backed XLSX workbook first.')
              const name = applyAiPivotAdd(runtime, state, operation)
              if (!name) throw new Error('The XLSX PivotTable was not created.')
              setPendingEdits(journalSize(state.editJournal))
              return name
            },
            addPivotChart: ({ pivotId, type }) =>
              insertAiPivotChartVisual(visualContext(), pivotId, type),
            setTableDesign: (sheet, table, edit) => setWorkbookTableDesign(dataToolsContext(), sheet, table, edit),
            setTableStyle: (sheet, table, style) =>
              setWorkbookTableStyle(dataToolsContext(), sheet, table, style),
            setPivotTimeline: (input) => setPivotTimeline(pivotContext(), input),
            setPivotSlicer: (input) => setPivotSlicer(pivotContext(), input),
            refreshPivots: (sheetId) => refreshPivotTablesImpl(pivotContext(), sheetId),
            updatePivot: (input) => updatePivotLayoutImpl(pivotContext(), input),
            setPivotMemberFilter: (input) => setPivotMemberFilterImpl(pivotContext(), input),
            addShape: async (operation) => {
              const runtime = univerRef.current
              const state = lazyWorkbookRef.current
              if (!runtime || !state) throw new Error('Open a file-backed XLSX workbook first.')
              const visualId = insertAiShapeVisual(visualContext(), runtime, state, operation)
              setPendingEdits(journalSize(state.editJournal))
              return visualId
            },
            updateShape: (shapeId, changes) => {
              shapeEditRef.current(shapeId, changes)
            },
            moveVisual: (visualId, anchor) => {
              shapeEditRef.current(visualId, { anchor })
            },
            editChart: (editKey, edit) => {
              chartEditRef.current(editKey, edit)
            },
            removeVisual: (visualId) => {
              shapeEditRef.current(visualId, { remove: true })
            },
            addImage: async ({ sheetId, anchorCell, name, mediaType, data }) => {
              const runtime = univerRef.current
              const state = lazyWorkbookRef.current
              if (!runtime || !state) throw new Error('Open a file-backed XLSX workbook first.')
              const image = await stagedImagePayload(data, mediaType)
              const visualId = insertAiImageVisual(
                visualContext(),
                runtime,
                state,
                { op: 'add_image', sheetId, anchorCell, path: name },
                { ...image, mediaType },
              )
              setPendingEdits(journalSize(state.editJournal))
              return visualId
            },
            addImagePath: async ({ sheetId, anchorCell, path }) => {
              const runtime = univerRef.current
              const state = lazyWorkbookRef.current
              if (!runtime || !state) throw new Error('Open a file-backed XLSX workbook first.')
              const loaded = await window.desktopApi.readLocalImage({ path })
              const data = decodeImageBase64(loaded.base64)
              const image = await stagedImagePayload(data, loaded.mediaType)
              const visualId = insertAiImageVisual(
                visualContext(),
                runtime,
                state,
                { op: 'add_image', sheetId, anchorCell, path },
                { ...image, mediaType: loaded.mediaType },
              )
              setPendingEdits(journalSize(state.editJournal))
              return visualId
            },
            loadStaged: async ({ name, data }) => {
              await openWorkbookInput(preview => browserHostRef.current!.openBuffer(data, name, null, preview), 'command')
            },
            save: async () => {
              const saved = await handleSaveRef.current('save')
              return saved ?? { ok: false, message: t('appSaveFailed') }
            },
          })
          if (registered.handled) {
            if (!registered.ok) {
              return {
                ok: false,
                error: registered.error,
                message: registered.message,
              }
            }
            await waitForRendererCommit()
            return registered.output ? { ok: true, output: { ...registered.output } } : { ok: true }
          }

          return {
            ok: false,
            error: 'unsupported_operation',
            message: `Unsupported XLSX operation: ${command.operation}`,
          }
        } catch (error) {
          return {
            ok: false,
            error: 'execution_failed',
            message: error instanceof Error ? error.message : String(error),
          }
        }
      },
    }
    return attachMcpLiveSession(adapter)
  }, [])
  // The close guard lives in the main process; keep it fed with the badge count.
  useEffect(() => {
    window.desktopApi?.notifyPendingEdits?.(pendingEdits)
  }, [pendingEdits])
  const [autoSave, setAutoSave] = useState(
    () => readSafeStorageItem('sheets-auto-save') === '1',
  )
  useEffect(() => {
    writeSafeStorageItem('sheets-auto-save', autoSave ? '1' : '0')
  }, [autoSave])
  // AutoSave tick (docs/slides parity): every 30 s and on window blur, flush
  // pending edits of the open workbook. The journal is read at tick time so
  // the interval stays stable; demo mode has no backing file and is skipped.
  useEffect(() => {
    if (!autoSave) return
    let saving = false
    const tick = () => {
      const state = lazyWorkbookRef.current
      if (saving || !state || journalSize(state.editJournal) === 0) return
      // Never while the in-cell editor is open (saving reloads the workbook
      // and would wipe the edit), and never for converted .xls/.csv imports
      // whose first save opens a Save As dialog.
      if (editingCellRef.current || state.file.needsSaveAs) return
      saving = true
      void handleSaveRef.current('save', true).finally(() => {
        saving = false
      })
    }
    const id = window.setInterval(tick, 30_000)
    window.addEventListener('blur', tick)
    return () => {
      window.clearInterval(id)
      window.removeEventListener('blur', tick)
    }
  }, [autoSave])

  // Crash-recovery copy: independent of the AutoSave pill — a dirty
  // workbook gets a real .xlsx copy under userData every 30 s, so a force-quit or a
  // renderer crash no longer costs everything since the last manual save. A normal
  // save removes the copy; reopening a file whose copy is newer offers Restore.
  useEffect(() => {
    let writing = false
    const tick = () => {
      const state = lazyWorkbookRef.current
      if (writing || !state || journalSize(state.editJournal) === 0) return
      // The in-cell editor's pending text is not in the journal yet, and a
      // converted import has no original file to recover into.
      if (editingCellRef.current || state.file.needsSaveAs) return
      writing = true
      void handleSaveRef.current('recovery').finally(() => {
        writing = false
      })
    }
    const id = window.setInterval(tick, 30_000)
    return () => window.clearInterval(id)
  }, [])
  const [message, setMessage] = useState('')
  /// Zoom of the active sheet in percent, echoed by the status-bar slider.
  const [zoomPercent, setZoomPercent] = useState(100)
  const [selectionFormat, setSelectionFormat] = useState<SelectionFormat | null>(null)
  const [calcManual, setCalcManual] = useState(false)
  const [watchOpen, setWatchOpen] = useState(false)
  const [watchCells, setWatchCells] = useState<readonly WatchCell[]>([])
  /// A1 label of the active cell, echoed live by the Name Box. Updated from
  /// the same SelectionChanged refresh that keeps selectionFormat current.
  const [activeCellA1, setActiveCellA1] = useState('')
  const [reviewPane, setReviewPane] = useState<'comments' | 'pictures' | 'spelling' | null>(null)
  const proofingEnabled = useSyncExternalStore(subscribeSpelling, spellingEnabled)
  useEffect(() => {
    if (!proofingEnabled) setReviewPane(pane => pane === 'spelling' ? null : pane)
  }, [proofingEnabled])
  const [, refreshComments] = useState(0)
  /// Non-null while the Advanced Filter dialog is open: the column choices
  /// sampled from the active filter range's header row.
  const [advancedFilterColumns, setAdvancedFilterColumns] = useState<
    readonly AdvancedFilterColumn[] | null
  >(null)
  /// True while the Insert → Symbol dialog is open.
  const [symbolDialogOpen, setSymbolDialogOpen] = useState(false)
  const [screenshotDialogOpen, setScreenshotDialogOpen] = useState(false)
  const [iconsDialogOpen, setIconsDialogOpen] = useState(false)
  const [equationDialogOpen, setEquationDialogOpen] = useState(false)
  const [recommendedCharts, setRecommendedCharts] = useState<ChartRecommendations | null>(null)
  /// The focused floating visual (chart/shape/image); charts surface a
  /// contextual Chart Design ribbon tab while selected.
  const [selectedVisual, setSelectedVisual] = useState<WorkbookVisualObject | null>(null)
  /// Chart panels (Select Data dialog / format task pane), opened from the
  /// ribbon or the chart context menu, keyed like chart edits.
  const [chartDialog, setChartDialog] = useState<{ kind: ChartDialogKind; editKey: string } | null>(
    null,
  )
  const chartElement = useSyncExternalStore(
    subscribeChartElementSelection,
    getChartElementSelection,
  )
  /// Bumped on every visual/chart edit: journal edits merge in place, so the
  /// journal size (pendingEdits) alone misses same-target re-edits and the
  /// ribbon echo would go stale.
  const [, setVisualEditTick] = useState(0)
  const slicerUndo = useRef(false)
  const [slicers, setSlicers] = useState<readonly SlicerUiState[]>([])
  const [controlSheetId, setControlSheetId] = useState<string | null>(null)
  /// Non-null while the "Insert Slicer" field picker is open.
  const [slicerPicker, setSlicerPicker] = useState<SlicerPickerState | null>(null)
  /// Native timeline panels for the mounted workbook.
  const [timelines, setTimelines] = useState<readonly TimelineUiState[]>([])
  /// Non-null while the "Insert Timeline" field picker is open.
  const [timelinePicker, setTimelinePicker] = useState<TimelinePickerState | null>(null)
  const menuActionRef = useRef<(action: MenuAction) => void>(() => {})
  /// Fresh handleSave for the AutoSave tick (assigned each render, like
  /// menuActionRef, so the interval closure never goes stale).
  const handleSaveRef = useRef<
    (
      mode: 'save' | 'save-as' | 'recovery',
      quiet?: boolean,
      forceRecovery?: boolean,
    ) => Promise<SaveActionResult | undefined>
  >(() => Promise.resolve(undefined))
  const closeSaveRef = useRef<() => Promise<void>>(() => Promise.resolve())
  const refreshSelectionFormatRef = useRef<() => void>(() => {})
  const chartEditRef = useRef<(chartPath: string, edit: ChartEditData) => void>(() => {})
  const chartVectorRef = useRef<(chartPath: string, range: string) => Promise<ChartVectorRead>>(
    () => Promise.reject(new Error('Workbook not ready.')),
  )
  const shapeEditRef = useRef<(visualId: string, changes: ShapeEditChanges) => void>(() => {})
  /// A3 editing of an existing pivot: context locked when the dialog opens, used
  /// on Apply.
  const pivotEditContextRef = useRef<PivotEditContext | null>(null)
  /** App-scope refs/state bundle for the extracted pivot actions (pivot-actions.ts). */
  function pivotContext(): PivotActionContext {
    return {
      univerRef,
      lazyWorkbookRef,
      pivotEditContextRef,
      slicers: lazyWorkbookRef.current?.editJournal.slicers.current ?? [],
      slicerUndo,
      slicerPicker,
      setSlicers,
      setSlicerPicker,
      timelines: lazyWorkbookRef.current?.editJournal.timelines.current ?? [],
      timelinePicker,
      setTimelines,
      setTimelinePicker,
      setMessage,
      setPendingEdits,
    }
  }

  function reportConnections(panel: SlicerUiState | TimelineUiState) {
    return <ReportConnections options={availableReportConnections(pivotContext(), panel)}
      connected={panel.pivotPaths ?? [panel.pivotPath]} onChange={connectedPivotIds => {
        const input = { pivotId: panel.pivotPath, field: panel.fieldName, enabled: true, connectedPivotIds }
        try {
          if ('range' in panel) setPivotTimeline(pivotContext(), input)
          else setPivotSlicer(pivotContext(), input)
        } catch (error) {
          setMessage(error instanceof Error ? error.message : t('appSlicerFilterFailed'))
        }
      }} />
  }

  /** App-scope refs/state bundle for the extracted visual-insert actions (visual-actions.ts). */
  function visualContext(): VisualActionContext {
    return {
      adapterRef,
      univerRef,
      lazyWorkbookRef,
      visualDisposablesRef,
      visualInstallTimerRef,
      chartEditRef,
      chartVectorRef,
      shapeEditRef,
      setMessage,
      setRevision,
      setPendingEdits,
      pivotContext,
      queueDemoVisualInstall,
      refreshLazyVisuals,
    }
  }

  /** App-scope refs/state bundle for the extracted data-tool actions (data-tools-actions.ts). */
  function dataToolsContext(): DataToolsContext {
    return { univerRef, lazyWorkbookRef, setMessage, setPendingEdits, setAdvancedFilterColumns }
  }

  function pageLayoutContext(): PageLayoutContext {
    return { univerRef, lazyWorkbookRef, setMessage, setPendingEdits }
  }

  function saveContext(): SaveContext {
    return { univerRef, lazyWorkbookRef, setMessage, openLazyWorkbook }
  }

  function visualSyncContext(): VisualSyncContext {
    return {
      adapterRef,
      univerRef,
      lazyWorkbookRef,
      chartSyncRef,
      setMessage,
      setPendingEdits,
      refreshLazyVisuals,
      refreshDemoVisuals,
    }
  }

  /** Guards repeated picker/open requests while the browser host resolves a file. */
  const workbookOpeningRef = useRef(false)
  useEffect(() => {
    setVisualSelectionListener({
      select: (visual) =>
        setSelectedVisual((current) => (current?.id === visual.id ? current : visual)),
      deselect: () => setSelectedVisual(null),
    })
    setChartDialogListener((editKey, dialog) => setChartDialog({ kind: dialog, editKey }))
    return () => {
      setVisualSelectionListener(null)
      setChartDialogListener(null)
    }
  }, [])

  // The format pane follows the chart selection; deselecting closes it.
  useEffect(() => {
    if (!selectedVisual) setChartDialog(null)
  }, [selectedVisual])

  useLayoutEffect(() => {
    // Univer paints the grid on canvas, so it can't follow the CSS tokens —
    // mirror the <html data-theme> state into its official darkMode flag
    const prefersDark = window.matchMedia('(prefers-color-scheme: dark)')
    const isDarkTheme = () =>
      document.documentElement.getAttribute('data-theme') === 'dark' ||
      (!document.documentElement.hasAttribute('data-theme') && prefersDark.matches)
    const univerCreateStartedAt = performance.now()
    const bootstrapMs = univerCreateStartedAt
    const entryModuleReadyAt = Math.min(
      univerCreateStartedAt,
      Math.max(0, window.__genofficeXlsxEntryModuleReadyAt ?? 0),
    )
    const navigation = performance.getEntriesByType('navigation')[0] as
      PerformanceNavigationTiming | undefined
    const resourceReceivedAt = Math.min(
      entryModuleReadyAt,
      Math.max(0, navigation?.responseEnd ?? 0),
    )
    const bootstrapPhases = {
      resourceReceiveMs: resourceReceivedAt,
      moduleGraphReadyMs: entryModuleReadyAt - resourceReceivedAt,
      reactMountMs: univerCreateStartedAt - entryModuleReadyAt,
    }
    const runtime = createUniver({
      // green selection/highlight instead of Univer's default blue
      theme: greenTheme,
      darkMode: isDarkTheme(),
      locale: LocaleType.EN_US,
      locales: {
        [LocaleType.EN_US]: mergeLocales(
          UniverPresetSheetsCoreEnUS,
          UniverPresetSheetsConditionalFormattingEnUS,
          UniverPresetSheetsFilterEnUS,
          UniverPresetSheetsDataValidationEnUS,
          UniverPresetSheetsNoteEnUS,
          UniverPresetSheetsFindReplaceEnUS,
          UniverPresetSheetsSortEnUS,
          UniverPresetSheetsTableEnUS,
          // sheets-ui code in 0.25.1 references these two keys, but the language
          // pack shipped without the entries — unless patched, the raw
          // "sheets-ui.info.forceStringInfo" pops up for users.
          // mergeLocales shallow-merges namespaces, so the existing entries must
          // be spread; otherwise the whole sheets-ui namespace gets overwritten
          // (the sheet-tab context menu turns into bare keys).
          {
            'sheets-ui': {
              ...(UniverPresetSheetsCoreEnUS as Record<string, Record<string, unknown>>)[
                'sheets-ui'
              ],
              info: {
                ...(
                  UniverPresetSheetsCoreEnUS as Record<
                    string,
                    Record<string, Record<string, string>>
                  >
                )['sheets-ui']?.info,
                error: 'Number stored as text',
                forceStringInfo:
                  'The value in this cell is stored as text — it will not be treated as a ' +
                  'number in formulas.',
              },
            },
          },
        ),
      },
      presets: [
        UniverSheetsCorePreset({
          container: 'univer-container',
          // header: true + toolbar: false renders only the name box + formula
          // bar (the Univer ribbon needs both flags).
          header: true,
          toolbar: false,
          contextMenu: true,
          formulaBar: true,
          footer: {
            sheetBar: true,
            statisticBar: true,
            menus: true,
            // zoom lives in the custom full-width status bar (unified with docs/slides)
            zoomSlider: false,
          },
          statusBarStatistic: true,
        }),
        UniverSheetsDrawingPreset(),
        UniverSheetsConditionalFormattingPreset(),
        UniverSheetsFilterPreset(),
        UniverSheetsDataValidationPreset(),
        UniverSheetsNotePreset(),
        UniverSheetsFindReplacePreset(),
        UniverSheetsSortPreset(),
        UniverSheetsTablePreset(),
      ],
    })
    installCenterContinuousRender()
    installMergeBorderFix()
    installThickBorderFix()
    installCellClipAnchorFix()
    installRtlTextDirectionFix()
    installRtlGridMirror()
    installRichTextBidiFix()
    installLoadAutoHeightGate()
    const clearSelectionKeydown = (event: KeyboardEvent): void => {
      if (!shouldInterceptClearSelection(event, editingCellRef.current)) return
      event.preventDefault()
      event.stopImmediatePropagation()
      void runtime.univerAPI.executeCommand(CLEAR_SELECTION_CONTENT_COMMAND)
    }
    window.addEventListener('keydown', clearSelectionKeydown, true)
    const univerCreateMs = performance.now() - univerCreateStartedAt
    const worksheetInstallStartedAt = performance.now()
    loadSnapshotIntoUniver(runtime, initialSnapshot, 'new-workbook', 'Untitled')
    const worksheetInstallMs = performance.now() - worksheetInstallStartedAt
    const firstCommitStartedAt = performance.now()
    const sortFormulaRefs = installSortFormulaRefs(runtime)
    univerRef.current = runtime
    // live theme switching: main.tsx updates data-theme first (its listener
    // registered at bootstrap), so reading the attribute here is safe; the
    // matchMedia listener covers OS appearance flips while in system mode
    const themeService = runtime.univer.__getInjector().get(ThemeService)
    const applyUniverDark = () => {
      themeService.setDarkMode(isDarkTheme())
      crossHighlightRef.current?.refresh()
    }
    const offThemeChanged = window.desktopApi?.onThemeChanged?.(applyUniverDark)
    prefersDark.addEventListener('change', applyUniverDark)
    // Undo/redo stack occupancy: the QAT buttons grey out when there is nothing to apply
    const undoRedoService = runtime.univer.__getInjector().get(IUndoRedoService)
    const undoRedoSub = undoRedoService.undoRedoStatus$.subscribe(
      ({ undos, redos }: { undos: number; redos: number }) =>
        setUniverHist({ canUndo: undos > 0, canRedo: redos > 0 }),
    )
    // Programmatic installs (viewport streaming, file loads, merges, row
    // heights, notes, CF/filter rules) run through the same undoable commands
    // as user edits; they all raise journalSuppression, so drop their undo
    // entries there too — a freshly opened workbook starts with an empty
    // stack and undo can never strip loaded file content or layout.
    const originalPushUndoRedo = undoRedoService.pushUndoRedo.bind(undoRedoService)
    undoRedoService.pushUndoRedo = (item) => {
      if (!journalSuppression.active && !slicerUndo.current) originalPushUndoRedo(item)
    }
    // IUndoRedoService is registered lazily, so the injector hands out a redi
    // proxy that caches a bound copy of each method on first read — and the
    // initial snapshot load above reads pushUndoRedo before this wrapper is
    // assigned. The assignment lands on the real instance, but every caller
    // resolves the service through the same proxy and keeps getting the stale
    // cached original. Deleting the key clears that per-proxy cache so the
    // next read re-binds to the wrapper.
    Reflect.deleteProperty(undoRedoService, 'pushUndoRedo')
    // The window always starts blank now; still consume the one-shot
    // new-blank flag so it doesn't leak into the next workbook open.
    void window.desktopApi?.consumeNewBlankWorkbook?.()
    // Pull any shell-queued workbook ourselves: the shell's 'open' nudge loop
    // gives up after 30s, and on slow dev cold starts Univer mounts later than
    // that — the tab would strand as a blank in-memory workbook (no save, no
    // shapes) with the queued file silently never opened.
    void window.desktopApi?.hasQueuedWorkbook?.().then((queued) => {
      if (queued) void handleInspectWorkbook()
    })
    // Univer 0.25.1 also badges text parseable as date/time, phone numbers, and
    // other long numeric identifiers with "Number stored as text". Those values
    // should remain text, so clear the view type before the built-in marker
    // interceptor (priority 10). Short numeric text ("007", "20%") keeps its
    // warning.
    const dateTextDisposable = runtime.univer
      .__getInjector()
      .get(SheetInterceptorService)
      .intercept(INTERCEPTOR_POINT.CELL_CONTENT, {
        priority: 11,
        effect: InterceptorEffectEnum.Style,
        handler: (cell, _position, next) => {
          if (cell?.t === CellValueType.STRING && typeof cell.v === 'string') {
            if (isNumericIdentifierText(cell.v)) return next({ ...cell, t: undefined })
            if (isRealNum(cell.v)) return next(cell)
            const parsed = getNumfmtParseValueFilter(cell.v)
            if (parsed?.z && /[ymdhs]/i.test(parsed.z)) return next({ ...cell, t: undefined })
          }
          return next(cell)
        },
      })
    // Copying in a filtered sheet must skip hidden rows;
    // see filtered-copy.ts for why the built-in hook is not enough.
    const filteredCopyDisposable = installFilteredCopyHook(runtime)
    // Excel-compatible TSV plain text (TRUE/FALSE, quoted newlines).
    const tsvClipboardDisposable = installTsvClipboardFix(runtime)
    // Formula view: swap formula cells to their formula text per sheet.
    const formulaViewDisposable = installFormulaViewInterceptor(runtime, lazyWorkbookRef)
    // Formula bar shows harvested formula text on streamed workbooks whose
    // closure gave up; display-only, the engine never sees it.
    const formulaTextDisposable = installFormulaTextInterceptor(runtime, lazyWorkbookRef)
    // Preserve the file's cached display value when the local formula engine
    // cannot evaluate an otherwise valid Excel formula.
    const cachedFormulaFallbackDisposable = installCachedValueFallbackInterceptor(
      runtime,
      lazyWorkbookRef,
    )
    // Excel-parity number-format display: empty sections, text section,
    // _/* padding, General digit fitting, and static 1904 date serials.
    const numberFormatFixDisposable = installNumberFormatFix(
      runtime,
      () => lazyWorkbookRef.current?.file.date1904 === true,
    )
    // CELL("filename") resolves the session's on-disk path; converted
    // imports (needsSaveAs) count as never-saved, like Excel.
    const cellFilenameDisposable = installCellFilenameFunction(runtime, () => {
      const file = lazyWorkbookRef.current?.file
      return file && !file.needsSaveAs ? (file.path ?? null) : null
    })
    // RATE converges near -100% via bisection instead of erroring.
    const rateFallbackDisposable = installRateFallback(runtime)
    // Escaped quotes ("") no longer shift lexer indices and silently
    // rewrite committed formulas.
    const formulaLexerFixDisposable = installFormulaLexerFix(runtime)
    // Renaming a sheet to a case variant of itself is not a duplicate.
    const sheetRenameFixDisposable = installSheetRenameFix()
    // Arrow keys stop at the sheet edge instead of wrapping to the far side.
    const selectionWrapGuardDisposable = installSelectionWrapGuard(runtime)
    // Row-header double-click autofits every selected row, like Excel.
    const multiRowAutofitDisposable = installMultiRowAutofit(runtime)
    // Ctrl/Cmd+Arrow treats formula cells as occupied even when they display blank.
    registerExcelJumpNav(runtime)
    // Excel-standard worksheet navigation and whole-axis selection shortcuts.
    registerExcelShortcuts(runtime, (sheetId) => {
      const sheet = lazyWorkbookRef.current?.file.sheets.find((candidate) => candidate.id === sheetId)
      if (!sheet || sheet.rowCount <= 0 || sheet.columnCount <= 0) return null
      return { row: sheet.rowCount - 1, column: sheet.columnCount - 1 }
    })
    // Large expression-CF ranges register only equivalent folded axes and
    // the streamed row window, avoiding millions of engine formula trees.
    const cfFormulaFoldDisposable = installCfFormulaFold(runtime)
    crossHighlightRef.current = installCrossHighlight(runtime, {
      theme: () => (isDarkTheme() ? 'dark' : 'light'),
    })
    // Empty-value formula results (IFERROR/IF/CHOOSE over blank refs)
    // display as 0 like Excel.
    const nullResultDisposable = installFormulaNullResultFix(runtime)
    // MINIFS/MAXIFS with no matching rows return numeric zero, matching Excel.
    const ifsEmptySetDisposable = installIfsEmptySetFix(runtime)
    const excel365Aggregators = installExcel365Aggregators(runtime)
    const excel365Functions = installExcel365Functions(runtime)
    const criteriaCompareCacheDisposable = installCriteriaCompareCacheFix()
    const supportedFunctionProbeDisposable = installSupportedFunctionProbe(runtime)
    const formulaBarAutosizeDisposable = installFormulaBarAutosize(runtime)
    // Copy/cut load their selection into the lazy window first so streamed
    // workbooks don't serialize blanks for never-viewed rows.
    const copyMaterializeDisposable = installCopyMaterialize(runtime, lazyWorkbookRef, setMessage)
    // Active list cells expose Excel-like dropdown and input-message chrome.
    const dataValidationChromeDisposable = installActiveCellDataValidationChrome(runtime)
    // Rule-management panels show what each rule actually does: list options /
    // source range, CF formula text, ⚠ on #REF! dead rules.
    const ruleDetailDisposable = installRuleDetail(runtime)
    // Extend Univer's native Find session over rows that have not streamed
    // into the mounted grid yet; replacement still writes through Univer.
    const lazyFindDisposable = installLazyFindBridge({ runtime, lazyWorkbookRef, setMessage })
    const scrollDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.Scroll,
      (params) => {
        const { worksheet } = params
        // The event carries the true post-scroll position; getVisibleRange
        // inside loadVisibleRange lags a frame.
        const eventStart = params as { sheetViewStartRow?: number; sheetViewStartColumn?: number }
        void loadVisibleRange(
          runtime,
          lazyWorkbookRef,
          worksheet,
          setMessage,
          typeof eventStart.sheetViewStartRow === 'number' &&
            typeof eventStart.sheetViewStartColumn === 'number'
            ? { row: eventStart.sheetViewStartRow, column: eventStart.sheetViewStartColumn }
            : undefined,
        )
        let visible: ReturnType<typeof worksheet.getVisibleRange>
        try {
          visible = worksheet.getVisibleRange()
        } catch {
          // The lazy loader falls back to the top-left viewport while Univer
          // replaces its scroll controller; visual installation can wait.
          return
        }
        const viewportKey = visible
          ? `${worksheet.getSheetId()}:${visible.startRow}:${visible.endRow}:${visible.startColumn}:${visible.endColumn}`
          : worksheet.getSheetId()
        if (visualViewportKeyRef.current === viewportKey) return
        visualViewportKeyRef.current = viewportKey
        queueVisualInstall(
          runtime,
          lazyWorkbookRef,
          visualDisposablesRef,
          visualInstallTimerRef,
          worksheet.getSheetId(),
          chartEditRef,
          chartVectorRef,
          shapeEditRef,
        )
        queueSparklineInstall(
          runtime,
          lazyWorkbookRef,
          sparklineDisposablesRef,
          sparklineTimerRef,
          worksheet.getSheetId(),
        )
      },
    )
    const zoomDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.SheetZoomChanged,
      ({ worksheet }) => {
        setZoomPercent(Math.round(worksheet.getZoom() * 100))
      },
    )
    // In-cell editor open/closed, read by the AutoSave tick: saving reloads
    // the workbook and would wipe an in-progress edit.
    const editStartDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.SheetEditStarted,
      () => {
        editingCellRef.current = true
      },
    )
    const editEndDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.SheetEditEnded,
      () => {
        editingCellRef.current = false
      },
    )
    const sheetDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.ActiveSheetChanged,
      ({ activeSheet }) => {
        setControlSheetId(activeSheet.getSheetId())
        void loadVisibleRange(runtime, lazyWorkbookRef, activeSheet, setMessage)
        if (lazyWorkbookRef.current?.closure.bySheet) void activateFormulaClosure(runtime, lazyWorkbookRef, setMessage)
        // formula view is per-sheet (sheetView/@showFormulas)
        applyShowFormulasView(runtime, lazyWorkbookRef.current, activeSheet.getSheetId())
        // zoom is per-sheet state; echo the new sheet's level
        setZoomPercent(Math.round(activeSheet.getZoom() * 100))
        refreshSelectionFormatRef.current()
        visualViewportKeyRef.current = ''
        if (!lazyWorkbookRef.current) {
          queueDemoVisualInstall(runtime, activeSheet.getSheetId())
        }
        queueVisualInstall(
          runtime,
          lazyWorkbookRef,
          visualDisposablesRef,
          visualInstallTimerRef,
          activeSheet.getSheetId(),
          chartEditRef,
          chartVectorRef,
          shapeEditRef,
        )
        queueSparklineInstall(
          runtime,
          lazyWorkbookRef,
          sparklineDisposablesRef,
          sparklineTimerRef,
          activeSheet.getSheetId(),
        )
      },
    )
    const editDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.BeforeSheetEditStart,
      (event) => {
        const state = lazyWorkbookRef.current
        if (!state) return
        const sheetId = event.worksheet.getSheetId()
        const sheet = state.file.sheets.find((candidate) => candidate.id === sheetId)
        if (!sheet) return
        // Pivot output is baked into the worksheet; editing it would corrupt
        // the file's pivot semantics. Protected in every load mode.
        if (
          sheet.pivotRanges.some(
            (range) =>
              event.row >= range.startRow &&
              event.row <= range.endRow &&
              event.column >= range.startColumn &&
              event.column <= range.endColumn,
          )
        ) {
          event.cancel = true
          setMessage(t('appPivotCellNoEdit'))
          return
        }
        // Fully-loaded workbooks have nothing left to stream in.
        if (state.flags.preloadComplete) return
        // Editing a cell whose original content hasn't streamed in yet would
        // silently overwrite data the user never saw. Beyond the file's used
        // range every cell is genuinely empty, so those edits are safe — and
        // so are rows/columns inserted this session (journal-owned, nothing
        // streams into them). Bounds are screen-space: structural ops shift
        // the data extent.
        const ops = state.editJournal.structuralOps.get(sheetId) ?? []
        const beyondData =
          event.row >= sheet.rowCount + netAxisDelta(ops, 'row') ||
          event.column >= sheet.columnCount + netAxisDelta(ops, 'column')
        const journalOwned =
          ops.length > 0 &&
          (screenToFile(ops, 'row', event.row) === null ||
            screenToFile(ops, 'column', event.column) === null)
        const loaded = state.loadedRanges.get(sheetId)
        const inLoaded =
          loaded !== undefined &&
          event.row >= loaded.startRow &&
          event.row <= loaded.endRow &&
          event.column >= loaded.startColumn &&
          event.column <= loaded.endColumn
        const inFrozen =
          loaded !== undefined &&
          (event.row < (sheet.freeze?.frozenRows ?? 0) ||
            event.column < (sheet.freeze?.frozenColumns ?? 0))
        if (!beyondData && !journalOwned && !inLoaded && !inFrozen) {
          event.cancel = true
          setMessage(t('appAreaStreaming'))
        }
      },
    )
    const journalDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.CommandExecuted,
      (event) => {
        if (journalSuppression.active) return
        // The formula engine re-applies cached results with these execution
        // options; they are derived state, never user edits.
        const options = event.options as { fromFormula?: boolean } | undefined
        if (options?.fromFormula) return
        // The copy finished (or failed); a stale source must not claim a
        // later, unrelated insert-sheet.
        if (event.id === COPY_SHEET_COMMAND) {
          pendingCopySource = undefined
          return
        }
        const rowColumn = ROW_COLUMN_MUTATIONS[event.id]
        const merge = MERGE_MUTATIONS[event.id]
        const axisAttr = AXIS_ATTR_MUTATIONS[event.id]
        if (
          event.id !== SET_RANGE_VALUES_MUTATION &&
          event.id !== SET_NUMFMT_MUTATION &&
          !rowColumn &&
          !merge &&
          !axisAttr &&
          !SHEET_LIFECYCLE_MUTATIONS.has(event.id) &&
          event.id !== REORDER_RANGE_MUTATION &&
          !FILTER_MUTATIONS.has(event.id) &&
          !CF_MUTATIONS.has(event.id) &&
          !DV_MUTATIONS.has(event.id) &&
          !DEFINED_NAME_MUTATIONS.has(event.id) &&
          !NOTE_MUTATIONS.has(event.id) &&
          event.id !== MOVE_RANGE_MUTATION &&
          event.id !== MOVE_ROWS_MUTATION &&
          event.id !== SET_FROZEN_MUTATION &&
          event.id !== SET_TAB_COLOR_MUTATION &&
          event.id !== TOGGLE_GRIDLINES_MUTATION
        ) {
          return
        }
        const state = lazyWorkbookRef.current
        if (!state) {
          // Demo mode journals nothing, but chart↔data sync still applies.
          if (event.id === SET_RANGE_VALUES_MUTATION) {
            const demoParams = event.params as
              { subUnitId?: string; cellValue?: unknown } | undefined
            const bounds = cellValueBounds(demoParams?.cellValue)
            if (demoParams?.subUnitId && bounds) queueChartDataSync(demoParams.subUnitId, bounds)
          }
          return
        }
        const params = event.params as
          | {
              unitId?: string
              subUnitId?: string
              sheetId?: string
              cellValue?: unknown
              range?: IRange
              ranges?: IRange[]
              name?: string
              sheet?: { id?: string; name?: string }
            }
          | undefined
        if (params?.unitId !== `file-${state.file.sha256}`) return
        if (NOTE_MUTATIONS.has(event.id)) {
          const noteSheetId = params.sheetId ?? params.subUnitId
          if (noteSheetId) {
            if (event.id === 'sheet.mutation.update-note') {
              const { row, col } = event.params as { row: number; col: number }
              const range = runtime.univerAPI.getActiveWorkbook()?.getSheetBySheetId(noteSheetId)?.getRange(row, col)
              const note = range?.getNote()
              if (range && note && (isThreadNote(note) || notePicture(note))) {
                // Univer captures a note when it registers its range for structural undo.
                // Rebind the stored note after replies, edits and their undo/redo.
                journalSuppression.active = true
                try {
                  range.deleteNote()
                  range.createOrUpdateNote(note)
                } finally {
                  journalSuppression.active = false
                }
              }
            }
            recordNoteChange(state.editJournal, noteSheetId)
            setPendingEdits(journalSize(state.editJournal))
            refreshComments(value => value + 1)
          }
          return
        }
        if (SHEET_LIFECYCLE_MUTATIONS.has(event.id)) {
          if (event.id === 'sheet.mutation.insert-sheet') {
            const { id, name } = params.sheet ?? {}
            if (typeof id === 'string' && typeof name === 'string') {
              if (pendingCopySource !== undefined) {
                recordSheetDuplicate(state.editJournal, id, name, pendingCopySource)
                pendingCopySource = undefined
              } else {
                recordSheetInsert(state.editJournal, id, name)
              }
            }
          } else if (event.id === 'sheet.mutation.remove-sheet') {
            if (typeof params.subUnitId === 'string') {
              recordSheetRemove(state.editJournal, params.subUnitId)
            }
          } else if (event.id === 'sheet.mutation.set-worksheet-order') {
            recordSheetOrderChange(state.editJournal)
          } else if (event.id === 'sheet.mutation.set-worksheet-hidden') {
            const hidden = (params as { hidden?: number | boolean }).hidden
            if (typeof params.subUnitId === 'string' && hidden !== undefined) {
              const originallyHidden =
                state.file.sheets.find((sheet) => sheet.id === params.subUnitId)?.hidden ?? false
              recordSheetHidden(
                state.editJournal,
                params.subUnitId,
                hidden === true || hidden === 1,
                originallyHidden,
              )
            }
          } else if (typeof params.subUnitId === 'string' && typeof params.name === 'string') {
            const originalName = state.file.sheets.find(
              (sheet) => sheet.id === params.subUnitId,
            )?.name
            // The live sync matches series refs against live sheet names, so
            // in-memory refs must follow the rename (the file's own c:f refs
            // are rewritten independently at save time).
            const previousName =
              state.editJournal.sheets.renamed.get(params.subUnitId) ??
              state.editJournal.sheets.added.get(params.subUnitId)?.name ??
              originalName
            recordSheetRename(state.editJournal, params.subUnitId, params.name, originalName)
            if (previousName !== undefined && previousName !== params.name) {
              renameChartRefsForSheet(state, previousName, params.name)
            }
          }
          setPendingEdits(journalSize(state.editJournal))
          return
        }
        // Move-range carries its sheet ids inside from/to, not at top level.
        if (event.id === MOVE_RANGE_MUTATION) {
          const move = event.params as
            | {
                from?: { subUnitId?: string; value?: unknown }
                to?: { subUnitId?: string; value?: unknown }
                fromRange?: IRange
                toRange?: IRange
              }
            | undefined
          const fromSheet = move?.from?.subUnitId ?? params.subUnitId
          const toSheet = move?.to?.subUnitId ?? params.subUnitId
          const fromRange = move?.fromRange ?? matrixBounds(move?.from?.value)
          const toRange = move?.toRange ?? matrixBounds(move?.to?.value)
          if (fromSheet && fromRange) journalRangeSnapshot(runtime, state, fromSheet, fromRange)
          if (toSheet && toRange) journalRangeSnapshot(runtime, state, toSheet, toRange)
          // Moved cells feed charts too, same as value mutations.
          if (fromSheet && fromRange) queueChartDataSync(fromSheet, fromRange)
          if (toSheet && toRange) queueChartDataSync(toSheet, toRange)
          setPendingEdits(journalSize(state.editJournal))
          return
        }
        // Workbook-level: defined-name mutations carry no subUnitId.
        if (DEFINED_NAME_MUTATIONS.has(event.id)) {
          recordDefinedNamesChange(state.editJournal)
          setPendingEdits(journalSize(state.editJournal))
          return
        }
        if (!params.subUnitId) return
        if (axisAttr) {
          const attrParams = event.params as {
            ranges?: IRange[]
            rowHeight?: number | Record<number, number>
            colWidth?: number | Record<number, number>
            autoHeightInfo?: number | Record<number, number>
          }
          const uniform = axisAttr.axis === 'row' ? attrParams.rowHeight : attrParams.colWidth
          const toFileSize = (pixels: number): number =>
            axisAttr.axis === 'row'
              ? Math.round(pixels * 0.75 * 100) / 100
              : pixelsToCharacterWidth(pixels)
          for (const range of attrParams.ranges ?? []) {
            const start = axisAttr.axis === 'row' ? range.startRow : range.startColumn
            const end = axisAttr.axis === 'row' ? range.endRow : range.endColumn
            if (!Number.isInteger(start) || !Number.isInteger(end) || end < start) continue
            if (end - start >= 100_000) continue
            const sizeKind = axisAttr.axis === 'row' ? 'set-row-size' : 'set-col-size'
            if (axisAttr.kind === 'hidden') {
              recordStructuralOp(state.editJournal, params.subUnitId, {
                kind: axisAttr.axis === 'row' ? 'set-rows-hidden' : 'set-cols-hidden',
                start,
                end,
                hidden: axisAttr.hidden === true,
              })
            } else if (axisAttr.kind === 'auto-size') {
              // Setting an explicit height ALSO emits this mutation with
              // autoHeightInfo=0 (auto off) — only auto ON resets the height.
              const info = attrParams.autoHeightInfo
              if (typeof info === 'number') {
                if (info === 1) {
                  recordStructuralOp(state.editJournal, params.subUnitId, {
                    kind: sizeKind,
                    start,
                    end,
                    size: null,
                  })
                }
              } else if (info && typeof info === 'object') {
                for (let line = start; line <= end; line += 1) {
                  if (info[line] !== 1) continue
                  recordStructuralOp(state.editJournal, params.subUnitId, {
                    kind: sizeKind,
                    start: line,
                    end: line,
                    size: null,
                  })
                }
              }
            } else if (typeof uniform === 'number') {
              recordStructuralOp(state.editJournal, params.subUnitId, {
                kind: sizeKind,
                start,
                end,
                size: toFileSize(uniform),
              })
            } else if (uniform && typeof uniform === 'object') {
              // Per-line sizes (undo restores): one op per line in the range.
              for (let line = start; line <= end; line += 1) {
                const pixels = uniform[line]
                if (typeof pixels !== 'number') continue
                recordStructuralOp(state.editJournal, params.subUnitId, {
                  kind: sizeKind,
                  start: line,
                  end: line,
                  size: toFileSize(pixels),
                })
              }
            }
          }
          setPendingEdits(journalSize(state.editJournal))
          return
        }
        if (FILTER_MUTATIONS.has(event.id)) {
          recordFilterChange(state.editJournal, params.subUnitId)
          setPendingEdits(journalSize(state.editJournal))
          return
        }
        if (CF_MUTATIONS.has(event.id)) {
          recordCfChange(state.editJournal, params.subUnitId)
          setPendingEdits(journalSize(state.editJournal))
          return
        }
        if (DV_MUTATIONS.has(event.id)) {
          if (params.subUnitId) {
            recordDvChange(state.editJournal, params.subUnitId)
            setPendingEdits(journalSize(state.editJournal))
          }
          return
        }
        if (event.id === SET_FROZEN_MUTATION) {
          // Recording from the mutation (not the ribbon handler) keeps the
          // journal in step with Univer's undo/redo of the freeze.
          const freeze = event.params as
            { subUnitId?: string; ySplit?: number; xSplit?: number } | undefined
          if (freeze?.subUnitId && !isSheetRemoved(state.editJournal, freeze.subUnitId)) {
            recordPageSetup(state.editJournal, freeze.subUnitId, {
              frozenRows: Math.max(0, freeze.ySplit ?? 0),
              frozenColumns: Math.max(0, freeze.xSplit ?? 0),
            })
            setPendingEdits(journalSize(state.editJournal))
          }
          return
        }
        if (event.id === TOGGLE_GRIDLINES_MUTATION) {
          const gridlines = event.params as
            { subUnitId?: string; showGridlines?: number } | undefined
          if (
            gridlines?.subUnitId &&
            gridlines.showGridlines !== undefined &&
            !isSheetRemoved(state.editJournal, gridlines.subUnitId)
          ) {
            recordPageSetup(state.editJournal, gridlines.subUnitId, {
              showGridlines: gridlines.showGridlines === 1,
            })
            setPendingEdits(journalSize(state.editJournal))
          }
          return
        }
        if (event.id === SET_TAB_COLOR_MUTATION) {
          const tabColor = event.params as { subUnitId?: string; color?: string | null } | undefined
          if (tabColor?.subUnitId && !isSheetRemoved(state.editJournal, tabColor.subUnitId)) {
            const color = tabColor.color
            recordPageSetup(state.editJournal, tabColor.subUnitId, {
              tabColor:
                typeof color === 'string' && /^#[0-9A-Fa-f]{6}$/.test(color)
                  ? color.toUpperCase()
                  : null,
            })
            setPendingEdits(journalSize(state.editJournal))
          }
          return
        }
        if (event.id === REORDER_RANGE_MUTATION) {
          if (params.range) {
            journalRangeSnapshot(runtime, state, params.subUnitId, params.range)
            // Sorted cells feed charts too, same as value mutations.
            queueChartDataSync(params.subUnitId, params.range)
            setPendingEdits(journalSize(state.editJournal))
          }
          return
        }
        if (rowColumn || event.id === MOVE_ROWS_MUTATION) {
          let structuralOp: StructuralJournalOp
          if (rowColumn) {
            const range = params.range
            if (!range) return
            const index = rowColumn.axis === 'row' ? range.startRow : range.startColumn
            const count =
              rowColumn.axis === 'row'
                ? range.endRow - range.startRow + 1
                : range.endColumn - range.startColumn + 1
            if (count <= 0) return
            structuralOp = { kind: rowColumn.kind, index, count }
          } else {
            const move = event.params as { sourceRange?: IRange; targetRange?: IRange } | undefined
            if (!move?.sourceRange || !move.targetRange) return
            const index = move.sourceRange.startRow
            const count = move.sourceRange.endRow - move.sourceRange.startRow + 1
            const before = move.targetRange.startRow
            if (count <= 0 || (before >= index && before <= index + count)) return
            structuralOp = { kind: 'move-rows', index, count, before }
          }
          const structuralSheetId = params.subUnitId
          // Refs are matched by live sheet name (they follow renames).
          const structuralSheetName =
            runtime.univerAPI
              .getActiveWorkbook()
              ?.getSheetBySheetId(structuralSheetId)
              ?.getSheetName() ??
            state.file.sheets.find((sheet) => sheet.id === structuralSheetId)?.name
          recordStructuralOp(
            state.editJournal,
            structuralSheetId,
            structuralOp,
            structuralSheetName,
          )
          // File visuals shift on-screen too (the save shifts the file's own
          // anchors and c:f refs independently); keeping the in-memory copy in
          // the new space keeps the preview and the live data sync honest.
          state.file.visuals.forEach((visual, at) => {
            state.file.visuals[at] = shiftVisualForStructuralOp(
              visual,
              structuralSheetId,
              structuralSheetName,
              structuralOp,
            )
          })
          refreshLazyVisuals(state)
          const protectedRanges = state.sheetProtectedRanges.get(structuralSheetId)
          if (protectedRanges && protectedRanges.length > 0) {
            state.sheetProtectedRanges.set(
              structuralSheetId,
              mapProtectedRanges(protectedRanges, [structuralOp]),
            )
          }
          // Univer shifted its installed cells itself, but the loaded-range
          // bookkeeping and frozen strip are now stale — refetch the viewport
          // through the updated coordinate mapping. Moves are exempt: they
          // are gated to fully loaded sheets, and the refetch would re-install
          // cells through undoable commands, burying the move's undo entry.
          if (structuralOp.kind !== 'move-rows') {
            state.loadedRanges.delete(params.subUnitId)
            state.frozenStripKeys.delete(params.subUnitId)
          }
          // Pinned closure values shift with the model; pinned formulas are
          // dropped — Univer rewrote their references in the model, so a
          // stale snapshot must not be re-applied after eviction.
          const pinnedClosure = state.closure.pinned.get(params.subUnitId)
          if (pinnedClosure && 'index' in structuralOp) {
            const shifted = shiftPinnedCells(pinnedClosure, structuralOp)
            for (const [key, cell] of [...shifted]) {
              if (cell.f !== undefined) shifted.delete(key)
            }
            state.closure.pinned.set(params.subUnitId, shifted)
          }
          // The recalc fallback reads the on-disk file; structural edits
          // desync every coordinate, so its overlays must not re-apply.
          state.recalc.overlay.clear()
          state.recalc.formulaCells.clear()
          const activeSheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
          if (activeSheet?.getSheetId() === params.subUnitId) {
            void loadVisibleRange(runtime, lazyWorkbookRef, activeSheet, setMessage)
          }
          setPendingEdits(journalSize(state.editJournal))
          return
        }
        if (merge) {
          for (const range of params.ranges ?? []) {
            if (range.endRow < range.startRow || range.endColumn < range.startColumn) continue
            recordStructuralOp(state.editJournal, params.subUnitId, {
              kind: merge,
              range: {
                startRow: range.startRow,
                endRow: range.endRow,
                startColumn: range.startColumn,
                endColumn: range.endColumn,
              },
            })
          }
          setPendingEdits(journalSize(state.editJournal))
          return
        }
        // Copy-sheet batches a large source's cellData into follow-up chunk
        // mutations; the save clones the worksheet part, so journaling them
        // as edits would duplicate (and re-encode) content the clone covers.
        if ((event.params as { __splitChunk__?: boolean } | undefined)?.__splitChunk__) return
        const recorded =
          event.id === SET_NUMFMT_MUTATION
            ? recordSetNumfmt(state.editJournal, params.subUnitId, params)
            : recordSetRangeValues(state.editJournal, params.subUnitId, params.cellValue)
        if (recorded.length === 0) return
        setPendingEdits(journalSize(state.editJournal))
        const contentEdited = recorded.some(
          (entry) => entry.hasValue || entry.formula !== undefined,
        )
        if (contentEdited) {
          if (state.file.hasCellPictures || state.editJournal.pictureSheets.has(params.subUnitId))
            refreshLazyVisuals(state)
          const valueEntries = recorded.filter(
            (entry) => entry.hasValue || entry.formula !== undefined,
          )
          queueChartDataSync(params.subUnitId, {
            startRow: Math.min(...valueEntries.map((entry) => entry.row)),
            endRow: Math.max(...valueEntries.map((entry) => entry.row)),
            startColumn: Math.min(...valueEntries.map((entry) => entry.column)),
            endColumn: Math.max(...valueEntries.map((entry) => entry.column)),
          })
          // Sparkline values read live from the grid — re-render them too.
          if (
            state.editJournal.sparklineAdds.length > 0 ||
            state.file.sheets.some((sheet) => sheet.sparklines.length > 0)
          ) {
            queueSparklineInstall(
              runtime,
              lazyWorkbookRef,
              sparklineDisposablesRef,
              sparklineTimerRef,
              params.subUnitId,
            )
          }
        }
        if (
          !state.formulaMode &&
          contentEdited &&
          formulaClosureStatus(state, params.subUnitId) === 'unavailable' &&
          state.recalc.failures < RECALC_MAX_FAILURES
        ) {
          queueFormulaRecalc(runtime, lazyWorkbookRef, setMessage)
        } else if (
          !state.formulaMode &&
          formulaClosureStatus(state, params.subUnitId) !== 'active' &&
          recorded.some((entry) => entry.formula)
        ) {
          setMessage(t('appFormulaRecordedPartial'))
        }
      },
    )
    const structuralDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.BeforeCommandExecute,
      (event) => {
        const state = lazyWorkbookRef.current
        if (journalSuppression.active || !state) return
        if (event.id === 'sheet.operation.add-note-popup' || event.id === 'sheet.command.update-note' || event.id === 'sheet.command.delete-note') {
          const args = event.params as { threadedComment?: boolean; subUnitId?: string; row?: number; col?: number } | undefined
          if (!args?.threadedComment) {
            const book = runtime.univerAPI.getActiveWorkbook()
            const range = args?.row !== undefined && args.col !== undefined
              ? (args.subUnitId ? book?.getSheetBySheetId(args.subUnitId) : book?.getActiveSheet())?.getRange(args.row, args.col)
              : book?.getActiveRange()
            // The native text editor submits just the note properties it changes.
            // An explicit null still removes a picture, and native undo replays its own mutation.
            if (event.id === 'sheet.command.update-note' && range) {
              const update = event.params as { note?: Record<string, unknown> }
              const picture = notePicture(range.getNote())
              if (picture && update.note && !('picture' in update.note)) update.note = { ...update.note, picture }
            }
            if (isThreadNote(range?.getNote())) {
              event.cancel = true
              setReviewPane('comments')
              return
            }
          }
        }
        if (event.id === SET_RANGE_VALUES_COMMAND || event.id === SET_RANGE_VALUES_MUTATION) {
          const options = event.options as { fromFormula?: boolean } | undefined
          if (options?.fromFormula) return
          const params = event.params as
            { subUnitId?: string; value?: unknown; cellValue?: unknown } | undefined
          if (event.id === SET_RANGE_VALUES_MUTATION && params?.subUnitId && params.cellValue &&
              (state.editJournal.hasCachedTextFormulas || state.file.hasCellPictures || state.editJournal.pictureSheets.has(params.subUnitId))) {
            const worksheet = runtime.univerAPI.getActiveWorkbook()?.getSheetBySheetId(params.subUnitId)
            if (worksheet) detachOverwrittenCellMetadata(worksheet, params.cellValue as Parameters<typeof detachOverwrittenCellMetadata>[1])
          }
          const formulas = collectCellFormulaTexts(params?.value ?? params?.cellValue)
          if (formulas.length > 0) {
            const sheetId =
              params?.subUnitId ??
              runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
            const hostName = state.file.sheets.find((sheet) => sheet.id === sheetId)?.name ?? ''
            const sheets = state.file.sheets.map((sheet) => ({
              name: sheet.name,
              rows: sheet.rowCount,
              columns: sheet.columnCount,
            }))
            const failure = formulas
              .map((formula) => quadraticFormulaError(formula, hostName, sheets))
              .find((error) => error !== null)
            if (failure) {
              event.cancel = true
              setMessage(failure)
            }
          }
          return
        }
        if (CF_RULE_COMMAND_PATTERN.test(event.id)) {
          // The Univer panel offers rules base OOXML cannot hold (x14-only
          // icon sets, date-occurring, equal/notEqual average, …); block them
          // here instead of failing the whole save later.
          const rule = (
            event.params as
              | {
                  rule?: { rule?: Record<string, unknown> & { type?: string; config?: unknown } }
                }
              | undefined
          )?.rule?.rule
          if (rule?.type === 'iconSet' && !iconSetSaveable(rule.config)) {
            event.cancel = true
            setMessage(t('appIconSetUnsupported'))
            return
          }
          if (rule && cfRuleUnsaveableReason(rule) !== null) {
            event.cancel = true
            setMessage(t('appCfRuleUnsaveable'))
          }
          return
        }
        if (STRUCTURAL_EDIT_COMMAND_PATTERN.test(event.id)) {
          // Row/column inserts/removals and merges are allowed in every load
          // mode: viewport reads translate screen ↔ file coordinates through
          // the journaled operation stream (view-transform.ts), and the save
          // replays the same stream against the file. Sheets carrying pivot
          // tables are the exception — a shift would desync the baked pivot
          // output from its definition.
          const subUnitId =
            (event.params as { subUnitId?: string } | undefined)?.subUnitId ??
            runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
          const sheet = state.file.sheets.find((candidate) => candidate.id === subUnitId)
          if (sheet && sheet.pivotRanges.length > 0) {
            event.cancel = true
            setMessage(t('appPivotSheetNoStructural'))
            return
          }
          if (sheet && /^sheet\.command\.remove-(row|col)/.test(event.id)) {
            const workbook = runtime.univerAPI.getActiveWorkbook()
            const range =
              (event.params as { range?: IRange } | undefined)?.range ??
              workbook?.getActiveRange()?.getRange()
            if (workbook && range) {
              const operation = event.id.includes('remove-row')
                ? {
                    op: 'delete_rows' as const,
                    sheetId: sheet.id,
                    row: range.startRow + 1,
                    count: range.endRow - range.startRow + 1,
                  }
                : {
                    op: 'delete_cols' as const,
                    sheetId: sheet.id,
                    column: columnLabel(range.startColumn),
                    count: range.endColumn - range.startColumn + 1,
                  }
              const failure = structuralDeleteFormulaErrorSync(state, workbook, operation)
              if (failure) {
                event.cancel = true
                setMessage(failure)
              }
            }
          }
          return
        }
        if (
          SORT_COMMAND_PATTERN.test(event.id) ||
          FILTER_COMMAND_PATTERN.test(event.id) ||
          event.id === MOVE_RANGE_COMMAND ||
          event.id === MOVE_ROWS_COMMAND
        ) {
          const subUnitId =
            (event.params as { subUnitId?: string } | undefined)?.subUnitId ??
            runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
          const isAddedSheet =
            subUnitId !== undefined && state.editJournal.sheets.added.has(subUnitId)
          // Sorting, filtering, and range moves read/rewrite model content,
          // so partially streamed data would silently produce wrong results.
          if (!isAddedSheet && (!state.formulaMode || !state.flags.preloadComplete)) {
            event.cancel = true
            setMessage(t('appNeedFullLoadSort'))
            return
          }
          if (
            (event.id === MOVE_RANGE_COMMAND || event.id === MOVE_ROWS_COMMAND) &&
            state.file.sheets.find((candidate) => candidate.id === subUnitId)?.pivotRanges.length
          ) {
            event.cancel = true
            setMessage(t('appPivotSheetNoMove'))
            return
          }
          return
        }
        if (event.id === AUTO_FILL_COMMAND && !state.flags.preloadComplete) {
          const target = (event.params as { targetRange?: IRange } | undefined)?.targetRange
          const subUnitId =
            (event.params as { subUnitId?: string } | undefined)?.subUnitId ??
            runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
          const sheet = state.file.sheets.find((candidate) => candidate.id === subUnitId)
          const loaded = subUnitId === undefined ? undefined : state.loadedRanges.get(subUnitId)
          const ops =
            subUnitId === undefined ? [] : (state.editJournal.structuralOps.get(subUnitId) ?? [])
          const beyondRow = sheet === undefined ? 0 : sheet.rowCount + netAxisDelta(ops, 'row')
          const beyondColumn =
            sheet === undefined ? 0 : sheet.columnCount + netAxisDelta(ops, 'column')
          const covered =
            target !== undefined &&
            (target.startRow >= beyondRow ||
              target.startColumn >= beyondColumn ||
              (loaded !== undefined &&
                target.startRow >= loaded.startRow &&
                target.endRow <= loaded.endRow &&
                target.startColumn >= loaded.startColumn &&
                target.endColumn <= loaded.endColumn))
          if (!covered) {
            event.cancel = true
            setMessage(t('appAutofillStreaming'))
          }
          return
        }
        if (DV_EDIT_COMMAND_PATTERN.test(event.id)) {
          const subUnitId =
            (event.params as { subUnitId?: string } | undefined)?.subUnitId ??
            runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
          const isAddedSheet =
            subUnitId !== undefined && state.editJournal.sheets.added.has(subUnitId)
          // The save rewrites the whole section from Univer's model, so the
          // file's own rules must be in the model before any edit.
          if (!isAddedSheet && (subUnitId === undefined || !state.appliedDvSheets.has(subUnitId))) {
            event.cancel = true
            setMessage(t('appDvNeedsIndexed'))
          }
          return
        }
        if (event.id === COPY_SHEET_COMMAND) {
          const subUnitId =
            (event.params as { subUnitId?: string } | undefined)?.subUnitId ??
            runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
          const isAddedSheet =
            subUnitId !== undefined && state.editJournal.sheets.added.has(subUnitId)
          // The Univer-side copy clones the model, so a partially streamed
          // source would produce a copy with silently missing data.
          if (!isAddedSheet && (!state.formulaMode || !state.flags.preloadComplete)) {
            event.cancel = true
            setMessage(t('appDuplicateNeedsFullLoad'))
            return
          }
          const sheet = state.file.sheets.find((candidate) => candidate.id === subUnitId)
          if (sheet && sheet.pivotRanges.length > 0) {
            event.cancel = true
            setMessage(t('appPivotSheetNoDuplicate'))
            return
          }
          if (subUnitId !== undefined) pendingCopySource = subUnitId
          return
        }
        if (BLOCKED_COMMAND_PATTERN.test(event.id)) {
          event.cancel = true
          setMessage(t('appMoveRowsColsUnsaved'))
        }
      },
    )
    // File-menu accelerators (⌘O/⌘S/⇧⌘S) arrive from the main process.
    const unsubscribeMenu =
      window.desktopApi?.onMenuAction((action) => menuActionRef.current(action)) ??
      (() => undefined)
    // Close guard chose Save: run the journal save and report the outcome.
    const unsubscribeCloseSave =
      window.desktopApi?.onCloseSaveRequest?.(() => void closeSaveRef.current()) ??
      (() => undefined)
    const selectionDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.SelectionChanged,
      () => {
        refreshSelectionFormatRef.current()
        // A grid click ends any floating-visual selection.
        clearVisualSelection()
      },
    )
    // Style edits from the ribbon, dialogs, and undo/redo all land as these
    // mutations; re-reading the selection keeps the ribbon echo current.
    const formatEchoDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.CommandExecuted,
      ({ id }) => {
        if (
          id === SET_RANGE_VALUES_MUTATION ||
          id === SET_NUMFMT_MUTATION ||
          id === REMOVE_NUMFMT_MUTATION
        ) {
          refreshSelectionFormatRef.current()
        }
      },
    )
    const clickDisposable = runtime.univerAPI.addEvent(
      runtime.univerAPI.Event.CellClicked,
      ({ worksheet, row, column }) => {
        const state = lazyWorkbookRef.current
        if (!state) return
        // A journaled link edit (set, changed, or removed) wins over the
        // file's streamed target.
        const journaled = hyperlinkEditAt(state.editJournal, worksheet.getSheetId(), row, column)
        const target =
          journaled !== undefined
            ? journaled
            : state.hyperlinkTargets.get(worksheet.getSheetId())?.get(`${row}:${column}`)
        if (target?.startsWith('http')) {
          void window.desktopApi.openExternal(target)
        } else if (target?.startsWith('#')) {
          navigateToAnchor(runtime, target.slice(1), setMessage)
        }
      },
    )
    let firstCommitFrame = 0
    let blankInitializationStarted = false
    const waitForFirstCommit = () => {
      firstCommitFrame = window.requestAnimationFrame(() => {
        const workbook = runtime.univerAPI.getActiveWorkbook()
        const worksheet = workbook?.getActiveSheet()
        const canvas = document.querySelector('#univer-container canvas')
        if (!workbook || !worksheet || !canvas) {
          waitForFirstCommit()
          return
        }
        const trace = {
          operation: 'xlsx.editor.cold_start',
          phases: {
            bootstrapMs,
            univerCreateMs,
            worksheetInstallMs,
            firstCommitMs: performance.now() - firstCommitStartedAt,
          },
          bootstrapPhases,
        } as const
        if (blankInitializationStarted) return
        blankInitializationStarted = true
        const initialization = browserHostRef.current!
          .createBlankWorkbook()
          .then(async (opened) => {
            if (lazyWorkbookRef.current) {
              await window.desktopApi.closeWorkbook(opened.sessionId)
              return
            }
            await trackWorkbookOpen(opened)
          })
          .catch((error: unknown) => {
            setMessage(error instanceof Error ? error.message : t('appOpenFailed'))
          })
          .finally(() => setBlankBackingReady(true))
        // The first visible canvas remains the cold-start boundary. Commands
        // released by that ACK wait for the native blank package to become the
        // same mounted workbook authority before they can mutate it.
        workbookReadyRef.current = initialization
        startupTraceRef.current!.resolve(trace)
      })
    }
    waitForFirstCommit()
    return () => {
      window.cancelAnimationFrame(firstCommitFrame)
      unsubscribeMenu()
      unsubscribeCloseSave()
      offThemeChanged?.()
      window.removeEventListener('keydown', clearSelectionKeydown, true)
      undoRedoSub.unsubscribe()
      undoRedoService.pushUndoRedo = originalPushUndoRedo
      // clear the proxy's cached bound wrapper (see the install site)
      Reflect.deleteProperty(undoRedoService, 'pushUndoRedo')
      prefersDark.removeEventListener('change', applyUniverDark)
      sortFormulaRefs.dispose()
      dateTextDisposable.dispose()
      filteredCopyDisposable.dispose()
      tsvClipboardDisposable.dispose()
      formulaViewDisposable.dispose()
      formulaTextDisposable.dispose()
      cachedFormulaFallbackDisposable.dispose()
      numberFormatFixDisposable.dispose()
      cellFilenameDisposable.dispose()
      rateFallbackDisposable.dispose()
      excel365Functions.dispose()
      excel365Aggregators.dispose()
      formulaLexerFixDisposable.dispose()
      sheetRenameFixDisposable.dispose()
      selectionWrapGuardDisposable.dispose()
      multiRowAutofitDisposable.dispose()
      cfFormulaFoldDisposable.dispose()
      crossHighlightRef.current?.dispose()
      crossHighlightRef.current = null
      nullResultDisposable.dispose()
      ifsEmptySetDisposable.dispose()
      criteriaCompareCacheDisposable.dispose()
      supportedFunctionProbeDisposable.dispose()
      formulaBarAutosizeDisposable.dispose()
      copyMaterializeDisposable.dispose()
      dataValidationChromeDisposable.dispose()
      ruleDetailDisposable()
      lazyFindDisposable.dispose()
      scrollDisposable.dispose()
      zoomDisposable.dispose()
      editStartDisposable.dispose()
      editEndDisposable.dispose()
      sheetDisposable.dispose()
      editDisposable.dispose()
      journalDisposable.dispose()
      structuralDisposable.dispose()
      selectionDisposable.dispose()
      formatEchoDisposable.dispose()
      clickDisposable.dispose()
      if (visualInstallTimerRef.current) clearTimeout(visualInstallTimerRef.current)
      disposeVisuals(visualDisposablesRef.current)
      visualViewportKeyRef.current = ''
      const lazyState = lazyWorkbookRef.current
      lazyWorkbookRef.current = null
      clearLazyState(lazyState)
      if (lazyState) {
        void window.desktopApi.closeWorkbook(lazyState.file.sessionId)
      }
      runtime.univer.dispose()
      univerRef.current = null
    }
  }, [])

  useEffect(() => {
    crossHighlightRef.current?.setVisible(crossHighlightVisible)
  }, [crossHighlightVisible])

  /// Demo-mode counterpart of queueVisualInstall: charts live in the adapter
  /// snapshot, so every grid rebuild (Apply/undo) and sheet switch re-installs
  /// them from there.
  function queueDemoVisualInstall(runtime: UniverRuntime, sheetId: string): void {
    if (demoVisualInstallTimerRef.current) clearTimeout(demoVisualInstallTimerRef.current)
    demoVisualInstallTimerRef.current = setTimeout(function install() {
      demoVisualInstallTimerRef.current = null
      if (lazyWorkbookRef.current) return
      if (runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId() !== sheetId) return
      if (isVisualDragActive()) {
        demoVisualInstallTimerRef.current = setTimeout(install, 100)
        return
      }
      disposeVisuals(demoVisualDisposablesRef.current)
      const visuals = adapterRef.current
        .getSnapshot()
        .sheets.flatMap((sheet) => sheet.visuals ?? [])
      demoVisualDisposablesRef.current =
        visuals.length === 0
          ? []
          : installWorkbookVisuals(
              runtime,
              { sessionId: 'demo-workbook', visuals },
              sheetId,
              {
                edits: EMPTY_CHART_EDITS,
                onEdit: (editKey, edit) => chartEditRef.current(editKey, edit),
                readVector: (editKey, range) => chartVectorRef.current(editKey, range),
              },
              { onEdit: (visualId, changes) => shapeEditRef.current(visualId, changes) },
            )
    }, 100)
  }

  function queueDemoVisualInstallForActiveSheet(): void {
    const runtime = univerRef.current
    const sheetId = runtime?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    if (runtime && sheetId) queueDemoVisualInstall(runtime, sheetId)
  }

  function handleUndo(): void {
    // Ribbon/MCP commands always mutate Univer. In the blank community
    // workbook they therefore use Univer history too; the legacy in-memory
    // adapter remains only for its own plan-operation demo transactions.
    if (lazyWorkbookRef.current || univerHist.canUndo) {
      void univerRef.current?.univerAPI.undo()
      return
    }
    try {
      const receipt = adapterRef.current.undo()
      // Rebuild instead of patching: undo can remove cells and reverse
      // structural changes, neither of which syncUniver can express.
      loadSnapshotIntoUniver(
        univerRef.current,
        adapterRef.current.getSnapshot(),
        'new-workbook',
        'Untitled',
      )
      queueDemoVisualInstallForActiveSheet()
      setRevision(receipt.revision)
      setMessage(t('appUndoCommitted', { revision: receipt.revision }))
    } catch (error: unknown) {
      setMessage(error instanceof Error ? error.message : t('appUndoFailed'))
    }
  }

  /// QAT Redo: workbook history via Univer, same path as the app menu's ⇧⌘Z
  /// (the demo adapter has no redo, matching the menu's behavior).
  function handleRedo(): void {
    void univerRef.current?.univerAPI.redo()
  }

  function disposePageBreakLayers(sheetId: string): void {
    for (const disposable of pageBreakLayersRef.current.get(sheetId) ?? []) disposable.dispose()
    pageBreakLayersRef.current.delete(sheetId)
  }

  function installPageBreakLayers(sheetId: string): void {
    const runtime = univerRef.current
    const state = lazyWorkbookRef.current
    const worksheet = runtime?.univerAPI.getActiveWorkbook()?.getSheetBySheetId(sheetId)
    if (!runtime || !state || !worksheet) return
    const fileSheet = state.file.sheets.find((sheet) => sheet.id === sheetId)
    const base = (
      fileSheet as
        | (typeof fileSheet & { readonly pageSetup?: PageSetupJournalState })
        | undefined
    )?.pageSetup
    const setup = resolveEffectivePageSetup(
      state.editJournal.pageSetup.get(sheetId) ?? {},
      fileSheet?.printSettings ?? null,
      base
        ? {
            ...(typeof base.printArea === 'string' ? { printArea: base.printArea } : {}),
            ...(typeof base.printTitles === 'string' ? { printTitles: base.printTitles } : {}),
          }
        : null,
      state.editJournal.structuralOps.get(sheetId) ?? [],
    )
    disposePageBreakLayers(sheetId)
    pageBreakIdRef.current += 1
    pageBreakLayersRef.current.set(
      sheetId,
      installPageBreakPreview(
        runtime,
        worksheet,
        setup,
        effectivePageBreaks(state, sheetId),
        { rows: fileSheet?.rowCount ?? 1, columns: fileSheet?.columnCount ?? 1 },
        `page-break-${pageBreakIdRef.current}`,
      ),
    )
  }

  function refreshPageBreakPreview(): void {
    for (const sheetId of pageBreakPreviewSheets) installPageBreakLayers(sheetId)
  }

  function togglePageBreakPreview(): void {
    const sheetId = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    if (!lazyWorkbookRef.current || !sheetId) {
      setMessage(t('appPageSetupNeedsFile'))
      return
    }
    if (pageBreakPreviewSheets.has(sheetId)) {
      disposePageBreakLayers(sheetId)
      setPageBreakPreviewSheets((sheets) => {
        const next = new Set(sheets)
        next.delete(sheetId)
        return next
      })
      setMessage(t('appPageBreakPreviewOff'))
      return
    }
    installPageBreakLayers(sheetId)
    setPageBreakPreviewSheets((sheets) => new Set(sheets).add(sheetId))
    setMessage(t('appPageBreakPreviewOn'))
  }

  /** App-scope refs/state bundle for the extracted ribbon dispatcher (ribbon-actions.ts). */
  function ribbonContext(): RibbonCommandContext {
    return {
      univerRef,
      lazyWorkbookRef,
      traceArrowsRef,
      sparklineDisposablesRef,
      sparklineTimerRef,
      chartEditRef,
      shapeEditRef,
      refreshSelectionFormatRef,
      selectedVisual,
      selectedChart,
      setMessage,
      setChartDialog,
      setSymbolDialogOpen,
      setScreenshotDialogOpen,
      setIconsDialogOpen,
      setEquationDialogOpen,
      openRecommendedCharts: () => {
        void handleRecommendedChartsImpl(visualContext()).then((result) => {
          if (result) setRecommendedCharts(result)
        })
      },
      setPendingEdits,
      visualContext,
      dataToolsContext,
      pivotContext,
      handlePageLayoutCommand: (rest) => {
        handlePageLayoutCommandImpl(pageLayoutContext(), rest)
        refreshPageBreakPreview()
      },
      handleExportPdf: () => handleExportPdfImpl(pageLayoutContext()),
    }
  }

  function applyComment(address: string, change: CommentChange): boolean {
    const runtime = univerRef.current
    const worksheet = runtime?.univerAPI.getActiveWorkbook()?.getActiveSheet()
    if (!runtime || !worksheet) return false
    try {
      changeWorksheetComment(runtime, worksheet, address, change)
      return true
    } catch (error) {
      setMessage(error instanceof Error ? error.message : t('appThreadNoneAtSelection'))
      return false
    }
  }

  function handleRibbonCommand(command: string): void {
    const runtime = univerRef.current
    if (command === 'insert-cell-picture') {
      const state = lazyWorkbookRef.current
      const book = runtime?.univerAPI.getActiveWorkbook()
      const sheet = book?.getActiveSheet(), cell = book?.getActiveRange()
      if (!state || !runtime || !sheet || !cell) { setMessage(t('appPictureNeedsFile')); return }
      const address = formatAddress(cell.getRow(), cell.getColumn())
      const input = document.createElement('input')
      input.type = 'file'
      input.accept = 'image/png,image/jpeg,image/gif'
      input.onchange = async () => {
        const file = input.files?.[0]
        if (!file) return
        try {
          if (file.size > 20_971_520) throw new Error(t('appPictureTooLarge'))
          const picture = await cellPictureFromFile(file.name, await file.arrayBuffer())
          if (lazyWorkbookRef.current === state) setCellPicture(runtime, sheet, address, picture)
        } catch (error) { setMessage(error instanceof Error ? error.message : String(error)) }
      }
      input.click()
      return
    }
    if (command === 'spelling') {
      if (!spellingEnabled()) setMessage(t('appSpellOff'))
      else if (lazyWorkbookRef.current) setReviewPane('spelling')
      return
    }
    if (command === 'note-picture-pane') {
      setReviewPane(open => open === 'pictures' ? null : 'pictures')
      return
    }
    if (command.startsWith('comment-')) {
      const book = runtime?.univerAPI.getActiveWorkbook()
      const sheet = book?.getActiveSheet()
      const cell = book?.getActiveRange()
      if (!sheet || !cell) return
      if (command === 'comment-toggle') setReviewPane(open => open === 'comments' ? null : 'comments')
      else if (command === 'comment-remove') applyComment(formatAddress(cell.getRow(), cell.getColumn()), { kind: 'remove' })
      else {
        setReviewPane('comments')
        if (command === 'comment-next' || command === 'comment-prev') {
          const threads = worksheetThreads(sheet)
          const previous = command === 'comment-prev'
          const row = cell.getRow(), col = cell.getColumn()
          const next = previous
            ? [...threads].reverse().find(note => note.row < row || (note.row === row && note.col < col)) ?? threads.at(-1)
            : threads.find(note => note.row > row || (note.row === row && note.col > col)) ?? threads[0]
          if (next) sheet.getRange(next.row, next.col).activate()
        }
      }
      return
    }
    if (command === 'merge-workbooks') {
      const state = lazyWorkbookRef.current
      if (state && workbookStructureLocked(state)) {
        setMessage(t('appMergeWorkbooksLocked'))
        return
      }
      setMessage(t('appMergeWorkbooksPicking'))
      mergeFileInputRef.current?.click()
      return
    }
    if (command === 'watch-window') {
      setWatchOpen((open) => !open)
      return
    }
    if (command === 'toggle-page-break-preview') {
      togglePageBreakPreview()
      return
    }
    if (command === 'toggle-cross-highlight') {
      const next = !crossHighlightVisible
      setCrossHighlightVisible(next)
      storeCrossHighlightPreference(next)
      return
    }
    if (command === 'calc-mode:auto' || command === 'calc-mode:manual') {
      if (!runtime) return
      const manual = command === 'calc-mode:manual'
      const previous = calcManual
      applyCalculationMode(runtime, manual, (step) =>
        pushWorkbookUndo(runtime, {
          undo() {
            step.undo()
            setCalcManual(previous)
          },
          redo() {
            step.redo()
            setCalcManual(manual)
          },
        }),
      )
      setCalcManual(manual)
      if (!manual) calculateNow(runtime)
      return
    }
    if (command === 'calculate-now' || command === 'calculate-sheet') {
      if (!runtime) return
      if (command === 'calculate-now') calculateNow(runtime)
      else calculateSheet(runtime)
      return
    }
    handleRibbonCommandImpl(ribbonContext(), command)
  }

  function addWatchSelection(): void {
    const workbook = univerRef.current?.univerAPI.getActiveWorkbook()
    const worksheet = workbook?.getActiveSheet()
    const selection = workbook?.getActiveRange()?.getRange()
    if (!worksheet || !selection) return
    setWatchCells((current) => appendWatchSelection(current, worksheet.getSheetId(), selection))
  }

  function resolveWatch(cell: WatchCell): WatchRowValue | null {
    const worksheet = univerRef.current?.univerAPI
      .getActiveWorkbook()
      ?.getSheetBySheetId(cell.sheetId)
    if (!worksheet) return null
    const range = worksheet.getRange(cell.row, cell.column, 1, 1)
    return {
      sheetName: worksheet.getSheetName(),
      value: range.getDisplayValue() ?? '',
      formula: range.getFormula() ?? '',
    }
  }

  function selectionStyle(
    range: NonNullable<ReturnType<ActiveWorkbook['getActiveRange']>>,
  ): IStyleData {
    // Resolves interned style references and merges row/col/sheet styles —
    // raw getCellData().s can be a style-id string with no fields on it.
    return range.getCellStyleData() ?? {}
  }

  function anchorCellValue(): number | string | null {
    try {
      const value = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveRange()?.getValue()
      return typeof value === 'number' || typeof value === 'string' ? value : null
    } catch {
      return null
    }
  }

  refreshSelectionFormatRef.current = () => {
    let range: ReturnType<ActiveWorkbook['getActiveRange']> | undefined
    try {
      range = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveRange()
    } catch {
      // Sheet changes briefly retain the previous sheet's selection. If that
      // row or column is outside the new sheet, Univer rejects the stale
      // range; the next selection event will refresh the ribbon normally.
      return
    }
    if (!range) {
      setSelectionFormat(null)
      setActiveCellA1('')
      return
    }
    setActiveCellA1(`${columnLetter(range.getColumn())}${range.getRow() + 1}`)
    let pattern: string
    try {
      pattern = range.getNumberFormat()
    } catch {
      // A disposing workbook can race the read; keep the last echo.
      return
    }
    const next = toSelectionFormat(selectionStyle(range), pattern, selectionLinkTarget(range))
    setSelectionFormat((previous) => (selectionFormatEquals(previous, next) ? previous : next))
  }

  function selectionLinkTarget(
    range: NonNullable<ReturnType<ActiveWorkbook['getActiveRange']>>,
  ): string | null {
    const state = lazyWorkbookRef.current
    const sheetId = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    if (!state || !sheetId) return null
    const row = range.getRow()
    const column = range.getColumn()
    const journaled = hyperlinkEditAt(state.editJournal, sheetId, row, column)
    if (journaled !== undefined) return journaled
    return state.hyperlinkTargets.get(sheetId)?.get(`${row}:${column}`) ?? null
  }

  function openLazyWorkbook(opened: WorkbookFile): void {
    const selected: WorkbookFile = {
      ...opened,
      visuals: opened.visuals.map((visual) =>
        visual.kind === 'chart' && visual.chart !== undefined
          ? { ...visual, chart: withDefaultBarLabels(visual.chart) }
          : visual,
      ),
    }
    resetCalculationMode(univerRef.current)
    setCalcManual(false)
    const previous = lazyWorkbookRef.current
    if (previous) {
      clearLazyState(previous)
      void window.desktopApi.closeWorkbook(previous.file.sessionId).catch(() => undefined)
    }
    if (demoVisualInstallTimerRef.current) {
      clearTimeout(demoVisualInstallTimerRef.current)
      demoVisualInstallTimerRef.current = null
    }
    disposeVisuals(demoVisualDisposablesRef.current)
    demoVisualDisposablesRef.current = []
    for (const sheetId of pageBreakLayersRef.current.keys()) disposePageBreakLayers(sheetId)
    setPageBreakPreviewSheets(new Set())
    const gridCellCount = selected.sheets.reduce(
      (sum, sheet) => sum + sheet.rowCount * sheet.columnCount,
      0,
    )
    const state: LazyWorkbookState = {
      file: selected,
      generation: Date.now(),
      loadedRanges: new Map(),
      loadingKeys: new Map(),
      retryTimers: new Map(),
      appliedMerges: new Map(),
      appliedRowKeys: new Map(),
      rowColStyleKeys: new Map(),
      hiddenFileRows: new Map(),
      hiddenRowsCoveredThrough: new Map(),
      sheetProtections: new Map(),
      sheetProtectedRanges: new Map(),
      uninstalledDefinedNames: new Set(),
      appliedCfSheets: new Set(),
      appliedFilterSheets: new Set(),
      appliedDvSheets: new Set(),
      hyperlinkTargets: new Map(),
      frozenStripKeys: new Map(),
      filterOrigins: new Map(),
      showFormulaSheets: new Set(
        selected.sheets.filter((sheet) => sheet.showFormulas).map((sheet) => sheet.id),
      ),
      formulaMode: gridCellCount <= FORMULA_MODE_MAX_CELLS,
      editJournal: createEditJournal(selected.sessionId),
      flags: { preloadComplete: false },
      closure: { status: 'idle', pinned: new Map(), ...(gridCellCount > FORMULA_MODE_MAX_CELLS ? {bySheet: new Map()} : {}) },
      formulaText: new Map(),
      cachedFormulaValues: new Map(),
      pivotDefinitions: new Map(),
      outline: new Map(),
      recalc: {
        timer: null,
        generation: 0,
        engineOverBudget: recalcOverBudgetAtOpen(selected.fileBytes, gridCellCount),
        failures: 0,
        formulaCells: new Map(),
        overlay: new Map(),
      },
    }
    // Column outline levels arrive with the sheet metadata; seed them now.
    for (const sheet of selected.sheets) {
      for (const columnWidth of sheet.columnWidths) {
        if (columnWidth.outlineLevel === undefined && !columnWidth.collapsed) continue
        const cols = sheetOutline(state, sheet.id).cols
        const endColumn = Math.min(columnWidth.endColumn, sheet.columnCount - 1)
        for (let column = columnWidth.startColumn; column <= endColumn; column += 1) {
          cols.set(column, {
            level: columnWidth.outlineLevel ?? 0,
            collapsed: columnWidth.collapsed ?? false,
            hidden: columnWidth.hidden,
          })
        }
      }
    }
    lazyWorkbookRef.current = state
    let resolveInitialWorkbookLoad: () => void = () => undefined
    initialWorkbookLoadRef.current = new Promise<void>((resolve) => {
      resolveInitialWorkbookLoad = resolve
    })
    // Save also replaces the native workbook. Fence following Agent commands
    // until the replacement's cells and history are ready, just as file Open does.
    workbookReadyRef.current = initialWorkbookLoadRef.current
    // Pivot definitions load eagerly so refresh (a synchronous apply step)
    // never waits on IPC. Best effort: a failed parse just disables refresh.
    const pivotLoads: Promise<void>[] = []
    for (const sheet of selected.sheets) {
      for (const pivot of sheet.pivotTables) {
        if (pivot.cachePath === null) continue
        pivotLoads.push(
          window.desktopApi
            .readPivotDefinition({
              sessionId: selected.sessionId,
              path: pivot.path,
              cachePath: pivot.cachePath,
            })
            .then((definition) => {
              if (lazyWorkbookRef.current === state) {
                state.pivotDefinitions.set(pivot.path, definition)
              }
            })
            .catch(() => undefined),
        )
      }
    }
    const slicersReady = Promise.all(pivotLoads).then(() => {
      if (lazyWorkbookRef.current !== state) return
      const dates = restoreTimelinePanels(state, selected.timelines ?? [])
      state.editJournal.timelines.baseline = dates
      state.editJournal.timelines.current = dates
      setTimelines(dates)
      const panels = restoreSlicerPanels(state, selected.slicers ?? [])
      state.editJournal.slicers.baseline = panels
      state.editJournal.slicers.current = panels
      setSlicers(panels)
    })
    // Dev-only diagnosis hooks: e2e drivers dump journal state and dispatch
    // Univer commands (drag interactions are hard to synthesize over CDP).
    if (import.meta.env.DEV) {
      ;(window as unknown as Record<string, unknown>).__journal = state.editJournal
      ;(window as unknown as Record<string, unknown>).__univerAPI = univerRef.current?.univerAPI
    }
    setRevision(0)
    setPendingEdits(0)
    // File-bound slicers restore after the new workbook's pivot definitions load.
    setSlicers([])
    setSlicerPicker(null)
    setTimelines([])
    setTimelinePicker(null)
    disposeVisuals(visualDisposablesRef.current)
    loadWorkbookSkeleton(univerRef.current, selected)
    applyWorkbookNotes(univerRef.current, selected)
    applyDefinedNames(univerRef.current, selected, state)
    const runtime = univerRef.current
    if (runtime) {
      void waitForRendererCommit().then(() => {
        if (lazyWorkbookRef.current !== state) {
          resolveInitialWorkbookLoad()
          return
        }
        const workbook = runtime.univerAPI.getActiveWorkbook()
        if (!workbook) {
          resolveInitialWorkbookLoad()
          return
        }
        // Register existing file tables so Univer renders filter dropdowns
        // and banding. This is visual-only (the journal is empty for file
        // tables), so failures are swallowed — the data is still usable.
        const tableInstalls: Promise<unknown>[] = []
        for (const sheet of selected.sheets) {
          if (sheet.tables.length === 0) continue
          const ws = workbook.getSheetBySheetId(sheet.id)
          if (!ws) continue
          for (let index = 0; index < sheet.tables.length; index += 1) {
            const table = sheet.tables[index]!
            // Univer would synthesize header labels over the first data row
            // when a native table explicitly has no header row.
            if (table.headerRowCount === 0) continue
            const tableId = `file-table-${sheet.id}-${index}`
            const tableName = `Table${index + 1}_${sheet.id.slice(0, 6)}`
            try {
              const columnOptions = table.columns?.length
                ? {
                    columns: table.columns.map((name, columnIndex) => ({
                      id: `${tableId}-col-${columnIndex}`,
                      displayName: name,
                    })),
                  }
                : undefined
              const added = ws.addTable(
                tableName,
                table.range,
                tableId,
                columnOptions as never,
              ) as unknown
              // Cell fills already carry the file's exact table style. Mute
              // Univer's default lavender theme after registration.
              tableInstalls.push(
                Promise.resolve(added)
                  .then(() =>
                    (
                      ws as unknown as {
                        addTableTheme(id: string, theme: { name: string }): unknown
                      }
                    ).addTableTheme(tableId, { name: `plain-${tableId}` }),
                  )
                  .catch(() => undefined),
              )
            } catch {
              // Best-effort: skip if Univer rejects (e.g. overlapping ranges)
            }
          }
        }
        // Registration is asynchronous and creates decoration-only history.
        // Wait until it settles before replacing those entries with the user
        // undo/redo suffix captured across a save.
        const historyReady = Promise.allSettled(tableInstalls).then(() => {
          if (lazyWorkbookRef.current !== state) return
          consumePendingUndoCarry(runtime, workbook.getId())
        })
        const worksheet = workbook.getActiveSheet()
        setControlSheetId(worksheet?.getSheetId() ?? null)
        if (!worksheet) {
          resolveInitialWorkbookLoad()
          return
        }
        // apply the opening sheet's formula view (sheetView/@showFormulas)
        applyShowFormulasView(runtime, state, worksheet.getSheetId())
        queueVisualInstall(
          runtime,
          lazyWorkbookRef,
          visualDisposablesRef,
          visualInstallTimerRef,
          worksheet.getSheetId(),
          chartEditRef,
          chartVectorRef,
          shapeEditRef,
        )
        try {
          worksheet.scrollToCell(0, 0)
        } catch {
          // A workbook opened during startup (the shell's queued-open nudge)
          // can land before Univer's Rendered lifecycle registers the scroll
          // render controller, and the facade then throws a redi
          // QuantityCheckError. The fresh view is already at the origin, so
          // skipping the reset is harmless.
        }
        const initialLoads = [loadVisibleRange(runtime, lazyWorkbookRef, worksheet, setMessage)]
        if (state.formulaMode) {
          initialLoads.push(preloadEntireWorkbook(runtime, lazyWorkbookRef, setMessage))
        } else {
          // Deferred so first paint and initial streaming win the sidecar.
          setTimeout(() => {
            void activateFormulaClosure(runtime, lazyWorkbookRef, setMessage)
          }, 1500)
        }
        void Promise.all([...initialLoads, historyReady, slicersReady]).finally(
          resolveInitialWorkbookLoad,
        )
      })
    }
  }

  function trackWorkbookOpen(opened: WorkbookFile): Promise<void> {
    openLazyWorkbook(opened)
    const ready = initialWorkbookLoadRef.current.then(resetWorkbookSpelling)
    workbookReadyRef.current = ready
    return ready
  }

  function openWorkbookInput(
    read: (publish: (preview: WorkbookOpeningPreview) => void) => Promise<WorkbookFile | null>,
    source: 'picker' | 'command',
  ): Promise<void> {
    const id = ++workbookOpenId.current
    setOpeningPreview(null)
    const opening = read(preview => {
      if (id === workbookOpenId.current) setOpeningPreview(preview)
    }).then(async opened => {
      if (id !== workbookOpenId.current) {
        if (opened) await window.desktopApi.closeWorkbook(opened.sessionId)
        throw new Error(t('appOpenCanceled'))
      }
      if (!opened) {
        setMessage(t('appOpenCanceled'))
        return
      }
      setReviewPane(null)
      if (source === 'command') await trackWorkbookOpen(opened)
      else {
        await replaceLiveEditorDocument(() => trackWorkbookOpen(opened))
        if (id === workbookOpenId.current) setMessage(t('appOpened', { name: opened.name }))
      }
    }).finally(() => {
      if (id === workbookOpenId.current) {
        setOpeningPreview(null)
        pendingFileOpenRef.current = null
      }
    })
    pendingFileOpenRef.current = opening
    return opening
  }

  async function handleInspectWorkbook(): Promise<void> {
    if (workbookOpeningRef.current) return
    workbookOpeningRef.current = true
    try {
      if (!window.desktopApi) {
        throw new Error(t('appBridgeUnavailable'))
      }
      await openWorkbookInput(preview => browserHostRef.current!.selectWorkbook(preview), 'picker')
    } catch (error: unknown) {
      setMessage(error instanceof Error ? error.message : t('appOpenFailed'))
    } finally {
      workbookOpeningRef.current = false
    }
  }

  async function handleSave(
    mode: 'save' | 'save-as' | 'recovery',
    quiet = false,
    forceRecovery = false,
  ): Promise<SaveActionResult | undefined> {
    if (mode === 'recovery') return handleSaveImpl(saveContext(), mode, quiet, forceRecovery)
    const saving = handleSaveImpl(saveContext(), mode, quiet, forceRecovery).then(async (result) => {
      await initialWorkbookLoadRef.current
      return result
    })
    // The download can be observable before its native reopen starts.
    workbookReadyRef.current = saving.then(() => undefined)
    return saving
  }
  closeSaveRef.current = async () => {
    const state = lazyWorkbookRef.current
    if (!state || journalSize(state.editJournal) === 0) {
      window.desktopApi?.reportCloseSaveResult?.(true)
      return
    }
    await handleSave('save')
    // handleSave swallows errors into the status bar; a drained journal
    // (fresh state after openLazyWorkbook) is the success signal.
    const after = lazyWorkbookRef.current
    window.desktopApi?.reportCloseSaveResult?.(
      after === null || journalSize(after.editJournal) === 0,
    )
  }
  function sortColumnOptions(): { label: string; colIndex: number }[] {
    const range = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveRange()
    if (!range) return []
    const start = range.getColumn()
    const width = Math.min(range.getWidth(), 26)
    return Array.from({ length: width }, (_, offset) => ({
      label: t('appColumnLabel', { col: columnLabel(start + offset) }),
      colIndex: start + offset,
    }))
  }

  menuActionRef.current = (action) => {
    if (action === 'open') {
      void handleInspectWorkbook()
    } else if (action === 'export-pdf') {
      void handleExportPdfImpl(pageLayoutContext())
    } else if (action === 'undo' || action === 'redo') {
      // Dialog text fields keep native text undo; everywhere else ⌘Z means
      // workbook history.
      const active = document.activeElement
      if (active instanceof HTMLTextAreaElement || active instanceof HTMLInputElement) {
        document.execCommand(action)
      } else if (action === 'undo') {
        void univerRef.current?.univerAPI.undo()
      } else {
        void univerRef.current?.univerAPI.redo()
      }
    } else {
      void handleSave(action)
    }
  }
  handleSaveRef.current = handleSave
  /// Re-renders the floating visuals after a journal mutation (edits and
  /// their undo/redo closures share it).
  function refreshLazyVisuals(state: LazyWorkbookState): void {
    const runtime = univerRef.current
    if (!runtime || lazyWorkbookRef.current !== state) return
    setPendingEdits(journalSize(state.editJournal))
    setVisualEditTick((tick) => tick + 1)
    const sheetId = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    if (sheetId) {
      queueVisualInstall(
        runtime,
        lazyWorkbookRef,
        visualDisposablesRef,
        visualInstallTimerRef,
        sheetId,
        chartEditRef,
        chartVectorRef,
        shapeEditRef,
      )
    }
  }

  function refreshDemoVisuals(): void {
    if (lazyWorkbookRef.current) return
    setVisualEditTick((tick) => tick + 1)
    queueDemoVisualInstallForActiveSheet()
  }

  const chartSyncRef = useRef<{
    timer: ReturnType<typeof setTimeout> | null
    dirty: Map<string, CellBounds>
  }>({ timer: null, dirty: new Map() })

  function queueChartDataSync(sheetId: string, bounds: CellBounds): void {
    queueChartDataSyncImpl(visualSyncContext(), sheetId, bounds)
  }

  chartEditRef.current = (editKey, edit) => applyChartEditImpl(visualSyncContext(), editKey, edit)
  chartVectorRef.current = (editKey, rangeText) =>
    readChartVectorImpl(visualSyncContext(), editKey, rangeText)
  shapeEditRef.current = (visualId, changes) =>
    applyShapeEditImpl(visualSyncContext(), visualId, changes)

  // Ribbon echo of the selected chart; a live lookup so deletion, file
  // switches, and pending type edits reflect without extra bookkeeping.
  const selectedChart = (() => {
    if (!selectedVisual || selectedVisual.kind !== 'chart') return null
    const state = lazyWorkbookRef.current
    const live: WorkbookVisualObject | undefined = state
      ? [...state.file.visuals, ...state.editJournal.visualAdds].find(
          (candidate) => candidate.id === selectedVisual.id,
        )
      : (adapterRef.current.findVisual(selectedVisual.id) ?? undefined)
    if (!live?.chart || (state && state.editJournal.visualEdits.get(live.id)?.remove)) return null
    const pending =
      state && live.chartPath ? state.editJournal.chartEdits.get(live.chartPath) : undefined
    const currentChart = pending ? applyChartStateEdit(live.chart, pending) : live.chart
    const convertible = convertibleType(live.chart)
    const currentType = pending?.chartType ?? convertible
    const isPie =
      currentType !== null
        ? currentType === 'pie' || currentType === 'doughnut'
        : live.chart.chartTypes.some((type) => type.includes('pie') || type.includes('doughnut'))
    return {
      title: pending?.title ?? live.chart.title,
      convertible,
      currentType,
      canEdit: !state || live.chartPath !== undefined || live.id.startsWith('added-'),
      isPie,
      hasAxes: currentType !== null && !isPie,
      // A pending conversion always lands on a labelable family.
      canLabel: pending?.chartType !== undefined || chartSupportsDataLabels(live.chart.chartTypes),
      seriesCount: currentChart.series.length,
      categoryCount: currentChart.series[0]?.categories.length ?? 0,
      series: currentChart.series,
      legend: pending?.legend ?? live.chart.legend,
      axisTitles: { ...live.chart.axisTitles, ...pending?.axisTitles },
      dataLabels: pending?.dataLabels ?? live.chart.dataLabels,
      grouping: pending?.grouping ?? live.chart.grouping,
    }
  })()

  const activePageLayout = (() => {
    const worksheet = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()
    const fileSheet = worksheet
      ? lazyWorkbookRef.current?.file.sheets.find(
          (candidate) => candidate.id === worksheet.getSheetId(),
        )
      : undefined
    const baseState =
      (
        fileSheet as
          | (typeof fileSheet & {
              pageSetup?: PageSetupJournalState
            })
          | undefined
      )?.pageSetup ?? {}
    const journalState = worksheet
      ? (lazyWorkbookRef.current?.editJournal.pageSetup.get(worksheet.getSheetId()) ?? {})
      : {}
    return {
      ...baseState,
      ...journalState,
      showGridlines:
        journalState.showGridlines ??
        baseState.showGridlines ??
        (worksheet ? !worksheet.hasHiddenGridLines() : true),
      pageBreakPreview: worksheet ? pageBreakPreviewSheets.has(worksheet.getSheetId()) : false,
    }
  })()

  // Chart panels resolve their chart live (pending edits applied), so every
  // control reflects the state the next save would write.
  const chartDialogTarget = (() => {
    if (!chartDialog) return null
    const state = lazyWorkbookRef.current
    const live: WorkbookVisualObject | undefined = state
      ? [...state.file.visuals, ...state.editJournal.visualAdds].find(
          (candidate) =>
            candidate.chartPath === chartDialog.editKey || candidate.id === chartDialog.editKey,
        )
      : (adapterRef.current.findVisual(chartDialog.editKey) ?? undefined)
    // A visual pending removal must not keep a live panel producing edits.
    if (!live?.chart || (state && state.editJournal.visualEdits.get(live.id)?.remove)) return null
    const pending =
      state && live.chartPath ? state.editJournal.chartEdits.get(live.chartPath) : undefined
    return {
      visualId: live.id,
      chart: applyChartStateEdit(live.chart, pending),
      supported: chartSupportsSeriesReplace(live.chart.chartTypes),
    }
  })()

  const workbookFile = lazyWorkbookRef.current?.file ?? null
  const reviewSheet = reviewPane ? univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet() : null
  const reviewCell = /^[A-Z]+[1-9][0-9]*$/.test(activeCellA1) ? activeCellA1 : 'A1'
  const cachedSlicers = (workbookFile?.slicers ?? []).flatMap(control =>
    control.olap && control.sheetId === controlSheetId
      ? [<CachedOlapPanel key={workbookFile!.sessionId + control.name} caption={control.caption} cache={control.olap} />] : [])

  return (
    <>
      <ToastHost />
      {reviewPane === 'spelling' && lazyWorkbookRef.current && univerRef.current &&
        <Suspense fallback={null}><SpellingDialog key={lazyWorkbookRef.current.file.sessionId}
          runtime={univerRef.current} state={lazyWorkbookRef.current} close={() => setReviewPane(null)} /></Suspense>}
      {reviewPane === 'comments' && reviewSheet && <ThreadedCommentsPane key={reviewSheet.getSheetId()} sheet={reviewSheet}
        address={reviewCell} apply={applyComment} close={() => setReviewPane(null)} />}
      {reviewPane === 'pictures' && reviewSheet && workbookFile && <NotePicturePane
        sheet={reviewSheet} sessionId={workbookFile.sessionId} address={reviewCell} close={() => setReviewPane(null)}
        apply={async file => {
          const runtime = univerRef.current
          if (!runtime) return
          const picture = file ? await pictureForNote(file.name, await file.arrayBuffer()) : null
          if (lazyWorkbookRef.current?.file.sessionId !== workbookFile.sessionId) throw new Error(t('appWorkbookChangedSincePreview'))
          setNotePicture(runtime, reviewSheet, reviewCell, picture)
        }} />}
      {openingPreview && (
        <dialog ref={openingDialog} className="xlsx-opening-preview" aria-labelledby="xlsx-opening-title"
          onCancel={event => event.preventDefault()}>
          <h2 id="xlsx-opening-title">{t('appOpeningPreview', { name: openingPreview.name })}</h2>
          <table>
            <caption>{openingPreview.sheet}</caption>
            <thead><tr><td />{openingPreview.rows[0]!.values.map((_, col) => <th key={col} scope="col">{columnLabel(col)}</th>)}</tr></thead>
            <tbody>{openingPreview.rows.map(row => <tr key={row.row}>
              <th scope="row">{row.row}</th>{row.values.map((value, col) => <td key={col}>{value}</td>)}
            </tr>)}</tbody>
          </table>
        </dialog>
      )}
      {!blankBackingReady && <div className="xlsx-blank-backing-guard" aria-hidden="true" />}
      <Suspense fallback={null}>
        {chartDialog && chartDialogTarget && chartDialog.kind === 'format' && (
          <ChartFormatPane
            chart={chartDialogTarget.chart}
            element={
              chartElement?.visualId === chartDialogTarget.visualId ? chartElement.element : null
            }
            onEdit={(edit) => chartEditRef.current(chartDialog.editKey, edit)}
            onClose={() => setChartDialog(null)}
          />
        )}
        {chartDialog && chartDialogTarget && chartDialog.kind === 'select-data' && (
          <SelectDataDialog
            chart={chartDialogTarget.chart}
            supported={chartDialogTarget.supported}
            readVector={(range) => chartVectorRef.current(chartDialog.editKey, range)}
            onApply={(edit) => chartEditRef.current(chartDialog.editKey, edit)}
            onClose={() => setChartDialog(null)}
          />
        )}
      </Suspense>
      <ExcelShell
        customTableStyles={workbookFile?.customTableStyles?.map(style => style.name) ?? []}
        onOpen={() => void handleInspectWorkbook()}
        fullscreen={display.mode === 'fullscreen'}
        onToggleFullscreen={() => void toggleLiveEditorFullscreen()}
        pageLayout={activePageLayout}
        calcManual={calcManual}
        crossHighlightVisible={crossHighlightVisible}
        selectionFormat={selectionFormat}
        statusMessage={message || t('appReadyInitial')}
        onUndo={handleUndo}
        canUndo={univerHist.canUndo || (!lazyWorkbookRef.current && adapterRef.current.canUndo)}
        canRedo={univerHist.canRedo}
        onCommand={handleRibbonCommand}
        zoomPercent={zoomPercent}
        canSave={pendingEdits > 0}
        onSave={() => void handleSave('save')}
        canSaveAs={workbookFile !== null}
        onSaveAs={() => void handleSave('save-as')}
        onRedo={handleRedo}
        autoSave={autoSave}
        onAutoSaveChange={setAutoSave}
        selectedChart={selectedChart}
        onGetSortColumns={sortColumnOptions}
        onGetSheetProtection={sheetProtectionEcho}
        onGetWorkbookProtection={() => {
          const state = lazyWorkbookRef.current
          return state ? workbookStructureLocked(state) : null
        }}
        onGetProtectedRanges={() => {
          const state = lazyWorkbookRef.current
          const sheetId = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
          if (!state || !sheetId) return { ranges: [], error: t('appProtectionNeedsFile') }
          const ranges = state.sheetProtectedRanges.get(sheetId)
          if (ranges) return { ranges, error: null }
          if (state.editJournal.sheets.added.has(sheetId)) return { ranges: [], error: null }
          return { ranges: [], error: t('appProtectionNeedsIndexed') }
        }}
        onApplyProtectedRanges={(ranges) => {
          const state = lazyWorkbookRef.current
          const runtime = univerRef.current
          const sheetId = runtime?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
          if (!state || !runtime || !sheetId) return t('appProtectionNeedsFile')
          if (!state.sheetProtectedRanges.has(sheetId) && state.editJournal.sheets.added.has(sheetId)) {
            state.sheetProtectedRanges.set(sheetId, [])
          }
          return applyWorkbookProtectedRanges(runtime, state, sheetId, ranges, setPendingEdits)
        }}
        onGetDefinedNames={definedNameRows}
        onDefinedNameAction={handleDefinedNameAction}
        onGetPivotFields={() => pivotFieldOptionsImpl(pivotContext())}
        onGetSourceRange={() => getSourceRangeImpl(pivotContext())}
        onCreatePivot={(config) => handleCreatePivotImpl(pivotContext(), config)}
        onGetPivotEditSeed={() => pivotEditInitialImpl(pivotContext())}
        onEditPivot={(config) => handleEditPivotApplyImpl(pivotContext(), config)}
        onRefreshPivot={() => handleRefreshPivotImpl(pivotContext())}
        onIsSelectionInPivot={() => isSelectionInPivotImpl(pivotContext())}
        onGetActiveCell={() => activeCellLabelImpl(dataToolsContext())}
        onGetAnchorValue={anchorCellValue}
        activeCellA1={activeCellA1}
        onGoToReference={(ref) => goToReferenceImpl(dataToolsContext(), ref)}
        onListDefinedNames={() => listDefinedNamesImpl(dataToolsContext())}
        onApplyFormula={(formula) => handleApplyFormulaImpl(dataToolsContext(), formula)}
        onCreateSubtotal={(config) => handleCreateSubtotalImpl(dataToolsContext(), config)}
        onCreateConsolidate={(config) => handleCreateConsolidateImpl(dataToolsContext(), config)}
        onGetTableDesign={() => selectedFileTableDesign(dataToolsContext())}
        onSetTableDesign={(sheet, table, edit) => setWorkbookTableDesign(dataToolsContext(), sheet, table, edit)}
        onDataTable={input => {
          const runtime = univerRef.current
          if (!runtime) return Promise.reject(new Error(t('appWorkbookNotReady')))
          return applyDataTable(runtime, input)
        }}
        onGoalSeek={(setCell, toValue, byCell) => {
          const runtime = univerRef.current
          if (!runtime) return Promise.reject(new Error(t('appWorkbookNotReady')))
          return solveGoalSeek(runtime, { setCell, toValue, byCell })
        }}
        onGetConsolidateDefault={() => consolidateDefaultReferenceImpl(dataToolsContext())}
        onApplyHeaderFooter={(result) => handleApplyHeaderFooterImpl(pageLayoutContext(), result)}
      />
      <input
        ref={fileInputRef}
        className="visually-hidden-file"
        type="file"
        accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        onChange={(event) => {
          const file = event.currentTarget.files?.[0] ?? null
          const pending = pendingFilePickerRef.current
          pendingFilePickerRef.current = null
          if (pending) {
            pending(file)
          } else if (file) {
            const opening = openWorkbookInput(async preview =>
              browserHostRef.current!.openBuffer(await file.arrayBuffer(), file.name, null, preview), 'picker')
            void opening.catch((error) =>
              setMessage(error instanceof Error ? error.message : t('appOpenFailed')),
            )
          }
          event.currentTarget.value = ''
        }}
      />
      <input
        ref={mergeFileInputRef}
        className="visually-hidden-file"
        type="file"
        multiple
        accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        onChange={(event) => {
          const files = [...(event.currentTarget.files ?? [])]
          event.currentTarget.value = ''
          if (files.length === 0) {
            setMessage(t('appOpenCanceled'))
            return
          }
          const runtime = univerRef.current
          const host = browserHostRef.current
          if (!runtime || !host) return
          void mergeWorkbookFilesIntoCurrent(
            { runtime, host, lazyWorkbookRef, setMessage },
            files,
          ).catch((error) =>
            setMessage(error instanceof Error ? error.message : t('appMergeWorkbooksFailed')),
          )
        }}
      />
      <Suspense fallback={null}>
        {advancedFilterColumns !== null && (
          <AdvancedFilterDialog
            columns={advancedFilterColumns}
            onApply={(criteria) => handleApplyAdvancedFilterImpl(dataToolsContext(), criteria)}
            onClose={() => setAdvancedFilterColumns(null)}
          />
        )}
        {symbolDialogOpen && (
          <SymbolDialog
            onInsert={(char) => handleInsertSymbolImpl(dataToolsContext(), char)}
            onClose={() => setSymbolDialogOpen(false)}
          />
        )}
        {screenshotDialogOpen && (
          <ScreenshotDialog
            onInsert={(dataUrl, width, height) =>
              handleInsertScreenshot(visualContext(), dataUrl, width, height)
            }
            onClose={() => setScreenshotDialogOpen(false)}
          />
        )}
        {iconsDialogOpen && (
          <IconsDialog
            onInsert={(dataUrl, size, name) =>
              handleInsertIconImpl(visualContext(), dataUrl, size, name)
            }
            onClose={() => setIconsDialogOpen(false)}
          />
        )}
        {equationDialogOpen && (
          <EquationDialog
            onInsert={(dataUrl, width, height) =>
              handleInsertEquationImpl(visualContext(), dataUrl, width, height)
            }
            onClose={() => setEquationDialogOpen(false)}
          />
        )}
        {recommendedCharts !== null && (
          <RecommendedChartsDialog
            recommendations={recommendedCharts}
            onPick={(kind) => void handleInsertChartImpl(visualContext(), kind)}
            onClose={() => setRecommendedCharts(null)}
          />
        )}
      </Suspense>
      {slicerPicker !== null && (
        <SlicerFieldPicker
          fields={slicerPicker.fields}
          onPick={(field) => handleCreateSlicerImpl(pivotContext(), field)}
          onClose={() => setSlicerPicker(null)}
        />
      )}
      {timelinePicker !== null && (
        <TimelineFieldPicker
          fields={timelinePicker.fields}
          onPick={(field) => handleCreateTimelineImpl(pivotContext(), field)}
          onClose={() => setTimelinePicker(null)}
        />
      )}
      {(slicers.length > 0 || timelines.length > 0 || cachedSlicers.length > 0) && (
        <div className="slicer-stack">
          <SlicerPanels
            connections={reportConnections}
            slicers={slicers}
            onToggle={(slicerId, member) => handleSlicerToggleImpl(pivotContext(), slicerId, member)}
            onSelectAll={(slicerId) => handleSlicerSelectAllImpl(pivotContext(), slicerId)}
            onRemove={(slicerId) => handleRemoveSlicerImpl(pivotContext(), slicerId)}
          />
          <TimelinePanels
            connections={reportConnections}
            timelines={timelines}
            onChange={(timelineId, range, level) => handleTimelineRangeImpl(pivotContext(), timelineId, range, level)}
            onRemove={(timelineId) => handleRemoveTimelineImpl(pivotContext(), timelineId)}
          />
          {cachedSlicers}
        </div>
      )}
      {watchOpen && (
        <WatchWindowPanel
          watches={watchCells}
          onResolve={resolveWatch}
          onAddSelection={addWatchSelection}
          onRemove={(key) => setWatchCells((current) => removeWatch(current, key))}
          onClose={() => setWatchOpen(false)}
        />
      )}
    </>
  )

  function definedNameRows(): {
    names: DefinedNameRow[]
    sheets: { id: string; name: string }[]
    activeSheetId: string | null
  } {
    const workbook = univerRef.current?.univerAPI.getActiveWorkbook()
    const sheets =
      workbook?.getSheets().map((sheet) => ({
        id: sheet.getSheetId(),
        name: sheet.getSheetName(),
      })) ?? []
    const sheetNames = new Map(sheets.map((sheet) => [sheet.id, sheet.name]))
    const names = univerDefinedNames(univerRef.current).map((defined) => {
      const localSheetId = defined.getLocalSheetId()
      const scoped = localSheetId !== undefined && localSheetId !== 'AllDefaultWorkbook'
      return {
        name: defined.getName(),
        ref: defined.getFormulaOrRefString(),
        scopeSheetId: scoped ? localSheetId : null,
        scopeLabel: scoped ? (sheetNames.get(localSheetId) ?? localSheetId) : t('appScopeWorkbook'),
      }
    })
    return { names, sheets, activeSheetId: workbook?.getActiveSheet()?.getSheetId() ?? null }
  }

  function handleDefinedNameAction(action: DefinedNameAction): string | null {
    const runtime = univerRef.current
    const workbook = runtime?.univerAPI.getActiveWorkbook()
    if (!runtime || !workbook || !lazyWorkbookRef.current) {
      return t('appNamesNeedFile')
    }
    try {
      applyWorkbookDefinedNameAction(runtime, action)
    } catch (error: unknown) {
      return error instanceof Error ? error.message : t('appNameApplyFailed')
    }
    setMessage(t('appNamesUpdated'))
    return null
  }

  /// Effective protection of the active sheet: journal override, else file
  /// state; null while unknown (still indexing) or in the demo workbook.
  function sheetProtectionEcho(): boolean | null {
    const state = lazyWorkbookRef.current
    const sheetId = univerRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    if (!state || !sheetId) return null
    const journaled = state.editJournal.sheetProtection.get(sheetId)
    if (journaled !== undefined) return journaled
    const file = state.sheetProtections.get(sheetId)
    if (file) return file.protected
    return state.editJournal.sheets.added.has(sheetId) ? false : null
  }
}
