/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
/**
 * Shared Univer runtime types and lazy-workbook streaming state.
 *
 * Used by both the App component (App.tsx) and the module-level sync
 * helpers (univer-sync.ts).
 */
import { BorderType, type IRange } from '@univerjs/core'
import { SheetInterceptorService } from '@univerjs/sheets'

import type { WorkbookFile, WorkbookPivotDefinition } from '../shared/desktop-api'
import type { createUniver } from './create-univer'
import type { EditJournal } from './edit-journal'

export type UniverRuntime = ReturnType<typeof createUniver>
export type ActiveWorkbook = NonNullable<
  ReturnType<UniverRuntime['univerAPI']['getActiveWorkbook']>
>
export type UniverWorksheet = NonNullable<ReturnType<ActiveWorkbook['getActiveSheet']>>

export interface LazyWorkbookState {
  readonly file: WorkbookFile
  readonly generation: number
  readonly loadedRanges: Map<string, IRange>
  readonly loadingKeys: Map<string, string>
  readonly retryTimers: Map<string, ReturnType<typeof setTimeout>>
  readonly appliedMerges: Map<string, Set<string>>
  readonly appliedRowKeys: Map<string, Set<string>>
  /// Union of row/column default style keys per sheet. Explicit cell xfs
  /// block these keys from bleeding through Univer's composed styles.
  readonly rowColStyleKeys: Map<string, Set<string>>
  /// File rows proven hidden by streamed reads, plus the last contiguous row
  /// whose visibility is known. Filtered table stripes use visible order.
  readonly hiddenFileRows: Map<string, Set<number>>
  readonly hiddenRowsCoveredThrough: Map<string, number>
  readonly appliedCfSheets: Set<string>
  readonly appliedFilterSheets: Set<string>
  readonly appliedDvSheets: Set<string>
  /// File-side worksheet protection, known once a sheet finishes indexing.
  readonly sheetProtections: Map<string, { protected: boolean; hasPassword: boolean }>
  readonly sheetProtectedRanges: Map<
    string,
    Array<{ name: string; sqref: string; hasPassword: boolean }>
  >
  /// Defined names the Univer engine rejected at install — preserved verbatim
  /// by the declarative defined-names save.
  readonly uninstalledDefinedNames: Set<string>
  readonly hyperlinkTargets: Map<string, Map<string, string>>
  readonly frozenStripKeys: Map<string, string>
  /// Source and original range of the mounted sheet or table filter.
  readonly filterOrigins: Map<string, { origin: 'worksheet' | 'table'; range: IRange }>
  /// Sheets whose view shows formulas instead of values
  /// (sheetView/@showFormulas): seeded from the file, flipped by the
  /// Formulas-tab toggle, applied
  /// to the global raw-formula render key on sheet activation.
  readonly showFormulaSheets: Set<string>
  /// Small workbooks are fully loaded with formulas handed to Univer's engine
  /// for live recalculation; large ones stream cached values only.
  readonly formulaMode: boolean
  readonly editJournal: EditJournal
  readonly flags: { preloadComplete: boolean }
  /// Closure mode: on streamed workbooks whose formula dependency closure is
  /// small, the closure cells are installed once and pinned (re-applied after
  /// viewport eviction) so the engine recalculates them live.
  readonly closure: {
    status: 'idle' | 'pending' | 'active' | 'unavailable'
    bySheet?: Map<string, 'idle' | 'pending' | 'active' | 'unavailable'>
    readonly pinned: Map<string, Map<string, PinnedClosureCell>>
  }
  /// Formula text per sheet ('row:col', file coordinates) harvested from
  /// readWorkbookFormulas, so the formula bar can show formulas even when the
  /// closure gave up and the engine never sees them. Display-only.
  readonly formulaText: Map<string, Map<string, string>>
  /// Original cached results for formula cells, used only when the local
  /// engine cannot evaluate a valid Excel formula.
  readonly cachedFormulaValues: Map<string, Map<string, string | number | boolean>>
  /// Parsed pivot definitions keyed by part path, loaded eagerly at open so
  /// pivot refresh stays synchronous.
  readonly pivotDefinitions: Map<string, WorkbookPivotDefinition>
  /// Known row/column outline levels per sheet (file reads + this session's
  /// group edits). Rows outside loaded ranges default to level 0.
  readonly outline: Map<
    string,
    {
      readonly rows: Map<number, { level: number; collapsed: boolean; hidden?: boolean }>
      readonly cols: Map<number, { level: number; collapsed: boolean; hidden?: boolean }>
    }
  >
  /// IronCalc fallback when closure mode is unavailable: file formula-cell
  /// keys per sheet, engine values overlaid on viewport patches, and a
  /// session kill switch after the engine rejects the workbook repeatedly.
  readonly recalc: {
    timer: ReturnType<typeof setTimeout> | null
    generation: number
    /// True when opening or indexing proves this workbook is too large for
    /// the in-process formula fallback. The streamed renderer remains usable.
    engineOverBudget: boolean
    /// consecutive engine failures; a success resets it
    failures: number
    readonly formulaCells: Map<string, ReadonlySet<number>>
    readonly overlay: Map<string, Map<string, PinnedClosureCell>>
  }
}

export interface PinnedClosureCell {
  readonly f?: string
  readonly v?: string | number | boolean | null
}

/// Budget for closure mode: formula cells plus every precedent they read.
export { MAX_LIVE_FORMULA_CELLS as CLOSURE_MAX_CELLS } from '../shared/desktop-api'

/// Streaming re-installs viewport cells through the same mutation user edits
/// produce; this flag keeps programmatic patches out of the edit journal AND
/// out of the undo stack (App.tsx wraps the Univer undo service's
/// pushUndoRedo to drop entries while it is active) — otherwise a freshly
/// opened workbook already "has undo", and undoing would strip loaded file
/// content/layout instead of user edits.
/// Shared mutable state between App.tsx and univer-sync.ts.
export const journalSuppression = { active: false }

export const loadAutoHeightSuppression = { active: false }

let autoHeightGateInstalled = false

export function installLoadAutoHeightGate(): void {
  if (autoHeightGateInstalled) return
  autoHeightGateInstalled = true
  type AutoHeightMutations = {
    preUndos: unknown[]
    undos: unknown[]
    preRedos: unknown[]
    redos: unknown[]
  }
  const prototype = SheetInterceptorService.prototype as unknown as {
    generateMutationsOfAutoHeight(context: unknown): AutoHeightMutations
  }
  const original = prototype.generateMutationsOfAutoHeight
  prototype.generateMutationsOfAutoHeight = function (this: unknown, context: unknown) {
    if (loadAutoHeightSuppression.active) {
      return { preUndos: [], undos: [], preRedos: [], redos: [] }
    }
    return original.call(this, context)
  }
}

export const BORDER_COMMAND_TYPES: Record<string, BorderType> = {
  all: BorderType.ALL,
  outer: BorderType.OUTSIDE,
  'thick-outer': BorderType.OUTSIDE,
  top: BorderType.TOP,
  bottom: BorderType.BOTTOM,
  left: BorderType.LEFT,
  right: BorderType.RIGHT,
  none: BorderType.NONE,
}
