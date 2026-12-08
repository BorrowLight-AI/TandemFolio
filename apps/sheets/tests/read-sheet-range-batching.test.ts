import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

import { readSheetRangeMapped } from '../src/renderer/univer-sync'
import type { LazyWorkbookState } from '../src/renderer/univer-state'

type RangeCall = { sessionId: string; sheetId: string; range: Record<string, number> }

const readWorkbookRange = vi.fn(async (call: RangeCall) => ({
  cells: [],
  rows: [],
  merges: [],
  hyperlinks: [],
  conditionalRules: [],
  dataValidations: [],
  indexedThroughRow: call.range.endRow,
}))

function state(): LazyWorkbookState {
  return {
    file: { sessionId: 'session-1', sheets: [] },
    generation: 1,
    loadedRanges: new Map(),
    loadingKeys: new Map(),
    retryTimers: new Map(),
    appliedMerges: new Map(),
    appliedRowKeys: new Map(),
    sheetProtections: new Map(),
    sheetPageBreaks: new Map(),
    sheetProtectedRanges: new Map(),
    uninstalledDefinedNames: new Set(),
    appliedCfSheets: new Set(),
    appliedFilterSheets: new Set(),
    appliedDvSheets: new Set(),
    decorationsPendingSheets: new Set(),
    hyperlinkTargets: new Map(),
    frozenStripKeys: new Map(),
    filterOrigins: new Map(),
    showFormulaSheets: new Set(),
    formulaMode: false,
    editJournal: { cells: new Map(), structuralOps: new Map() },
    flags: { preloadComplete: false },
    closure: { status: 'idle', pinned: new Map() },
    formulaText: new Map(),
    cachedFormulaValues: new Map(),
    pivotDefinitions: new Map(),
    outline: new Map(),
    recalc: {
      timer: null,
      generation: 0,
      failures: 0,
      formulaCells: new Map(),
      overlay: new Map(),
    },
  } as unknown as LazyWorkbookState
}

const sheetMeta = {
  id: 's1',
  name: 'Sheet1',
  rowCount: 100_000,
  columnCount: 200,
} as unknown as LazyWorkbookState['file']['sheets'][number]

describe('streamed worksheet reads', () => {
  beforeEach(() => {
    readWorkbookRange.mockClear()
    vi.stubGlobal('window', { desktopApi: { readWorkbookRange } })
  })

  afterEach(() => {
    vi.unstubAllGlobals()
  })

  it('shows a localized row count when the first sheet arrives before the interface catalog', async () => {
    vi.unstubAllGlobals()
    vi.resetModules()
    const { loadVisibleRange } = await import('../src/renderer/univer-sync')
    const initial = state()
    const current = {
      ...initial,
      file: {
        ...initial.file,
        name: 'Budget.xlsx',
        sheets: [{ ...sheetMeta, rowCount: 3, tables: [] }],
      },
    }
    const worksheet = { getSheetId: () => 's1', getVisibleRange: () => null }
    const runtime = {
      univerAPI: { getActiveWorkbook: () => ({ getActiveSheet: () => worksheet }) },
    }
    vi.stubGlobal('window', {
      desktopApi: {
        readWorkbookRange: async () => ({
          cells: [],
          rows: [],
          merges: [],
          hyperlinks: [],
          conditionalRules: [],
          dataValidations: [],
          indexedThroughRow: null,
          indexingComplete: true,
          protectedRanges: [],
        }),
      },
    })
    const message = vi.fn()
    await loadVisibleRange(runtime as never, { current }, worksheet as never, message)
    expect(message).toHaveBeenLastCalledWith('正在流式加载 Budget.xlsx：3 行可用。')
  })

  it('splits a range that would exceed the sidecar cell budget', async () => {
    // 200 columns x 300 rows = 60,000 cells; batches of floor(18_000/200)=90 rows.
    const result = await readSheetRangeMapped(
      state(),
      's1',
      { startRow: 0, endRow: 299, startColumn: 0, endColumn: 199 },
      sheetMeta,
    )
    expect(readWorkbookRange).toHaveBeenCalledTimes(4)
    const calls = readWorkbookRange.mock.calls.map(([call]) => call.range)
    expect(calls[0]).toMatchObject({ startRow: 0, endRow: 89 })
    expect(calls[1]).toMatchObject({ startRow: 90, endRow: 179 })
    expect(calls[2]).toMatchObject({ startRow: 180, endRow: 269 })
    expect(calls[3]).toMatchObject({ startRow: 270, endRow: 299 })
    expect(result?.fileEndRow).toBe(299)
    expect(result?.indexedThroughScreen).toBe(299)
  })

  it('stops early when indexing lags behind a batch', async () => {
    readWorkbookRange.mockImplementationOnce(async () => ({
      cells: [],
      rows: [],
      merges: [],
      hyperlinks: [],
      conditionalRules: [],
      dataValidations: [],
      // Indexing only reached row 20 of the requested 0..89 — later batches
      // cannot have data yet, so the read must not continue past this one.
      indexedThroughRow: 20,
    }))
    const result = await readSheetRangeMapped(
      state(),
      's1',
      { startRow: 0, endRow: 299, startColumn: 0, endColumn: 199 },
      sheetMeta,
    )
    expect(readWorkbookRange).toHaveBeenCalledTimes(1)
    expect(result?.indexedThroughScreen).toBe(20)
  })

  it('keeps small ranges on a single request', async () => {
    const result = await readSheetRangeMapped(
      state(),
      's1',
      { startRow: 5, endRow: 20, startColumn: 0, endColumn: 9 },
      sheetMeta,
    )
    expect(readWorkbookRange).toHaveBeenCalledTimes(1)
    expect(readWorkbookRange.mock.calls[0]?.[0]?.range).toMatchObject({
      startRow: 5,
      endRow: 20,
      startColumn: 0,
      endColumn: 9,
    })
    expect(result?.indexedThroughScreen).toBe(20)
  })
})
