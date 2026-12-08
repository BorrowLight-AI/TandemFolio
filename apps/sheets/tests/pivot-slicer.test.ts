// Modified by TandemFolio contributors: browser-host PivotChart and slicer integration.
import { ICommandService } from '@univerjs/core'
import { describe, expect, it } from 'vitest'
import { createEditJournal, toSaveSlicers, toSaveTimelines } from '../src/renderer/edit-journal'
import {
  handleCreateSlicer,
  handleRemoveSlicer,
  handleSlicerSelectAll,
  handleSlicerToggle,
  setPivotMemberFilter,
  setPivotSlicer,
  setPivotTimeline,
  handleCreateTimeline,
  restoreSlicerPanels,
  restoreTimelinePanels,
  handleTimelineRange,
  handleRemoveTimeline,
  type PivotActionContext,
} from '../src/renderer/pivot-actions'
import type { TimelineUiState } from '../src/renderer/TimelinePanel'
import type { SlicerUiState } from '../src/renderer/SlicerPanel'

import { applyPivotSlicer, PivotRefreshError, recomputePivotData } from '../src/domain/pivot-engine'
import { parsePivotDefinition } from '../src/gateway/xlsx-pivot'

/// Minimal definition: single row field (Region: East/West/South) + Sum of Sales (same as the
/// pivot-filters tests but without <filters>): the slicer drives hidden items directly.
const PIVOT_XML = '<pivotTableDefinition name="PivotTable1" cacheId="1">'
  + '<location ref="E1:F5" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>'
  + '<pivotFields count="2">'
  + '<pivotField axis="axisRow" showAll="0"><items count="4">'
  + '<item x="0"/><item x="1"/><item x="2"/><item t="default"/></items></pivotField>'
  + '<pivotField dataField="1" showAll="0"/>'
  + '</pivotFields>'
  + '<rowFields count="1"><field x="0"/></rowFields>'
  + '<rowItems count="4"><i><x/></i><i><x v="1"/></i><i><x v="2"/></i>'
  + '<i t="grand"><x/></i></rowItems>'
  + '<colItems count="1"><i/></colItems>'
  + '<dataFields count="1"><dataField name="Sum of Sales" fld="1"/></dataFields>'
  + '</pivotTableDefinition>'

const PIVOT_WITHOUT_SOUTH = PIVOT_XML.replace('<item x="2"/>', '').replace('items count="4"', 'items count="3"')
  .replace('<i><x v="2"/></i>', '').replace('rowItems count="4"', 'rowItems count="3"')
  .replace('E1:F5', 'E1:F4')

const CACHE_XML = '<pivotCacheDefinition>'
  + '<cacheSource type="worksheet"><worksheetSource ref="A1:B7" sheet="Data"/></cacheSource>'
  + '<cacheFields count="2">'
  + '<cacheField name="Region"><sharedItems count="3">'
  + '<s v="East"/><s v="West"/><s v="South"/></sharedItems></cacheField>'
  + '<cacheField name="Sales"><sharedItems containsString="0" containsNumber="1"/></cacheField>'
  + '</cacheFields>'
  + '</pivotCacheDefinition>'

const SOURCE = [
  ['Region', 'Sales'],
  ['East', 50],
  ['West', 30],
  ['South', 10],
]

describe('pivot slicer selection', () => {
  it('hides unselected members and drops their rows from layout and totals', () => {
    const definition = parsePivotDefinition(PIVOT_XML, CACHE_XML)
    const sliced = applyPivotSlicer(definition, SOURCE, 0, [0])
    // West/South are unselected and become hidden items; the layout keeps only East + grand total.
    expect(sliced.fieldItems[0]!.map((item) => item.hidden)).toEqual([false, true, true])
    expect(sliced.rowLines.map((line) => line.t)).toEqual(['data', 'grand'])
    const result = recomputePivotData(sliced, SOURCE)
    expect(result.data).toEqual([[50], [50]])
  })

  it('supports multi-select: every selected member stays, totals follow', () => {
    const definition = parsePivotDefinition(PIVOT_XML, CACHE_XML)
    const sliced = applyPivotSlicer(definition, SOURCE, 0, [1, 2])
    expect(sliced.fieldItems[0]!.map((item) => item.hidden)).toEqual([true, false, false])
    const result = recomputePivotData(sliced, SOURCE)
    // West=30, South=10, grand total 40 (East is excluded from all aggregates).
    expect(result.data).toEqual([[30], [10], [40]])
  })

  it('clearing the slicer (null selection) restores every member and the full layout', () => {
    const definition = parsePivotDefinition(PIVOT_XML, CACHE_XML)
    const sliced = applyPivotSlicer(definition, SOURCE, 0, [0])
    const restored = applyPivotSlicer(sliced, SOURCE, 0, null)
    expect(restored.fieldItems[0]!.map((item) => item.hidden)).toEqual([false, false, false])
    expect(restored.rowLines.map((line) => line.t)).toEqual(['data', 'data', 'data', 'grand'])
    const result = recomputePivotData(restored, SOURCE)
    expect(result.data).toEqual([[50], [30], [10], [90]])
  })

  it('is a no-op (same object) when the selection already matches visibility', () => {
    const definition = parsePivotDefinition(PIVOT_XML, CACHE_XML)
    expect(applyPivotSlicer(definition, SOURCE, 0, [0, 1, 2])).toBe(definition)
    expect(applyPivotSlicer(definition, SOURCE, 0, null)).toBe(definition)
  })

  it('rejects non-axis fields and unknown members (fail-closed)', () => {
    const definition = parsePivotDefinition(PIVOT_XML, CACHE_XML)
    // Field 1 (Sales) is a value field; it sits on no row/column/report-filter axis.
    expect(() => applyPivotSlicer(definition, SOURCE, 1, [0]))
      .toThrow(PivotRefreshError)
    expect(() => applyPivotSlicer(definition, SOURCE, 0, [99]))
      .toThrow(PivotRefreshError)
  })
})

function mountedPivot(cache = CACHE_XML, source = SOURCE, date1904 = false) {
  const pivotId = 'xl/pivotTables/pivotTable1.xml'
  const cachePath = 'xl/pivotCache/pivotCacheDefinition1.xml'
  const definition = parsePivotDefinition(PIVOT_XML, cache)
  const pivot = { path: pivotId, cachePath, outputRef: definition.outputRef }
  const editJournal = createEditJournal()
  const state = {
    editJournal,
    formulaMode: true,
    flags: { preloadComplete: true },
    file: { date1904, sheets: [{ id: 'sheet1', pivotTables: [pivot], pivotRanges: [] }] },
    pivotDefinitions: new Map([[pivotId, definition]]),
  }
  type Mutation = { params: { token: number; direction: 'undo' | 'redo' } }
  const history: { undoMutations: Mutation[]; redoMutations: Mutation[] }[] = []
  let handler: (accessor: unknown, params: Mutation['params']) => boolean
  let failAt = 0
  let writes = 0
  const worksheet = {
    getSheetName: () => 'Data',
    getRange: () => ({
      getNumberFormats: () => [],
      getFormulas: () => [],
      getValues: () => [],
      getCellDataGrid: () => [[{ v: 'Region' }]],
      getRawValues: () => source,
      setValues: () => {
        expect(ctx.slicerUndo.current).toBe(true)
        if (++writes === failAt) throw new Error('The destination rejected the write.')
      },
    }),
  }
  const runtime = {
    univerAPI: {
      getActiveWorkbook: () => ({
        getId: () => 'wb',
        getSheetBySheetId: () => worksheet,
        getSheets: () => [worksheet],
      }),
    },
    univer: {
      __getInjector: () => ({
        get: (token: unknown) =>
          token === ICommandService
            ? {
                registerCommand: (command: { handler: typeof handler }) => {
                  handler = command.handler
                },
              }
            : { pushUndoRedo: (item: (typeof history)[number]) => history.push(item) },
      }),
    },
  }
  let rendered: readonly SlicerUiState[] = []
  let dates: readonly TimelineUiState[] = []
  const ctx = {
    univerRef: { current: runtime },
    lazyWorkbookRef: { current: state },
    slicerUndo: { current: false },
    get slicers() {
      return editJournal.slicers.current
    },
    get timelines() {
      return editJournal.timelines.current
    },
    timelinePicker: { sheetId: 'sheet1', pivotPath: pivotId, fields: [{ field: 0, name: 'Date' }] },
    setTimelines: (update: (cur: typeof dates) => typeof dates) => {
      dates = update(dates)
    },
    slicerPicker: {
      sheetId: 'sheet1',
      pivotPath: pivotId,
      fields: [{ field: 0, name: 'Region' }],
    },
    setSlicers: (update: (cur: typeof rendered) => typeof rendered) => {
      rendered = update(rendered)
    },
    setPendingEdits: () => {},
    setMessage: () => {},
  } as unknown as PivotActionContext
  return {
    ctx,
    pivotId,
    cachePath,
    failNextGroupAt(write: number) { failAt = writes + write },
    addReport(number: number, xml: string, boundCache = cachePath, cacheDefinition = cache) {
      const path = `xl/pivotTables/pivotTable${number}.xml`
      const parsed = parsePivotDefinition(xml, cacheDefinition)
      state.file.sheets.push({ id: 'sheet' + number, pivotTables: [{ path, cachePath: boundCache, outputRef: parsed.outputRef }], pivotRanges: [] })
      state.pivotDefinitions.set(path, parsed)
      return path
    },
    editJournal,
    history,
    get rendered() {
      return rendered
    },
    get dates() {
      return dates
    },
    undo: (i: number) => handler!(null, history[i]!.undoMutations[0]!.params),
    redo: (i: number) => handler!(null, history[i]!.redoMutations[0]!.params),
  }
}

describe('mounted PivotTable slicer actions', () => {
  it('clears each connected report even when one lists fewer members of the shared cache', () => {
    const mounted = mountedPivot()
    const { ctx, pivotId } = mounted
    const second = mounted.addReport(2, PIVOT_WITHOUT_SOUTH)
    setPivotSlicer(ctx, { pivotId, field: 'Region', enabled: true, connectedPivotIds: [pivotId, second] })
    setPivotMemberFilter(ctx, { pivotId: second, field: 'Region', selectedValues: ['West'] })
    handleSlicerSelectAll(ctx, mounted.rendered[0]!.id)
    const visible = (id: string) => ctx.lazyWorkbookRef.current!.pivotDefinitions.get(id)!.fieldItems[0]!
      .filter(item => !item.hidden).map(item => item.x)
    expect(visible(pivotId)).toEqual([0, 1, 2])
    expect(visible(second)).toEqual([0, 1])
    mounted.undo(2)
    expect(visible(second)).toEqual([1])
    mounted.redo(2)
    setPivotSlicer(ctx, { pivotId, field: 'Region', enabled: true, connectedPivotIds: [second] })
    setPivotSlicer(ctx, { pivotId: second, field: 'Region', enabled: true, connectedPivotIds: [pivotId] })
    expect(visible(pivotId)).toEqual([0, 1, 2])
  })

  it('preserves the current control if its new report cannot represent the selected members', () => {
    const mounted = mountedPivot()
    const { ctx, pivotId } = mounted
    const second = mounted.addReport(2, PIVOT_WITHOUT_SOUTH)
    const control = { pivotId, field: 'Region', enabled: true }
    setPivotSlicer(ctx, control)
    setPivotMemberFilter(ctx, { pivotId, field: 'Region', selectedValues: ['East', 'South'] })
    expect(() => setPivotSlicer(ctx, { ...control, connectedPivotIds: [second] })).toThrow(/selected members/)
    expect(mounted.rendered[0]).toMatchObject({ pivotPath: pivotId, selected: [0, 2] })
    expect(mounted.history).toHaveLength(2)
  })

  it('rolls back the first worksheet when the second worksheet rejects a shared filter write', () => {
    const mounted = mountedPivot()
    const { ctx, pivotId, editJournal } = mounted
    const second = mounted.addReport(2, PIVOT_XML)
    setPivotSlicer(ctx, { pivotId, field: 'Region', enabled: true, connectedPivotIds: [pivotId, second] })
    mounted.failNextGroupAt(2)
    expect(() => setPivotMemberFilter(ctx, { pivotId, field: 'Region', selectedValues: ['West'] })).toThrow(/rejected/)
    for (const path of [pivotId, second]) {
      const report = ctx.lazyWorkbookRef.current!.pivotDefinitions.get(path)!
      expect(report.outputRef).toBe('E1:F5')
      expect(report.fieldItems[0]!.some(item => item.hidden)).toBe(false)
    }
    expect(editJournal.pivotRefreshUpdates.size).toBe(0)
    expect(mounted.history).toHaveLength(1)
    setPivotMemberFilter(ctx, { pivotId, field: 'Region', selectedValues: ['West'] })
    expect(mounted.history).toHaveLength(2)
  })
  it('leaves all connected reports and their history intact if one output cannot be rewritten', () => {
    const mounted = mountedPivot()
    const { ctx, pivotId, editJournal } = mounted
    const second = mounted.addReport(2, PIVOT_XML.replace('firstDataCol="1"', 'firstDataCol="2"'))
    setPivotSlicer(ctx, { pivotId, field: 'Region', enabled: true, connectedPivotIds: [pivotId, second] })
    expect(() => setPivotMemberFilter(ctx, { pivotId, field: 'Region', selectedValues: ['West'] })).toThrow()
    for (const id of [pivotId, second]) {
      expect(ctx.lazyWorkbookRef.current!.pivotDefinitions.get(id)!.fieldItems[0]!.some(item => item.hidden)).toBe(false)
    }
    expect(editJournal.pivotRefreshUpdates.size).toBe(0)
    expect(mounted.history).toHaveLength(1)
  })

  it('undoes an independent member filter after the control was disconnected from that report', () => {
    const mounted = mountedPivot()
    const { ctx, pivotId } = mounted
    const second = mounted.addReport(2, PIVOT_XML)
    setPivotSlicer(ctx, { pivotId, field: 'Region', enabled: true, connectedPivotIds: [pivotId, second] })
    setPivotMemberFilter(ctx, { pivotId, field: 'Region', selectedValues: ['West'] })
    setPivotSlicer(ctx, { pivotId, field: 'Region', enabled: true, connectedPivotIds: [pivotId] })
    setPivotMemberFilter(ctx, { pivotId: second, field: 'Region', selectedValues: ['South'] })
    mounted.undo(3)
    const visible = (id: string) => ctx.lazyWorkbookRef.current!.pivotDefinitions.get(id)!.fieldItems[0]!.flatMap(item => item.hidden ? [] : [item.x])
    expect(visible(second)).toEqual([1])
    expect(visible(pivotId)).toEqual([1])
    mounted.redo(3)
    expect(visible(second)).toEqual([2])
  })
  it('connects and disconnects reports without replacing their source or losing a prior filter on Undo', () => {
    const mounted = mountedPivot()
    const { ctx, pivotId } = mounted
    const second = mounted.addReport(2, PIVOT_XML.replace('<item x="1"/>', '<item x="1" h="1"/>'))
    const differentCache = mounted.addReport(3, PIVOT_XML, 'xl/pivotCache/pivotCacheDefinition3.xml')
    const args = { pivotId, field: 'Region', enabled: true }
    setPivotSlicer(ctx, args)
    setPivotMemberFilter(ctx, { pivotId, field: 'Region', selectedValues: ['West'] })
    setPivotSlicer(ctx, { ...args, connectedPivotIds: [pivotId, second] })
    const members = (path: string) => ctx.lazyWorkbookRef.current!.pivotDefinitions.get(path)!.fieldItems[0]!
      .filter(item => !item.hidden).map(item => item.x)
    expect(members(second)).toEqual([1])
    expect(mounted.history).toHaveLength(3)
    mounted.undo(2)
    expect(members(second)).toEqual([0, 2])
    mounted.redo(2)
    expect(() => setPivotSlicer(ctx, { ...args, connectedPivotIds: [pivotId, differentCache] })).toThrow()
    expect(mounted.history).toHaveLength(3)
    setPivotSlicer(ctx, { ...args, connectedPivotIds: [second] })
    setPivotMemberFilter(ctx, { pivotId: second, field: 'Region', selectedValues: ['East'] })
    expect(members(pivotId)).toEqual([1])
    expect(members(second)).toEqual([0])
    expect(toSaveSlicers(mounted.editJournal)?.slicers[0]).toMatchObject({ pivotPath: second, pivotPaths: [second] })
  })
  it('filters exactly the connected reports by shared member identity and undoes both together', () => {
    const mounted = mountedPivot()
    const { ctx, pivotId, editJournal } = mounted
    const second = mounted.addReport(2, PIVOT_XML.replace('<item x="0"/><item x="1"/>', '<item x="1"/><item x="0"/>'))
    const unrelated = mounted.addReport(3, PIVOT_XML)
    const state = ctx.lazyWorkbookRef.current!
    const panels = restoreSlicerPanels(state, [{
      sheetId: 'sheet1', worksheetPath: 'xl/worksheets/sheet1.xml',
      partPath: 'xl/slicers/slicer1.xml', cachePath: 'xl/slicerCaches/slicerCache1.xml',
      name: 'Regions', cacheName: 'Slicer_Regions', caption: 'Sales regions', sourceName: 'Region',
      pivotCacheDefinitionPath: mounted.cachePath, selectedItems: null, pivotPaths: [pivotId, second],
    }])
    editJournal.slicers.current = panels
    editJournal.slicers.baseline = panels
    const visible = (id: string) => state.pivotDefinitions.get(id)!.fieldItems[0]!
      .filter(item => !item.hidden && item.x !== null).map(item => item.x)
    setPivotMemberFilter(ctx, { pivotId: second, field: 'Region', selectedValues: ['West'] })
    expect(visible(pivotId)).toEqual([1])
    expect(visible(second)).toEqual([1])
    expect(visible(unrelated)).toEqual([0, 1, 2])
    expect(mounted.history).toHaveLength(1)
    mounted.undo(0)
    expect(visible(pivotId)).toEqual([0, 1, 2])
    expect(visible(second)).toEqual([1, 0, 2])
    mounted.redo(0)
    expect([...editJournal.pivotRefreshUpdates.values()].map(update => update.pivotPath).sort()).toEqual([pivotId, second])
  })
  it('shares UI and Agent control, selection, save state and a single native undo step per edit', () => {
    const mounted = mountedPivot()
    const { ctx, pivotId, editJournal, history } = mounted
    expect(handleCreateSlicer(ctx, 0)).toBeNull()
    const { id } = mounted.rendered[0]!
    expect(toSaveSlicers(editJournal)?.slicers).toHaveLength(1)
    setPivotSlicer(ctx, { pivotId, field: 'Region', enabled: true })
    expect(history).toHaveLength(1)
    handleSlicerToggle(ctx, id, 1)
    expect(mounted.rendered[0]?.selected).toEqual([0, 2])
    setPivotMemberFilter(ctx, { pivotId, field: 'Region', selectedValues: ['West'] })
    expect(mounted.rendered[0]?.selected).toEqual([1])
    mounted.undo(2)
    expect(mounted.rendered[0]?.selected).toEqual([0, 2])
    mounted.redo(2)
    expect(toSaveSlicers(editJournal)?.slicers[0]?.items.map((member) => member.selected)).toEqual([
      false,
      true,
      false,
    ])
    handleRemoveSlicer(ctx, id)
    expect(toSaveSlicers(editJournal)).toBeNull()
    mounted.undo(3)
    expect(mounted.rendered[0]?.selected).toEqual([1])
    expect(history).toHaveLength(4)
  })
})

it('saves a timeline created in the UI and restores its filter with one workbook undo', () => {
  const dates = ['2025-01-02', '2025-02-03', '2025-03-04']
  const cache = ['Region', 'East', 'West', 'South'].reduce(
    (xml, word, index) => xml.replace(word, ['Date', ...dates][index]!),
    CACHE_XML,
  )
  const mounted = mountedPivot(cache, [['Date', 'Sales'], ...dates.map((date) => [date, 10])])
  const { ctx, editJournal, pivotId } = mounted
  expect(handleCreateTimeline(ctx, 0)).toBeNull()
  expect(toSaveTimelines(editJournal)?.timelines).toMatchObject([
    { sourceName: 'Date', range: null },
  ])
  const { id, minMonth } = mounted.dates[0]!
  const range = { start: minMonth, end: minMonth + 1 }
  setPivotTimeline(ctx, { pivotId, field: 'Date', enabled: true, range })
  expect(mounted.dates[0]?.range).toEqual(range)
  handleTimelineRange(ctx, id, null)
  expect(toSaveTimelines(editJournal)?.timelines[0]?.range).toBeNull()
  mounted.undo(2)
  expect(toSaveTimelines(editJournal)?.timelines[0]?.range).toEqual(range)
  handleRemoveTimeline(ctx, id)
  expect(toSaveTimelines(editJournal)).toBeNull()
  mounted.undo(3)
  expect(mounted.dates[0]?.range).toEqual(range)
  mounted.redo(3)
  expect(mounted.dates).toHaveLength(0)
  expect(mounted.history).toHaveLength(4)
  mounted.undo(3)
  setPivotMemberFilter(ctx, { pivotId, field: 'Date', selectedValues: [dates[2]!] })
  expect(mounted.dates[0]?.range).toEqual({ start: minMonth + 2, end: minMonth + 2 })
  expect(() =>
    setPivotMemberFilter(ctx, { pivotId, field: 'Date', selectedValues: [dates[0]!, dates[2]!] }),
  ).toThrow()
  expect(mounted.history).toHaveLength(5)
})

it('resolves equivalent sheet and range spellings when connecting a timeline across caches', () => {
  const dates = ['2024-02-28', '2024-02-29', '2024-03-01']
  const cache = CACHE_XML.replace('name="Region"', 'name="Date"')
    .replace('<s v="East"/><s v="West"/><s v="South"/>', dates.map(date => `<s v="${date}"/>`).join(''))
  const mounted = mountedPivot(cache, [['Date', 'Sales'], ...dates.map(date => [date, 10])])
  const { ctx, pivotId } = mounted
  const second = mounted.addReport(2, PIVOT_XML, 'xl/pivotCache/pivotCacheDefinition2.xml',
    cache.replace('ref="A1:B7" sheet="Data"', 'ref="$A$1:$B$7" sheet="DATA"'))
  const other = mounted.addReport(3, PIVOT_XML, 'xl/pivotCache/pivotCacheDefinition3.xml', cache.replace('A1:B7', 'A1:B17'))
  const input = { pivotId, field: 'Date', enabled: true, level: 'day' as const, range: { start: dates[1]!, end: dates[1]! } }
  setPivotTimeline(ctx, { ...input, connectedPivotIds: [pivotId, second] })
  expect(ctx.lazyWorkbookRef.current!.pivotDefinitions.get(second)!.outputRef).toBe('E1:F3')
  expect(() => setPivotTimeline(ctx, { ...input, connectedPivotIds: [pivotId, other] })).toThrow()
  expect(mounted.history).toHaveLength(1)
})

it('links a timeline across independent same-source caches whose dates use different member indices', () => {
  const dates = ['2024-02-28', '2024-02-29', '2024-03-01']
  const cacheFor = (ordered: string[]) => CACHE_XML.replace('name="Region"', 'name="Date"')
    .replace('<s v="East"/><s v="West"/><s v="South"/>', ordered.map(date => `<s v="${date}"/>`).join(''))
  const mounted = mountedPivot(cacheFor(dates), [['Date', 'Sales'], ...dates.map(date => [date, 10])])
  const { ctx, pivotId } = mounted
  const second = mounted.addReport(2, PIVOT_XML, 'xl/pivotCache/pivotCacheDefinition2.xml', cacheFor([dates[1]!, dates[2]!, dates[0]!]))
  const range = { start: dates[1]!, end: dates[1]! }
  setPivotTimeline(ctx, { pivotId, field: 'Date', enabled: true, connectedPivotIds: [pivotId, second], range, level: 'day' })
  const visible = (path: string) => {
    const def = ctx.lazyWorkbookRef.current!.pivotDefinitions.get(path)!
    return def.fieldItems[0]!.flatMap(item => item.hidden || item.x === null ? [] : [def.fields[0]!.sharedItems[item.x]])
  }
  expect(visible(second)).toEqual([dates[1]])
  setPivotMemberFilter(ctx, { pivotId: second, field: 'Date', selectedValues: [dates[0]!] })
  expect(visible(pivotId)).toEqual([dates[0]])
  expect(visible(second)).toEqual([dates[0]])
  mounted.undo(1)
  expect(visible(second)).toEqual([dates[1]])
  setPivotTimeline(ctx, { pivotId: second, field: 'Date', enabled: true, connectedPivotIds: [second] })
  expect(toSaveTimelines(mounted.editJournal)?.timelines[0]).toMatchObject({ pivotPath: second, pivotPaths: [second], range })
})

it('uses 1904 serial months in the UI, typed range and restored native panel', () => {
  const cache = CACHE_XML.replace('name="Region"', 'name="Date"')
    .replace('<s v="East"/><s v="West"/><s v="South"/>', '<n v="44196"/><n v="44227"/><n v="44255"/>')
  const {ctx, pivotId} = mountedPivot(cache, [['Date','Sales'],[44196,10],[44227,20],[44255,30]], true)
  expect(handleCreateTimeline(ctx,0)).toBeNull()
  const jan = 2025 * 12
  expect(ctx.timelines[0]).toMatchObject({ minMonth: jan, maxMonth: jan+2 })
  const range = {start:jan+1,end:jan+1}
  setPivotTimeline(ctx, {pivotId,field:'Date',enabled:true,range})
  const [restored] = restoreTimelinePanels(ctx.lazyWorkbookRef.current!, [{
    ...ctx.timelines[0]!, range, sourceName:'Date', name:'Timeline_Date',
    caption:'Date',sheetId:'sheet1',cacheName:'Timeline_Date',worksheetPath:'xl/worksheets/sheet1.xml', partPath:'xl/timelines/timeline1.xml',
    cachePath:'xl/timelineCaches/timelineCache1.xml',
  }])
  expect(restored?.members.map(member=>member.monthKey)).toEqual([jan,jan+1,jan+2])
  expect(restored?.range).toEqual(range)
})

it('filters one leap day, changes the timeline view to years and restores the selection through native Undo', () => {
  const dates = ['2024-02-28', '2024-02-29', '2024-03-01']
  const cache = CACHE_XML.replace('name="Region"', 'name="Date"').replace(
    '<s v="East"/><s v="West"/><s v="South"/>', dates.map(date => '<s v="' + date + '"/>').join(''),
  )
  const { ctx, editJournal, pivotId, history, undo, redo } = mountedPivot(cache, [['Date', 'Sales'], ...dates.map(date => [date, 10])])
  const range = { start: dates[1]!, end: dates[1]! }
  const field = { pivotId, field: 'Date', enabled: true }
  setPivotTimeline(ctx, { ...field, range, level: 'day' })
  const visible = () => ctx.lazyWorkbookRef.current!.pivotDefinitions.get(pivotId)!.fieldItems[0]!.filter(m => m.x !== null && !m.hidden).map(m => m.x)
  expect(visible()).toEqual([1])
  setPivotTimeline(ctx, { ...field, level: 'year' })
  expect(visible()).toEqual([1])
  expect(toSaveTimelines(editJournal)?.timelines[0]).toMatchObject({ level: 'year', selectionLevel: 'day', range })
  undo(1)
  expect(ctx.timelines[0]).toMatchObject({ level: 'day', range })
  undo(0)
  expect(ctx.timelines).toHaveLength(0)
  expect(visible()).toEqual([0, 1, 2])
  redo(0)
  redo(1)
  expect(visible()).toEqual([1])
  expect(history).toHaveLength(2)
  setPivotMemberFilter(ctx, { pivotId, field: 'Date', selectedValues: [dates[0]!] })
  expect(visible()).toEqual([0])
  expect(ctx.timelines[0]).toMatchObject({ level: 'year', selectionLevel: 'day', range: { start: dates[0], end: dates[0] } })
})
