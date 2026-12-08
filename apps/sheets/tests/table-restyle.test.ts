/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import { expect, it, vi } from 'vitest'
const { steps, repaint } = vi.hoisted(() => ({
  steps: [] as { undo(): void; redo(): void }[],
  repaint: vi.fn(async () => undefined),
}))
vi.mock('../src/renderer/univer-sync', async (importOriginal) => ({
  ...(await importOriginal<typeof import('../src/renderer/univer-sync')>()),
  loadVisibleRange: repaint,
  pushWorkbookUndo: (_runtime: unknown, step: (typeof steps)[number]) => steps.push(step),
}))
import {
  handleFormatAsTable,
  setWorkbookTableStyle,
  setWorkbookTableDesign,
  type DataToolsContext,
} from '../src/renderer/data-tools-actions'
import { createEditJournal } from '../src/renderer/edit-journal'

it('uses the existing table from a cell in the Home gallery and restores its custom palette with one undo step', async () => {
  const table = {
    name: 'Sales',
    styleName: 'Custom',
    headerFill: '#00AA00',
    range: { startRow: 1, endRow: 4, startColumn: 1, endColumn: 3 },
    headerRowCount: 1,
    showRowStripes: true,
    showColumnStripes: false,
  }
  const journal = createEditJournal()
  const sheet = { id: 's1', name: 'Data', tables: [table] }
  const state = {
    file: { sheets: [sheet] },
    editJournal: journal,
    loadedRanges: new Map(),
    frozenStripKeys: new Map(),
    frozenRowStripKeys: new Map(),
  }
  const range = { getRow: () => 2, getColumn: () => 2, getWidth: () => 1, getHeight: () => 1 }
  let liveName = 'Data'
  const ws = { getSheetId: () => 's1', getSheetName: () => liveName }
  const wb = {
    getSheets: () => [ws],
    getActiveSheet: () => ws,
    getActiveRange: () => range,
    getSheetBySheetId: () => ws,
  }
  const ctx = {
    lazyWorkbookRef: { current: state },
    univerRef: { current: { univerAPI: { getActiveWorkbook: () => wb } } },
    setMessage: vi.fn(),
    setPendingEdits: vi.fn(),
  } as unknown as DataToolsContext
  handleFormatAsTable(ctx, 'TableStyleDark2')
  expect(() => setWorkbookTableStyle(ctx, 'Data', 'Sales', 'Missing style')).toThrow('Unknown Excel table style')
  expect(sheet.tables[0]!.styleName).toBe('TableStyleDark2')
  expect(sheet.tables[0]!.headerFill).not.toBe('#00AA00')
  expect([...journal.tableStyles.values()]).toEqual([
    { sheetId: 's1', table: 'Sales', style: 'TableStyleDark2' },
  ])
  expect(journal.tableAdds).toEqual([])
  expect(steps).toHaveLength(1)
  steps[0]!.undo()
  expect(sheet.tables[0]).toEqual(table)
  expect(journal.tableStyles.size).toBe(0)
  steps[0]!.redo()
  expect(sheet.tables[0]!.styleName).toBe('TableStyleDark2')
  expect(repaint).toHaveBeenCalledTimes(3)
  setWorkbookTableStyle(ctx, 'Data', 'sales', 'TableStyleDark2')
  expect(steps).toHaveLength(1)
  liveName = 'Renamed'
  setWorkbookTableStyle(ctx, liveName, 'Sales', 'TableStyleLight9')
  expect([...journal.tableStyles.values()]).toEqual([
    { sheetId: 's1', table: 'Sales', style: 'TableStyleLight9' },
  ])
  await setWorkbookTableDesign(ctx, liveName, 'Sales', { name: 'Revenue', bandedRows: false })
  expect(sheet.tables[0]).toMatchObject({ name: 'Revenue', showRowStripes: false })
  setWorkbookTableStyle(ctx, liveName, 'Revenue', 'TableStyleDark11')
  expect([...journal.tableStyles.values()]).toMatchObject([{ table: 'Sales', name: 'Revenue', style: 'TableStyleDark11', bandedRows: false }])
  steps.at(-1)!.undo()
  steps.at(-2)!.undo()
  expect(sheet.tables[0]).toMatchObject({ name: 'Sales', showRowStripes: true, styleName: 'TableStyleLight9' })

})
