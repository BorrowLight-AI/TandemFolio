/* Modified by TandemFolio contributors for browser workbook proofing. */
import {
  LocalUndoRedoService,
  LocaleType,
  LogLevel,
  ObjectMatrix,
  Univer,
  UniverInstanceType,
  type Workbook,
  type ICellData,
} from '@univerjs/core'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import { describe, expect, it, vi } from 'vitest'
import { createEditJournal } from '../src/renderer/edit-journal'
import { executeXlsxOperation } from '../src/renderer/operations/registry'
import type { UniverRuntime } from '../src/renderer/univer-state'
import { checkWorkbookSpelling, replaceAllWorkbookSpelling } from '../src/renderer/spell-check'

function proofingWorkbook(texts: string[]) {
  const cells = new ObjectMatrix<ICellData>()
  texts.forEach((v, row) => cells.setValue(row, 0, { v }))
  const worksheet = {
    getSheetName: () => 'Orders',
    getSheetId: () => 'orders',
    getSheet: () => ({
      getCellMatrix: () => cells,
      getCellRaw: (r: number, c: number) => cells.getValue(r, c),
    }),
  }
  const workbook = {
    getSheets: () => [worksheet],
    getSheetByName: (name: string) => name === 'Orders' && worksheet,
  }
  const runtime = { univerAPI: { getActiveWorkbook: () => workbook } } as unknown as UniverRuntime
  const state = {
    editJournal: createEditJournal(),
    hyperlinkTargets: new Map(),
    sheetProtections: new Map(),
  }
  const run = (operation: string, args: Record<string, unknown>) =>
    executeXlsxOperation(
      {
        operation: 'xlsx.spelling.' + operation,
        arguments: args,
      },
      {
        runtime: () => runtime,
        state: () => state,
        loadStaged: async () => undefined,
        save: async () => ({ ok: true, fileName: 'orders.xlsx' }),
      },
    )
  return run
}

describe('typed workbook spelling', () => {
  it('reports a restricted browser store and still learns a word for the current editor', async () => {
    const run = proofingWorkbook(['Flurnyx'])
    vi.stubGlobal('localStorage', {
      setItem: () => {
        throw new Error('Storage is unavailable')
      },
    })
    try {
      await expect(run('check', {})).resolves.toMatchObject({ output: { total: 1 } })
      await expect(run('learn', { word: 'Flurnyx' })).resolves.toMatchObject({
        ok: true,
        output: { word: 'Flurnyx', persisted: false },
      })
      await expect(run('check', {})).resolves.toMatchObject({ output: { total: 0 } })
    } finally {
      vi.unstubAllGlobals()
    }
  })

  it('rejects a stale correction, invalid page and ambiguous ignore scope', async () => {
    const run = proofingWorkbook(['receive'])
    await expect(
      run('replace', { sheet: 'Orders', address: 'A1', word: 'recieve', replacement: 'receive' }),
    ).resolves.toMatchObject({ ok: false, message: expect.stringContaining('no longer contains') })
    await expect(run('check', { limit: 101 })).resolves.toMatchObject({
      error: 'invalid_arguments',
    })
    await expect(
      run('ignore', { word: 'recieve', scope: 'workbook', address: 'A1' }),
    ).resolves.toMatchObject({ ok: false })
  })

  it('restores every worksheet if native history cannot record a workbook-wide replacement', () => {
    const univer = new Univer({ locale: LocaleType.EN_US, logLevel: LogLevel.ERROR })
    try {
      univer.registerPlugin(UniverFormulaEnginePlugin)
      univer.registerPlugin(UniverSheetsPlugin)
      const names = ['Orders', 'Returns']
      const model = univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
        id: 'proofing',
        sheetOrder: names,
        sheets: Object.fromEntries(
          names.map((name) => [
            name,
            {
              id: name,
              name,
              rowCount: 10,
              columnCount: 3,
              cellData: { 0: { 0: { v: 'recieve' } } },
            },
          ]),
        ),
      }) as Workbook
      const sheets = model.getSheets().map((sheet) => ({
        getSheet: () => sheet,
        getSheetId: () => sheet.getSheetId(),
        getSheetName: () => sheet.getName(),
      }))
      const runtime = {
        univer,
        univerAPI: {
          getActiveWorkbook: () => ({
            getId: () => model.getUnitId(),
            getSheets: () => sheets,
          }),
        },
      } as unknown as UniverRuntime
      const state = { editJournal: createEditJournal() }
      const book = runtime.univerAPI.getActiveWorkbook()!
      vi.spyOn(LocalUndoRedoService.prototype, 'pushUndoRedo').mockImplementationOnce(() => {
        throw new Error('History unavailable')
      })
      expect(() => replaceAllWorkbookSpelling(runtime, state, 'recieve', 'receive')).toThrow(
        'History unavailable',
      )
      expect(checkWorkbookSpelling(book, state)).toMatchObject({
        total: 2,
        findings: [
          { sheet: 'Orders', word: 'recieve' },
          { sheet: 'Returns', word: 'recieve' },
        ],
      })
    } finally {
      vi.restoreAllMocks()
      univer.dispose()
    }
  })

  it('pages the first 5,000 checkable cells and reports the coverage limit', async () => {
    const run = proofingWorkbook(['123 中文', ...Array<string>(5_001).fill('mispeling')])
    await expect(run('check', { sheet: 'Orders', offset: 4_998, limit: 1 })).resolves.toMatchObject(
      {
        ok: true,
        output: {
          checkedCells: 5_000,
          truncated: true,
          total: 5_000,
          nextOffset: 4_999,
          findings: [{ sheet: 'Orders', address: 'A5000', word: 'mispeling' }],
        },
      },
    )
    await expect(run('check', { offset: 4_999, limit: 1 })).resolves.toMatchObject({
      ok: true,
      output: { nextOffset: null, findings: [{ address: 'A5001' }] },
    })
  })

  it('keeps a cell dismissal if a requested recheck cannot run on the named worksheet', async () => {
    const run = proofingWorkbook(['spleling'])
    await expect(
      run('ignore', { word: 'spleling', scope: 'cell', sheet: 'Orders', address: 'A1' }),
    ).resolves.toMatchObject({ ok: true })
    await expect(run('check', { sheet: 'Missing', restart: true })).resolves.toMatchObject({
      ok: false,
    })
    await expect(run('check', {})).resolves.toMatchObject({ ok: true, output: { total: 0 } })
    await expect(run('check', { restart: true })).resolves.toMatchObject({
      ok: true,
      output: { total: 1 },
    })
  })
})
