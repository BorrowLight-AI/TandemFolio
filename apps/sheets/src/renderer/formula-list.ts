import { formatAddress, parseAddress, type CellCoordinates } from '../domain/cell-address'
import { renameSheetInFormula } from '../gateway/xlsx-sheets'
import { shiftFormulaForOperation } from '../gateway/xlsx-structure'
import { resolveDuplicateSource } from './edit-journal'
import type { LazyWorkbookState, UniverWorksheet } from './univer-state'
import { fileToScreen } from './view-transform'

interface FormulaCell extends CellCoordinates {
  formula: string
  fromFile: boolean
}

function order(a: CellCoordinates, b: CellCoordinates) {
  return a.row - b.row || a.column - b.column
}

/** Read the mounted sheet and its backing index without scrolling or changing selection. */
export async function listWorksheetFormulas(
  worksheet: UniverWorksheet,
  state: Pick<LazyWorkbookState, 'file' | 'editJournal'> | undefined,
  after: string | undefined,
  limit: number,
) {
  const sheetId = worksheet.getSheetId()
  const journal = state?.editJournal
  const edits = journal?.cells.get(sheetId)
  const cursor = after ? parseAddress(after) : null
  const candidates: FormulaCell[] = []
  function retain(row: number, column: number, formula: string, fromFile = false) {
    if (cursor && order({ row, column }, cursor) <= 0) return false
    candidates.push({ row, column, formula, fromFile })
    if (candidates.length >= 2 * (limit + 1)) {
      candidates.sort(order)
      candidates.length = limit + 1
    }
    return true
  }

  for (const edit of edits?.values() ?? []) {
    if (edit.formula) retain(edit.row, edit.column, edit.formula)
  }
  const source = journal && resolveDuplicateSource(journal, sheetId)
  if (state && source && state.file.sheets.some(sheet => sheet.id === source)) {
    const shifts = state.editJournal.structuralOps.get(sheetId)?.filter(op => 'index' in op) ?? []
    const movedRows = shifts.some(op => op.kind === 'move-rows')
    let offset = 0
    let included = 0
    for (;;) {
      const page = await window.desktopApi.readWorkbookFormulas({
        sessionId: state.file.sessionId, sheetId: source, offset,
        limit: shifts.length ? 2048 : limit + 1,
        ...(!shifts.length && after && { after }),
      })
      if (!page.indexingComplete) throw new Error('The worksheet formula index is still loading.')
      for (const cell of page.cells) {
        const row = shifts.length ? fileToScreen(shifts, 'row', cell.row) : cell.row
        const column = shifts.length ? fileToScreen(shifts, 'column', cell.column) : cell.column
        if (row === null || column === null) continue
        const edit = edits?.get(`${row}:${column}`)
        if (!cell.formula || edit?.hasValue || edit?.formula) continue
        if (retain(row, column, cell.formula, true)) included++
        if (!movedRows && included > limit) break
      }
      if (!page.truncated || (!movedRows && included > limit)) break
      if (page.nextOffset === undefined || page.nextOffset <= offset)
        throw new Error('The worksheet formula index could not continue.')
      offset = page.nextOffset
    }
  } else {
    worksheet.getSheet().getCellMatrix().forValue((row, column, cell) => {
      const edit = edits?.get(`${row}:${column}`)
      if (cell?.f && !edit?.hasValue && !edit?.formula) retain(row, column, cell.f)
    })
  }

  const fileNames = new Map(state?.file.sheets.map(sheet => [sheet.id, sheet.name]))
  function currentFormula(cell: FormulaCell) {
    let formula = cell.formula
    if (cell.fromFile && journal) {
      for (const [id, name] of journal.sheets.renamed) {
        const before = fileNames.get(id)
        if (before) formula = renameSheetInFormula(formula, before, name)
      }
      for (const [id, ops] of journal.structuralOps) {
        const name = journal.sheets.renamed.get(id) ?? journal.sheets.added.get(id)?.name ?? fileNames.get(id)
        if (!name || journal.sheets.removed.has(id)) continue
        for (const op of ops) if ('index' in op)
          formula = shiftFormulaForOperation(formula, name, op, id !== sheetId)
      }
    }
    return formula.startsWith('=') ? formula : `=${formula}`
  }
  candidates.sort(order)
  const items = candidates.slice(0, limit).map(cell => ({
    address: formatAddress(cell.row, cell.column),
    formula: currentFormula(cell),
  }))
  return { sheet: worksheet.getSheetName(), items, nextAfter: candidates.length > limit ? items.at(-1)!.address : null }
}
