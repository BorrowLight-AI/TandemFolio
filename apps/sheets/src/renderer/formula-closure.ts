/* Modified by TandemFolio contributors for workbook-local formula dependencies. */
/// Closure-mode analysis for streamed workbooks: given every formula cell,
/// compute the set of cells the Univer engine needs (formulas plus their
/// referenced precedents) so a large, formula-light workbook can recalculate
/// live without a full preload.

import { FORMULA_REFERENCE_PATTERN, qualifierMatches } from '../gateway/xlsx-structure'
import { MAX_LIVE_FORMULA_CELLS } from '../shared/desktop-api'
import { aggregateArgumentIndex, formulaFunctionCalls, splitFormulaArguments } from '../shared/formula-functions'
import { swapPosition, toSwapSpans } from './edit-journal'

export interface ClosureSheetInput {
  readonly id: string
  readonly name: string
  readonly rowCount: number
  readonly columnCount: number
  readonly formulas: readonly { row: number; column: number; formula: string }[]
}

export type ClosureResult =
  | {
      readonly ok: true
      /// Per sheet id: every closure cell (formulas and precedents).
      readonly cellsBySheet: Map<string, Set<number>>
      readonly formulaCount: number
      readonly totalCells: number
    }
  | { readonly ok: false; readonly reason: string }

const MAX_COLUMNS = 16_384

export function cellKey(row: number, column: number): number {
  return row * MAX_COLUMNS + column
}

export function keyRow(key: number): number {
  return Math.floor(key / MAX_COLUMNS)
}

export function keyColumn(key: number): number {
  return key % MAX_COLUMNS
}

interface ParsedToken {
  readonly startRow: number | null
  readonly endRow: number | null
  readonly startColumn: number | null
  readonly endColumn: number | null
}

function lettersToColumn(letters: string): number {
  let column = 0
  for (const character of letters) {
    column = column * 26 + character.charCodeAt(0) - 64
  }
  return column - 1
}

/// Null bounds mean "whole axis" (A:A or 1:5 references), clamped to the
/// target sheet's used range by the caller.
function parseReferenceToken(token: string): ParsedToken | null {
  const wholeColumn = /^\$?([A-Z]{1,3}):\$?([A-Z]{1,3})$/.exec(token)
  if (wholeColumn) {
    const start = lettersToColumn(wholeColumn[1] ?? 'A')
    const end = lettersToColumn(wholeColumn[2] ?? 'A')
    return {
      startRow: null,
      endRow: null,
      startColumn: Math.min(start, end),
      endColumn: Math.max(start, end),
    }
  }
  const wholeRow = /^\$?([0-9]+):\$?([0-9]+)$/.exec(token)
  if (wholeRow) {
    const start = Number(wholeRow[1]) - 1
    const end = Number(wholeRow[2]) - 1
    return {
      startRow: Math.min(start, end),
      endRow: Math.max(start, end),
      startColumn: null,
      endColumn: null,
    }
  }
  const cells = token.split(':').map((part) => /^\$?([A-Z]{1,3})\$?([0-9]+)$/.exec(part))
  if (cells.some((cell) => cell === null)) return null
  const rows = cells.map((cell) => Number(cell?.[2]) - 1)
  const columns = cells.map((cell) => lettersToColumn(cell?.[1] ?? 'A'))
  return {
    startRow: Math.min(...rows),
    endRow: Math.max(...rows),
    startColumn: Math.min(...columns),
    endColumn: Math.max(...columns),
  }
}

interface FormulaReference {
  readonly qualifier: string | undefined
  readonly token: ParsedToken
}

export function parseFormulaReferences(formula: string): FormulaReference[] {
  const references: FormulaReference[] = []
  const segments = formula.split('"')
  for (let index = 0; index < segments.length; index += 2) {
    for (const match of (segments[index] ?? '').matchAll(FORMULA_REFERENCE_PATTERN)) {
      const token = parseReferenceToken(match[3] ?? '')
      if (token) references.push({ qualifier: match[2], token })
    }
  }
  return references
}

const standardAggregates = new Set(['SUM', 'COUNT', 'COUNTA', 'AVERAGE', 'MIN', 'MAX', 'MEDIAN', 'PRODUCT',
  'STDEV', 'STDEVP', 'STDEV.S', 'STDEV.P', 'VAR', 'VARP', 'VAR.S', 'VAR.P', 'PERCENTOF'])

/** A bare SUM is a function argument here. In another argument it can be a defined name. */
function maskAggregateFunctions(formula: string, supports: (name: string) => boolean): string {
  if (!/(?:GROUPBY|PIVOTBY)\s*\(/i.test(formula)) return formula
  let masked = formula
  for (const { name, open } of formulaFunctionCalls(formula)) {
    const position = aggregateArgumentIndex.get(name)
    if (position === undefined) continue
    const args = splitFormulaArguments(formula, open)
    const argument = args?.[position]
    if (!args || !argument || !/^[A-Z][A-Z0-9.]*$/i.test(argument.trim()) || !supports(argument.trim().toUpperCase())) continue
    const start = args.slice(0, position).reduce((at, item) => at + item.length + 1, open + 1)
    masked = masked.slice(0, start) + ' '.repeat(argument.length) + masked.slice(start + argument.length)
  }
  return masked
}

/// True when the formula uses a defined name or an external reference the closure cannot resolve.
export function containsUnresolvedNames(formula: string, supports: (name: string) => boolean = name => standardAggregates.has(name)): boolean {
  const segments = maskAggregateFunctions(formula, supports).split('"')
  for (let index = 0; index < segments.length; index += 2) {
    if (/\[\d+\]/.test(segments[index] ?? '')) return true
    // Strip references (and their qualifiers) so ref letters don't register.
    const stripped = (segments[index] ?? '').replace(
      FORMULA_REFERENCE_PATTERN,
      (_full, lead: string) => `${lead} `,
    )
    for (const match of stripped.matchAll(/[\p{L}_][\p{L}\p{N}_.]*/gu)) {
      const before = match.index === 0 ? '' : (stripped[match.index - 1] ?? '')
      if (/[\p{L}\p{N}_.$'!]/u.test(before)) continue
      const name = match[0]
      if (name === 'TRUE' || name === 'FALSE') continue
      const rest = stripped.slice(match.index + name.length)
      if (!/^\s*\(/.test(rest)) return true
    }
  }
  return false
}

/** Return one complete workbook A1 reference. Keep the sheet-name spelling. */
function exactReference(target: string): FormulaReference | null {
  const split = target.lastIndexOf('!') + 1
  const a1 = target.slice(0, split) + target.slice(split).toUpperCase()
  const match = a1.matchAll(FORMULA_REFERENCE_PATTERN).next().value
  if (!match || match[1] !== '' || match[0] !== a1) return null
  const token = parseReferenceToken(match[3] ?? '')
  if (!token || (token.startRow ?? 0) < 0 || (token.endRow ?? 0) >= 1_048_576 ||
      (token.endColumn ?? 0) >= MAX_COLUMNS) return null
  return { token, qualifier: match[2] }
}

function singleCellReference(text: string): FormulaReference | null {
  const reference = exactReference(text.trim())
  const token = reference?.token
  return token && token.startRow !== null && token.startColumn !== null &&
    token.startRow === token.endRow && token.startColumn === token.endColumn ? reference : null
}

function offsetTarget(args: string, maxCells: number): FormulaReference | 'variable' | null {
  // Commas inside quoted sheet names belong to the reference.
  const call = /^\(((?:'(?:[^']|'')*'|[^()'])*)\)/.exec(args)
  if (!call) return null
  const fields = Array.from(call[1]!.matchAll(/(?:^|,)((?:'(?:[^']|'')*'|[^,'])*)/g), match => match[1]!.trim())
  if (fields.length < 3 || fields.length > 5) return null
  const reference = exactReference(fields[0]!)
  if (!reference) return null
  const { startRow, endRow, startColumn, endColumn } = reference.token
  if (startRow === null || endRow === null || startColumn === null || endColumn === null) return null
  if (fields.slice(3).some(value => value && !/^[+]?\d+$/.test(value))) return null
  const height = fields[3] ? Number(fields[3]) : endRow - startRow + 1
  const width = fields[4] ? Number(fields[4]) : endColumn - startColumn + 1
  if (!Number.isSafeInteger(height) || !Number.isSafeInteger(width) ||
      height < 1 || width < 1 || height * width > maxCells) return null
  const displacements = fields.slice(1, 3)
  if (!displacements.every(value => /^[+-]?\d+$/.test(value) || singleCellReference(value))) return null
  if (displacements.some(value => !/^[+-]?\d+$/.test(value))) return 'variable'
  const row = startRow + Number(fields[1])
  const column = startColumn + Number(fields[2])
  if (row < 0 || column < 0 || row + height > 1_048_576 || column + width > MAX_COLUMNS) return null
  return { qualifier: reference.qualifier,
    token: { startRow: row, endRow: row + height - 1, startColumn: column, endColumn: column + width - 1 } }
}

/** Identify cells to load. The mounted engine evaluates the original formula. */
function closureReferences(formula: string, maxCells = MAX_LIVE_FORMULA_CELLS): { references: FormulaReference[]; variable: boolean } | null {
  if (containsUnresolvedNames(formula) || formula.split('"').some((segment, i) =>
    i % 2 === 0 && segment.replace(FORMULA_REFERENCE_PATTERN, '$1').includes('!'))) return null
  const references = parseFormulaReferences(formula)
  let variable = false
  if (!/INDIRECT|OFFSET/i.test(formula)) return { references, variable }
  for (const call of formulaFunctionCalls(formula)) {
    let target: FormulaReference | null
    if (call.name === 'INDIRECT') {
      const args = /^\(\s*"((?:[^"]|"")*)"\s*(?:,\s*(?:TRUE|1)\s*)?\)/i.exec(formula.slice(call.open))
      target = args ? exactReference(args[1]!.replaceAll('""', '"')) : null
      if (!args) {
        const pointer = /^\(\s*((?:'(?:[^']|'')*'|[^,()'"])+?)\s*(?:,\s*(?:TRUE|1)\s*)?\)/i.exec(formula.slice(call.open))
        const address = pointer && singleCellReference(pointer[1]!)
        if (address) {
          references.push(address)
          variable = true
          continue
        }
      }
    } else if (call.name === 'OFFSET') {
      const destination = offsetTarget(formula.slice(call.open), maxCells)
      if (destination === 'variable') {
        variable = true
        continue
      }
      target = destination
    } else continue
    if (!target) return null
    references.push(target)
  }
  return { references, variable }
}

/** Qualifiers must resolve to a sheet in the open workbook. */
export function formulaDependencySheets<T extends { name: string }>(
  formulas: ClosureSheetInput['formulas'], byName: ReadonlyMap<string, T>,
): { sheets: Set<T>; variable: boolean } | null {
  const found = new Set<T>()
  let variable = false
  for (const {formula} of formulas) {
    const plan = closureReferences(formula)
    if (!plan) return null
    variable ||= plan.variable
    for (const {qualifier} of plan.references) {
      if (qualifier === undefined) continue
      const sheet = byName.get(unquote(qualifier).toLowerCase())
      if (!sheet) return null
      found.add(sheet)
    }
  }
  return { sheets: found, variable }
}

export function computeFormulaClosure(
  sheets: readonly ClosureSheetInput[],
  maxCells: number,
  includeWorkbookInputs = false,
): ClosureResult {
  const byName = new Map(sheets.map((sheet) => [sheet.name.toLowerCase(), sheet]))
  const cellsBySheet = new Map<string, Set<number>>()
  let totalCells = 0
  let formulaCount = 0
  const add = (sheetId: string, key: number): boolean => {
    let cells = cellsBySheet.get(sheetId)
    if (!cells) {
      cells = new Set()
      cellsBySheet.set(sheetId, cells)
    }
    if (!cells.has(key)) {
      cells.add(key)
      totalCells += 1
    }
    return totalCells <= maxCells
  }

  for (const sheet of sheets) {
    for (const cell of sheet.formulas) {
      formulaCount += 1
      if (!add(sheet.id, cellKey(cell.row, cell.column))) {
        return { ok: false, reason: `closure exceeds ${maxCells} cells` }
      }
    }
  }
  for (const sheet of sheets) {
    for (const cell of sheet.formulas) {
      const plan = closureReferences(cell.formula, maxCells)
      if (!plan || (plan.variable && !includeWorkbookInputs)) {
        return { ok: false, reason: 'formula has an unresolved reference' }
      }
      for (const reference of plan.references) {
        const target =
          reference.qualifier === undefined
            ? sheet
            : (sheets.find((candidate) =>
                qualifierMatches(reference.qualifier ?? '', candidate.name),
              ) ?? byName.get(unquote(reference.qualifier).toLowerCase()))
        if (!target) {
          return {
            ok: false,
            reason: `formula references an unknown sheet (${reference.qualifier ?? ''})`,
          }
        }
        const startRow = Math.max(reference.token.startRow ?? 0, 0)
        const endRow = Math.min(reference.token.endRow ?? target.rowCount - 1, target.rowCount - 1)
        const startColumn = Math.max(reference.token.startColumn ?? 0, 0)
        const endColumn = Math.min(
          reference.token.endColumn ?? target.columnCount - 1,
          target.columnCount - 1,
        )
        if ((endRow - startRow + 1) * (endColumn - startColumn + 1) > maxCells) {
          return { ok: false, reason: `closure exceeds ${maxCells} cells` }
        }
        for (let row = startRow; row <= endRow; row += 1) {
          for (let column = startColumn; column <= endColumn; column += 1) {
            if (!add(target.id, cellKey(row, column))) {
              return { ok: false, reason: `closure exceeds ${maxCells} cells` }
            }
          }
        }
      }
    }
  }
  return { ok: true, cellsBySheet, formulaCount, totalCells }
}

function unquote(qualifier: string): string {
  return qualifier.startsWith("'") ? qualifier.slice(1, -1).replaceAll("''", "'") : qualifier
}

export interface ClosureRange {
  readonly startRow: number
  readonly endRow: number
  readonly startColumn: number
  readonly endColumn: number
}

/// Groups closure cells into fetchable row bands, each within the per-read
/// cell budget. Bands merge nearby rows (gap ≤ 32) sharing column bounds.
export function closureFetchRanges(
  cells: ReadonlySet<number>,
  maxCellsPerRange = 18_000,
): ClosureRange[] {
  const columnsByRow = new Map<number, { min: number; max: number }>()
  for (const key of cells) {
    const row = keyRow(key)
    const column = keyColumn(key)
    const bounds = columnsByRow.get(row)
    if (!bounds) columnsByRow.set(row, { min: column, max: column })
    else {
      bounds.min = Math.min(bounds.min, column)
      bounds.max = Math.max(bounds.max, column)
    }
  }
  const rows = [...columnsByRow.keys()].sort((left, right) => left - right)
  const ranges: ClosureRange[] = []
  let band: { startRow: number; endRow: number; minCol: number; maxCol: number } | null = null
  const flush = (): void => {
    if (!band) return
    ranges.push({
      startRow: band.startRow,
      endRow: band.endRow,
      startColumn: band.minCol,
      endColumn: band.maxCol,
    })
    band = null
  }
  for (const row of rows) {
    const bounds = columnsByRow.get(row)
    if (!bounds) continue
    if (band) {
      const minCol = Math.min(band.minCol, bounds.min)
      const maxCol = Math.max(band.maxCol, bounds.max)
      const area = (row - band.startRow + 1) * (maxCol - minCol + 1)
      if (row - band.endRow <= 32 && area <= maxCellsPerRange) {
        band.endRow = row
        band.minCol = minCol
        band.maxCol = maxCol
        continue
      }
      flush()
    }
    band = { startRow: row, endRow: row, minCol: bounds.min, maxCol: bounds.max }
  }
  flush()
  return ranges
}

/// Read bands over formula cells for the sidecar recalc fallback: nearest
/// the viewport first, within the per-request cell budget. Bands past the
/// budget wait for a later run.
export function recalcReadRanges(
  keys: ReadonlySet<number>,
  viewportStartRow: number,
  budget: number,
): ClosureRange[] {
  const bands = closureFetchRanges(keys).sort(
    (left, right) =>
      Math.abs(left.startRow - viewportStartRow) - Math.abs(right.startRow - viewportStartRow),
  )
  const ranges: ClosureRange[] = []
  let used = 0
  for (const band of bands) {
    const area = (band.endRow - band.startRow + 1) * (band.endColumn - band.startColumn + 1)
    if (used + area > budget) continue
    used += area
    ranges.push(band)
    if (ranges.length >= 200) break
  }
  return ranges
}

/// Shifts a screen-space pinned-cell map through one journaled row/column
/// operation (mirrors the edit journal's own entry shifting).
export function shiftPinnedCells<T>(
  entries: ReadonlyMap<string, T>,
  op: { kind: string; index: number; count: number; before?: number },
): Map<string, T> {
  const axis = op.kind === 'insert-cols' || op.kind === 'remove-cols' ? 'column' : 'row'
  const removing = op.kind === 'remove-rows' || op.kind === 'remove-cols'
  const swap =
    op.kind === 'move-rows' && op.before !== undefined
      ? toSwapSpans({ index: op.index, count: op.count, before: op.before })
      : null
  const shifted = new Map<string, T>()
  for (const [key, value] of entries) {
    const [rowText, columnText] = key.split(':')
    const row = Number(rowText)
    const column = Number(columnText)
    const position = axis === 'row' ? row : column
    let moved: number | null
    if (swap) {
      moved = swapPosition(position, swap)
    } else if (removing) {
      if (position >= op.index && position < op.index + op.count) moved = null
      else moved = position >= op.index + op.count ? position - op.count : position
    } else {
      moved = position >= op.index ? position + op.count : position
    }
    if (moved === null) continue
    const next = axis === 'row' ? `${moved}:${column}` : `${row}:${moved}`
    shifted.set(next, value)
  }
  return shifted
}
