/**
 * Modified by TandemFolio contributors for embedded chart source ranges.
 * Map the chart editor's data grid onto the cells referenced by each series.
 */
import type { ChartWorkbookData } from './chart-workbook'
import { unescapeXml } from './notes'
import { escapeXmlText } from './xml-utils'

export type ChartCellValue = string | number | undefined
type RowChanges = Map<number, { value: ChartCellValue; occupiedByChart: boolean }>
export type ChartSheetChanges = Map<number, RowChanges>

export function columnNumber(name: string): number {
  let column = 0
  for (const ch of name) column = column * 26 + ch.charCodeAt(0) - 64
  return column
}

export function columnLetters(column: number): string {
  let name = ''
  for (let n = column; n > 0; n = Math.floor((n - 1) / 26)) {
    name = String.fromCharCode(65 + ((n - 1) % 26)) + name
  }
  return name
}

function checkPosition(row: number, column: number): void {
  if (row < 1 || row > 1048576 || column < 1 || column > 16384)
    throw new Error('The chart data range exceeds the worksheet.')
}

function cellValue(data: ChartWorkbookData, row: number, column: number): ChartCellValue {
  if (row === 1) return column === 1 ? '' : data.series[column - 2]?.name
  const index = row - 2
  if (index >= data.categories.length) return undefined
  if (column === 1)
    return data.xValues ? (data.xValues[index] ?? undefined) : data.categories[index]
  return data.series[column - 2]?.values[index] ?? undefined
}

interface Vector {
  sheet: string
  sheetToken: string
  fixedSource: boolean
  row: number
  column: number
  horizontal: boolean
  length: number
}

export interface ChartDefinedNames {
  workbookName: string
  worksheets: string[]
  byScope: Map<string, Map<string, string>>
  tableReference: (source: string) => string | undefined
  dynamicReference: (source: string, scope: string) => string | undefined
}

function unsupported(): never {
  throw new Error('Cannot update an embedded workbook with an ambiguous chart data range.')
}

export function chartDefinedName(
  source: string,
  scope: string,
  names: Pick<ChartDefinedNames, 'worksheets' | 'workbookName' | 'byScope'>,
) {
  const name = /^(?:(?:'((?:[^']|'')+)'|([^'!\s,()[\]:]+))!)?([_\p{L}\\][\p{L}\p{N}_.\\]*)$/u.exec(
    source,
  )
  if (!name) return
  const qualifier = (name[1]?.replaceAll("''", "'") ?? name[2])?.toLowerCase()
  if (qualifier !== undefined) {
    if (names.worksheets.includes(qualifier)) scope = qualifier
    else if (qualifier === names.workbookName.toLowerCase()) scope = ''
    else return unsupported()
  }
  const key = name[3]!.toLowerCase()
  if (!names.byScope.get(scope)?.has(key)) scope = ''
  const definition = names.byScope.get(scope)?.get(key)
  if (definition === undefined) return
  return { key, scope, source: unescapeXml(definition).trim().replace(/^=/, '').trim() }
}

/** Excel unions enumerate each one-dimensional area in formula order. A comma
 * inside a quoted worksheet name is part of that name. */
function formulaVectors(formula: string, names?: ChartDefinedNames): Vector[] {
  let source = unescapeXml(formula).trim()
  let scope = ''
  const visited = new Set<string>()
  while (names) {
    const definition = chartDefinedName(source, scope, names)
    if (!definition) break
    scope = definition.scope
    const identity = JSON.stringify([scope, definition.key])
    if (visited.has(identity)) return unsupported()
    visited.add(identity)
    source = definition.source
  }
  const mapped =
    (source.includes('[') ? names?.tableReference(source) : undefined) ??
    names?.dynamicReference(source, scope)
  if (mapped) source = mapped
  if (source.startsWith('(') && source.endsWith(')')) source = source.slice(1, -1)
  const reference =
    /\s*(?:(?:'((?:[^']|'')+)'|([^'!,\s()[\]:]+))!)?(\$?[A-Z]{1,3})(\$?[1-9]\d{0,6})(?::(\$?[A-Z]{1,3})(\$?[1-9]\d{0,6}))?\s*/iy
  const vectors: Vector[] = []
  let sheet: string | undefined
  let sheetToken = ''
  for (;;) {
    const match = reference.exec(source)
    if (!match) return unsupported()
    sheet = match[1]?.replaceAll("''", "'") ?? match[2] ?? sheet
    sheetToken = match[1] !== undefined ? "'" + match[1] + "'" : (match[2] ?? sheetToken)
    if (!sheet || /[[\]:\\/?*]/.test(sheet)) return unsupported()
    if (
      visited.size &&
      match.slice(3, 7).some((part) => part !== undefined && !part.startsWith('$'))
    )
      throw new Error(
        'A relative defined name cannot locate chart data without an active workbook cell.',
      )
    const row = Number(match[4]!.replace('$', ''))
    const column = columnNumber(match[3]!.replace('$', '').toUpperCase())
    const lastRow = match[6] ? Number(match[6].replace('$', '')) : row
    const lastColumn = match[5] ? columnNumber(match[5].replace('$', '').toUpperCase()) : column
    checkPosition(row, column)
    checkPosition(lastRow, lastColumn)
    if (lastRow < row || lastColumn < column || (row !== lastRow && column !== lastColumn))
      return unsupported()
    vectors.push({
      sheet: sheet.toLowerCase(),
      sheetToken,
      fixedSource: visited.size > 0 || mapped !== undefined,
      row,
      column,
      horizontal: column !== lastColumn,
      length: lastColumn - column + lastRow - row + 1,
    })
    if (reference.lastIndex === source.length) return vectors
    if (source[reference.lastIndex++] !== ',') return unsupported()
  }
}

function vectorFormula(areas: Vector[]): string {
  const parts = areas.map((area) => {
    const start = '$' + columnLetters(area.column) + '$' + area.row
    const endCol = area.column + (area.horizontal ? area.length - 1 : 0)
    const endRow = area.row + (area.horizontal ? 0 : area.length - 1)
    checkPosition(endRow, endCol)
    return (
      area.sheetToken +
      '!' +
      start +
      (area.length === 1 ? '' : ':$' + columnLetters(endCol) + '$' + endRow)
    )
  })
  return escapeXmlText(parts.length === 1 ? parts[0]! : '(' + parts.join(',') + ')')
}

/** A translated rectangular template can grow into unoccupied cells. */
function gridOrigin(actual: string[], expected: string[]) {
  const reference = /^('(?:[^']|'')+'|[^'!\s,()[\]:]+)!\$?([A-Z]+)\$?(\d+)(?::\$?[A-Z]+\$?\d+)?$/
  const first = reference.exec(actual[0] ?? '')
  const template = reference.exec(expected[0] ?? '')
  if (!first || !template || actual.length !== expected.length) return
  const sheet = first[1]!
  const rowOffset = Number(first[3]) - Number(template[3])
  const columnOffset = columnNumber(first[2]!) - columnNumber(template[2]!)
  if (rowOffset < 0 || columnOffset < 0) return
  const translate = (formula: string) =>
    sheet +
    '!' +
    formula.slice('Sheet1!'.length).replace(/\$([A-Z]+)\$(\d+)/g, (_, col: string, row: string) => {
      const r = Number(row) + rowOffset
      const c = columnNumber(col) + columnOffset
      checkPosition(r, c)
      return '$' + columnLetters(c) + '$' + r
    })
  if (
    !expected.every(
      (f, i) =>
        actual[i]!.startsWith(sheet + '!') &&
        translate(f).replaceAll('$', '') === actual[i]!.replaceAll('$', ''),
    )
  )
    return
  return { sheet: formulaVectors(actual[0]!)[0]!.sheet, rowOffset, columnOffset, translate }
}

export function chartWorkbookEdits(
  before: ChartWorkbookData,
  after: ChartWorkbookData,
  actual: string[],
  expected: string[],
  next: string[],
  names: ChartDefinedNames,
  allowGrid: boolean,
): { sheets: Map<string, ChartSheetChanges>; formulas: string[] } {
  const sheets = new Map<string, ChartSheetChanges>()
  function write(
    sheet: string,
    row: number,
    col: number,
    value: ChartCellValue,
    occupiedByChart: boolean,
  ) {
    let rows = sheets.get(sheet)
    if (!rows) sheets.set(sheet, (rows = new Map()))
    let cells = rows.get(row)
    if (!cells) rows.set(row, (cells = new Map()))
    cells.set(col, { value, occupiedByChart })
  }

  const origin = allowGrid ? gridOrigin(actual, expected) : undefined
  if (origin) {
    const lastRow = Math.max(before.categories.length, after.categories.length) + 1
    const lastCol = Math.max(before.series.length, after.series.length) + 1
    checkPosition(lastRow + origin.rowOffset, lastCol + origin.columnOffset)
    for (let row = 1; row <= lastRow; row++) {
      for (let col = 1; col <= lastCol; col++) {
        const value = cellValue(after, row, col)
        const wasInRange = row <= before.categories.length + 1 && col <= before.series.length + 1
        const inRange = row <= after.categories.length + 1 && col <= after.series.length + 1
        if (value !== cellValue(before, row, col) || (inRange && !wasInRange)) {
          write(origin.sheet, row + origin.rowOffset, col + origin.columnOffset, value, wasInRange)
        }
      }
    }
    return {
      sheets,
      formulas: next.map((f, i) => (f === expected[i] ? actual[i]! : origin.translate(f))),
    }
  }

  if (
    actual.length !== expected.length ||
    next.length !== expected.length ||
    before.series.length !== after.series.length
  )
    return unsupported()
  const desired = new Map<string, ChartCellValue>()
  const formulas = expected.map((formula, i) => {
    const template = formulaVectors(formula)[0]!
    const nextTemplate = formulaVectors(next[i]!)[0]!
    if (template.row !== nextTemplate.row || template.column !== nextTemplate.column)
      return unsupported()
    const areas = formulaVectors(actual[i]!, names)
    if (areas.reduce((sum, area) => sum + area.length, 0) !== template.length) return unsupported()
    const delta = nextTemplate.length - template.length
    const last = areas[areas.length - 1]!
    if (delta && (last.fixedSource || (delta > 0 && last.length === 1))) return unsupported()
    if (delta > 0) last.length += delta
    let index = 0
    const kept: Vector[] = []
    for (const area of areas) {
      const length = Math.min(area.length, nextTemplate.length - index)
      if (length > 0) kept.push({ ...area, length })
      for (let point = 0; point < area.length; point++, index++) {
        const row = area.row + (area.horizontal ? 0 : point)
        const col = area.column + (area.horizontal ? point : 0)
        const fromRow = template.row + (template.horizontal ? 0 : index)
        const fromCol = template.column + (template.horizontal ? index : 0)
        const value = cellValue(after, fromRow, fromCol)
        const key = JSON.stringify([area.sheet, row, col])
        if (desired.has(key) && desired.get(key) !== value) return unsupported()
        desired.set(key, value)
        const wasInRange = index < template.length
        if (value !== cellValue(before, fromRow, fromCol) || !wasInRange)
          write(area.sheet, row, col, value, wasInRange)
      }
    }
    return delta ? vectorFormula(kept) : actual[i]!
  })
  return { sheets, formulas }
}
