/** Read a reference-valued formula from the embedded workbook without recalculating its sheets. */
import { columnLetters, columnNumber } from './chart-workbook-ranges'

export interface ChartArea {
  sheet: string
  top: number
  bottom: number
  left: number
  right: number
}

interface ReferenceInputs {
  scope: string
  hasSheet: (sheet: string) => boolean
  name: (source: string, scope: string) => { source: string; scope: string } | undefined
  table: (source: string) => string | undefined
  count: (area: ChartArea, numeric: boolean) => number
  cell: (area: ChartArea) => string | number | undefined
}

function ambiguous(): never {
  throw new Error('Cannot resolve the dynamic chart data range in the embedded workbook.')
}

/** Commas in quoted worksheet names, nested functions or table columns belong to their argument. */
function splitExpression(text: string, separator: string): string[] {
  const parts: string[] = []
  let start = 0,
    parentheses = 0,
    brackets = 0
  let quote = ''
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!
    if (quote) {
      if (ch === quote && text[i + 1] === quote) i++
      else if (ch === quote) quote = ''
    } else if (brackets) {
      if (ch === "'") i++
      else if (ch === '[') brackets++
      else if (ch === ']') brackets--
    } else if (ch === "'" || ch === '"') quote = ch
    else if (ch === '[') brackets++
    else if (ch === '(') parentheses++
    else if (ch === ')') {
      if (--parentheses < 0) return ambiguous()
    } else if (!parentheses && ch === separator) {
      parts.push(text.slice(start, i).trim())
      start = i + 1
    }
  }
  if (quote || parentheses || brackets) return ambiguous()
  parts.push(text.slice(start).trim())
  return parts
}

function checked(area: ChartArea): ChartArea {
  if (
    ![area.top, area.left, area.bottom, area.right].every(Number.isSafeInteger) ||
    area.top < 1 ||
    area.left < 1 ||
    area.bottom < area.top ||
    area.right < area.left ||
    area.bottom > 1048576 ||
    area.right > 16384
  )
    return ambiguous()
  return area
}

function literalRange(source: string, inputs: ReferenceInputs, addressText = false): ChartArea {
  const match =
    /^(?:(?:'((?:[^']|'')+)'|([^'!,\s()[\]:]+))!)?(\$?[A-Z]{1,3})?(\$?[1-9]\d{0,6})?(?::(\$?[A-Z]{1,3})?(\$?[1-9]\d{0,6})?)?$/i.exec(
      source,
    )
  if (!match) return ambiguous()
  const sheet = (match[1]?.replaceAll("''", "'") ?? match[2] ?? inputs.scope).toLowerCase()
  if (!sheet || !inputs.hasSheet(sheet) || /[[\]:\\/?*]/.test(sheet)) return ambiguous()
  const [, , , col, row, endCol, endRow] = match
  if (!addressText && [col, row, endCol, endRow].some((token) => token && !token.startsWith('$')))
    return ambiguous()
  const range = source.includes(':')
  if ((!col && !row) || (range ? !!col !== !!endCol || !!row !== !!endRow : !col || !row))
    return ambiguous()
  const column = (token: string) => columnNumber(token.replace('$', '').toUpperCase())
  const number = (token: string) => Number(token.replace('$', ''))
  return checked({
    sheet,
    top: row ? number(row) : 1,
    left: col ? column(col) : 1,
    bottom: endRow ? number(endRow) : row ? number(row) : 1048576,
    right: endCol ? column(endCol) : col ? column(col) : 16384,
  })
}

export function dynamicChartReference(source: string, inputs: ReferenceInputs): string | undefined {
  const referenceCall = /(?:^|:)\s*(?:OFFSET|INDEX|INDIRECT)\s*\(/i
  if (!referenceCall.test(source)) return
  function integer(text: string, depth: number, scope: string): number {
    if (depth > 24) return ambiguous()
    if (/^[+-]?\d+$/.test(text)) return Number(text)
    const adjusted = /^([\s\S]+)([+-])\s*(\d+)$/.exec(text)
    if (adjusted)
      return (
        integer(adjusted[1]!.trim(), depth + 1, scope) +
        (adjusted[2] === '-' ? -1 : 1) * Number(adjusted[3])
      )
    const count = /^(COUNTA|COUNT|ROWS|COLUMNS)\s*\(([\s\S]+)\)$/i.exec(text)
    if (count) {
      const range = area(count[2]!.trim(), depth + 1, scope)
      switch (count[1]!.toUpperCase()) {
        case 'ROWS':
          return range.bottom - range.top + 1
        case 'COLUMNS':
          return range.right - range.left + 1
        default:
          return inputs.count(range, count[1]!.toUpperCase() === 'COUNT')
      }
    }
    const value = inputs.cell(area(text, depth + 1, scope))
    return typeof value === 'number' && Number.isSafeInteger(value) ? value : ambiguous()
  }
  function area(text: string, depth: number, scope = inputs.scope): ChartArea {
    if (depth > 24) return ambiguous()
    const table = text.includes('[') ? inputs.table(text) : undefined
    if (table) return literalRange(table, inputs)
    const name = inputs.name(text, scope)
    if (name) return area(name.source, depth + 1, name.scope)
    if (!referenceCall.test(text)) return literalRange(text, { ...inputs, scope })
    const endpoints = splitExpression(text, ':')
    if (endpoints.length === 2) {
      const start = area(endpoints[0]!, depth + 1, scope)
      const end = area(endpoints[1]!, depth + 1, start.sheet)
      if (start.sheet !== end.sheet) return ambiguous()
      return checked({
        sheet: start.sheet,
        top: Math.min(start.top, end.top),
        left: Math.min(start.left, end.left),
        bottom: Math.max(start.bottom, end.bottom),
        right: Math.max(start.right, end.right),
      })
    }
    const call = /^(OFFSET|INDEX|INDIRECT)\s*\(([\s\S]*)\)$/i.exec(text)
    if (!call || endpoints.length !== 1) return ambiguous()
    const args = splitExpression(call[2]!, ',')
    if (call[1]!.toUpperCase() === 'INDIRECT') {
      if (args.length > 2 || (args[1] !== undefined && !/^(?:TRUE(?:\(\))?|1)$/i.test(args[1])))
        return ambiguous()
      const quoted = /^"((?:[^"]|"")*)"$/.exec(args[0]!)
      const target = quoted
        ? quoted[1]!.replaceAll('""', '"')
        : inputs.cell(area(args[0]!, depth + 1, scope))
      if (typeof target !== 'string') return ambiguous()
      return literalRange(
        (target.includes('[') && inputs.table(target)) || target,
        { ...inputs, scope },
        true,
      )
    }
    const base = area(args[0]!, depth + 1, scope)
    if (call[1]!.toUpperCase() === 'INDEX') {
      if (args.length < 2 || args.length > 3 || (args.length === 2 && base.left !== base.right))
        return ambiguous()
      const row = args[1] ? integer(args[1], depth + 1, scope) : 0
      const col = args[2] ? integer(args[2], depth + 1, scope) : 0
      if (
        row < 0 ||
        col < 0 ||
        row > base.bottom - base.top + 1 ||
        col > base.right - base.left + 1
      )
        return ambiguous()
      const top = row ? base.top + row - 1 : base.top
      const left = col ? base.left + col - 1 : base.left
      return checked({
        sheet: base.sheet,
        top,
        left,
        bottom: row ? top : base.bottom,
        right: col ? left : base.right,
      })
    }
    if (args.length < 3 || args.length > 5) return ambiguous()
    const top = base.top + integer(args[1]!, depth + 1, scope)
    const left = base.left + integer(args[2]!, depth + 1, scope)
    const height = args[3] ? integer(args[3], depth + 1, scope) : base.bottom - base.top + 1
    const width = args[4] ? integer(args[4], depth + 1, scope) : base.right - base.left + 1
    return checked({
      sheet: base.sheet,
      top,
      left,
      bottom: top + height - 1,
      right: left + width - 1,
    })
  }
  const result = area(source, 0)
  const address = (row: number, col: number) => '$' + columnLetters(col) + '$' + row
  const start = address(result.top, result.left)
  const end = address(result.bottom, result.right)
  return "'" + result.sheet.replaceAll("'", "''") + "'!" + start + (start === end ? '' : ':' + end)
}
