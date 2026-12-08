// Modified by TandemFolio contributors for on-demand browser worksheet indexing.
import { formatAddress, parseAddress, type RangeBounds } from '../domain/cell-address'
import { materializeSharedFormulaGroups } from '../gateway/xlsx-structure'
import type { BrowserCell } from './browser-workbook'

const ROWS_PER_PAGE = 128
const PAGE_CACHE_SIZE = 8
const CELL = /<c\b((?:"[^"]*"|'[^']*'|[^"'>])*?)(?:\/>|>[\s\S]*?<\/c>)/g
const ADDRESS = /\sr\s*=\s*["'](\$?[A-Za-z]+\$?[1-9][0-9]*)["']/
const STYLE = /\ss\s*=\s*["'](\d+)["']/

interface PageSpan {
  start: number
  end: number
}
type Decode = (xml: string) => BrowserCell | null

/** A compact directory over the validated worksheet XML. Cell values stay in their source pages. */
export class WorksheetCellIndex {
  readonly #pages = new Map<number, Map<string, string | BrowserCell>>()
  readonly #overrides = new Map<string, BrowserCell>()
  readonly #formulas: Set<string>
  #formulaOrder: string[] | undefined
  readonly #directory: Map<number, PageSpan[]>
  rowCount: number
  columnCount: number
  maxStyle: number

  private constructor(
    private readonly source: string,
    private readonly decode: Decode,
    directory: Map<number, PageSpan[]>,
    formulas: Set<string>,
    rows: number,
    columns: number,
    maxStyle: number,
  ) {
    this.#directory = directory
    this.#formulas = formulas
    this.rowCount = rows
    this.columnCount = columns
    this.maxStyle = maxStyle
  }

  private static *index(xml: string, decode: Decode) {
    const source = materializeSharedFormulaGroups(
      xml,
      () => true,
      () => false,
      'cached-value',
    )
    const directory = new Map<number, PageSpan[]>()
    const formulas = new Set<string>()
    let rowCount = 0,
      columnCount = 0,
      maxStyle = 0,
      lastPage = -1,
      count = 0
    for (const match of source.matchAll(CELL)) {
      const tag = match[1]!
      const address = ADDRESS.exec(tag)?.[1]?.replaceAll('$', '').toUpperCase()
      if (!address) continue
      const { row, column } = parseAddress(address)
      rowCount = Math.max(rowCount, row + 1)
      columnCount = Math.max(columnCount, column + 1)
      maxStyle = Math.max(maxStyle, Number(STYLE.exec(tag)?.[1] ?? 0))
      if (/<f[\s/>]/.test(match[0])) formulas.add(address)
      const page = Math.floor(row / ROWS_PER_PAGE)
      let spans = directory.get(page)
      if (!spans) directory.set(page, (spans = []))
      const end = match.index + match[0].length
      if (lastPage === page) spans[spans.length - 1]!.end = end
      else spans.push({ start: match.index, end })
      lastPage = page
      if (++count % 2048 === 0) yield
    }
    return new WorksheetCellIndex(
      source,
      decode,
      directory,
      formulas,
      rowCount,
      columnCount,
      maxStyle,
    )
  }

  static open(xml: string, decode: Decode): WorksheetCellIndex {
    const scanner = this.index(xml, decode)
    for (;;) {
      const step = scanner.next()
      if (step.done) return step.value
    }
  }

  static async openCooperatively(xml: string, decode: Decode): Promise<WorksheetCellIndex> {
    const scanner = this.index(xml, decode)
    let sliceStart = performance.now()
    for (;;) {
      const step = scanner.next()
      if (step.done) return step.value
      if (performance.now() - sliceStart >= 8) {
        await new Promise((resolve) => setTimeout(resolve, 0))
        sliceStart = performance.now()
      }
    }
  }

  #page(number: number) {
    let page = this.#pages.get(number)
    if (page) return page
    const spans = this.#directory.get(number)
    if (!spans) return
    page = new Map<string, BrowserCell | string>()
    for (const span of spans) {
      for (const m of this.source.slice(span.start, span.end).matchAll(CELL)) {
        const key = ADDRESS.exec(m[1]!)?.[1]?.replaceAll('$', '').toUpperCase()
        if (key) page.set(key, m[0])
      }
    }
    if (this.#pages.size >= PAGE_CACHE_SIZE) this.#pages.delete(this.#pages.keys().next().value!)
    this.#pages.set(number, page)
    return page
  }

  get(address: string) {
    const edited = this.#overrides.get(address)
    if (edited) return edited
    const page = this.#page(Math.floor(parseAddress(address).row / ROWS_PER_PAGE))
    const stored = page?.get(address)
    if (typeof stored !== 'string') return stored
    const cell = this.decode(stored)
    if (cell) page!.set(address, cell)
    return cell ?? undefined
  }

  set(address: string, cell: BrowserCell) {
    this.#overrides.set(address, cell)
    const { row, column } = parseAddress(address)
    this.rowCount = Math.max(this.rowCount, row + 1)
    this.columnCount = Math.max(this.columnCount, column + 1)
    this.maxStyle = Math.max(this.maxStyle, cell.styleIndex ?? 0)
    if (Boolean(cell.formula) !== this.#formulas.has(address)) {
      if (cell.formula) this.#formulas.add(address)
      else this.#formulas.delete(address)
      this.#formulaOrder = undefined
    }
  }

  *formulas(offset = 0, after?: string) {
    this.#formulaOrder ??= Array.from(this.#formulas).sort((a, b) => {
      const first = parseAddress(a)
      const second = parseAddress(b)
      return first.row - second.row || first.column - second.column
    })
    if (after) {
      const cursor = parseAddress(after)
      let end = this.#formulaOrder.length
      while (offset < end) {
        const middle = Math.floor((offset + end) / 2)
        const cell = parseAddress(this.#formulaOrder[middle]!)
        if (cell.row < cursor.row || (cell.row === cursor.row && cell.column <= cursor.column))
          offset = middle + 1
        else end = middle
      }
    }
    for (let index = offset; index < this.#formulaOrder.length; index++) {
      const cell = this.get(this.#formulaOrder[index]!)
      if (cell?.formula) yield { cell, index }
    }
  }

  *range(bounds: RangeBounds) {
    const { startRow, endRow, startColumn, endColumn } = bounds
    const area = (endRow - startRow + 1) * (endColumn - startColumn + 1)
    if (area <= 256) {
      for (let row = startRow; row <= endRow; row++)
        for (let column = startColumn; column <= endColumn; column++) {
          const cell = this.get(formatAddress(row, column))
          if (cell) yield { row, column, cell }
        }
      return
    }
    for (const { address, row, column } of this.storedCells(bounds)) {
      const cell = this.get(address)
      if (cell) yield { row, column, cell }
    }
  }

  /** Enumerate sparse coordinates without decoding values or expanding empty rectangles. */
  *storedCells(bounds?: RangeBounds) {
    const extra = new Set(this.#overrides.keys())
    const within = (row: number, column: number) => !bounds || (
      row >= bounds.startRow && row <= bounds.endRow && column >= bounds.startColumn && column <= bounds.endColumn
    )
    for (const page of this.#directory.keys()) {
      if (bounds && ((page + 1) * ROWS_PER_PAGE <= bounds.startRow || page * ROWS_PER_PAGE > bounds.endRow)) continue
      for (const address of this.#page(page)!.keys()) {
        const { row, column } = parseAddress(address)
        extra.delete(address)
        if (within(row, column)) yield { address, row, column }
      }
    }
    for (const address of extra) {
      const { row, column } = parseAddress(address)
      if (within(row, column)) yield { address, row, column }
    }
  }

  /** Structural Undo shares immutable source spans. Later cell edits replace their prior values. */
  clone() {
    const result = new WorksheetCellIndex(
      this.source,
      this.decode,
      this.#directory,
      new Set(this.#formulas),
      this.rowCount,
      this.columnCount,
      this.maxStyle,
    )
    for (const [address, cell] of this.#overrides) result.#overrides.set(address, cell)
    return result
  }
}
