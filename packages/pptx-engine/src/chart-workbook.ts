/**
 * Modified by TandemFolio contributors for browser-hosted chart workbooks.
 * The workbook embedded beside a chart part, which PowerPoint and Word open for
 * "Edit Data": one Sheet1 with the categories in column A and one column per
 * series from B, the cells the chart's c:f references point at.
 *
 *   A1        | B1 (ser 0 name) | C1 (ser 1 name) ...
 *   A2 (cat0) | B2 (val 0,0)    | C2 (val 1,0)   ...
 */
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { escapeXmlText } from './xml-utils'
import { attribute, readChartSources } from './chart-workbook-source'
import {
  chartWorkbookEdits,
  columnLetters,
  columnNumber,
  type ChartSheetChanges,
} from './chart-workbook-ranges'

export const CHART_WORKBOOK_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package'
export const XLSX_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'

// Series data columns start at B (column A holds the categories):
// 0 → B … 24 → Z, 25 → AA, 26 → AB, … (plain charCode arithmetic breaks past Z).
export const colLetter = (i: number): string => columnLetters(i + 2)

export interface ChartWorkbookData {
  categories: string[]
  series: Array<{ name: string; values: (number | null | undefined)[] }>
  /** A scatter chart's X values or numeric category cells, in worksheet order. */
  xValues?: (number | null)[]
}

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

/** The workbook's parts, by path inside the xlsx package. */
export function chartWorkbookParts({
  categories,
  series,
  xValues,
}: ChartWorkbookData): Record<string, string> {
  const strings: string[] = []
  const indices = new Map<string, number>()
  let stringCount = 0
  const si = (s: string): number => {
    stringCount++
    const idx = indices.get(s)
    if (idx !== undefined) return idx
    indices.set(s, strings.length)
    strings.push(s)
    return strings.length - 1
  }

  const headerCells = [`<c r="A1" t="s"><v>${si('')}</v></c>`]
  series.forEach((ser, j) => {
    headerCells.push(`<c r="${colLetter(j)}1" t="s"><v>${si(ser.name)}</v></c>`)
  })
  const dataRows = categories.map((category, i) => {
    const rowNum = i + 2
    const x = xValues?.[i]
    const cells = [
      x === null
        ? ''
        : x !== undefined
          ? `<c r="A${rowNum}"><v>${x}</v></c>`
          : `<c r="A${rowNum}" t="s"><v>${si(category)}</v></c>`,
    ]
    series.forEach((ser, j) => {
      const val = ser.values[i]
      if (val != null && Number.isFinite(val)) {
        cells.push(`<c r="${colLetter(j)}${rowNum}"><v>${val}</v></c>`)
      }
    })
    return `<row r="${rowNum}">${cells.join('')}</row>`
  })

  return {
    '[Content_Types].xml':
      XML_DECL +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' +
      '</Types>',
    '_rels/.rels':
      XML_DECL +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>',
    'xl/workbook.xml':
      XML_DECL +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>' +
      '</workbook>',
    'xl/_rels/workbook.xml.rels':
      XML_DECL +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>' +
      '</Relationships>',
    'xl/worksheets/sheet1.xml':
      XML_DECL +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      `<sheetData><row r="1">${headerCells.join('')}</row>${dataRows.join('')}</sheetData>` +
      '</worksheet>',
    'xl/sharedStrings.xml':
      XML_DECL +
      `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${stringCount}" uniqueCount="${strings.length}">` +
      strings.map((s) => `<si><t xml:space="preserve">${escapeXmlText(s)}</t></si>`).join('') +
      '</sst>',
  }
}

export function chartWorkbookXlsx(data: ChartWorkbookData): Uint8Array {
  const parts = Object.entries(chartWorkbookParts(data)).map(([name, xml]) => [name, strToU8(xml)])
  return zipSync(Object.fromEntries(parts), { level: 0, mtime: new Date(1980, 0, 1) })
}

/** Merge changed cells or rows in numeric order, leaving their siblings' XML alone. */
function patchIndexed<T>(
  xml: string,
  pattern: RegExp,
  changes: Map<number, T>,
  ordinal: (open: string) => number,
  render: (key: number, value: T, existing: string) => string,
): string {
  const pending = [...changes.keys()].sort((a, b) => a - b)
  let index = 0
  const insertBefore = (end: number) => {
    let result = ''
    while (index < pending.length && pending[index]! < end) {
      const key = pending[index++]!
      result += render(key, changes.get(key)!, '')
    }
    return result
  }
  let previous = 0
  let lastEnd = 0
  const result = xml.replace(pattern, (existing, open: string, offset: number) => {
    lastEnd = offset + existing.length
    const key = ordinal(open)
    if (!Number.isSafeInteger(key) || key <= previous)
      throw new Error('Unsupported chart workbook cell ordering.')
    previous = key
    const additions = insertBefore(key)
    if (pending[index] !== key) return additions + existing
    index++
    return additions + render(key, changes.get(key)!, existing)
  })
  const tail = insertBefore(Infinity)
  const suffix = xml.length - lastEnd
  return suffix ? result.slice(0, -suffix) + tail + result.slice(-suffix) : result + tail
}

function patchWorksheet(xml: string, changes: ChartSheetChanges) {
  if (!/<sheetData\b[^>]*>[\s\S]*?<\/sheetData>/.test(xml))
    throw new Error('Unsupported chart data worksheet.')
  for (const [tag] of xml.matchAll(/<(?:mergeCell|f)\s[^>]*>/g)) {
    const bounds = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(attribute(tag, 'ref') ?? '')
    if (!bounds) continue
    const minCol = columnNumber(bounds[1]!)
    const maxCol = columnNumber(bounds[3]!)
    for (const [row, cells] of changes) {
      if (row < Number(bounds[2]) || row > Number(bounds[4])) continue
      if ([...cells.keys()].some((col) => minCol <= col && col <= maxCol)) {
        throw new Error('The chart edit would overwrite a merged cell or a multi-cell formula.')
      }
    }
  }
  let sharedStringsChanged = false
  const updated = xml.replace(
    /(<sheetData\b[^>]*>)([\s\S]*?)(<\/sheetData>)/,
    (_, head, rows: string, end) => {
      const content = patchIndexed(
        rows,
        /(<row\b[^>]*?)(?:\/>|>[\s\S]*?<\/row>)/g,
        changes,
        (open) => Number(attribute(open, 'r')),
        (row, cells, existing) => {
          const open = existing.match(/^<row\b[^>]*?(?=\/?>)/)?.[0] ?? `<row r="${row}"`
          const body = existing.includes('</row>')
            ? existing.slice(existing.indexOf('>') + 1, -6)
            : ''
          const patched = patchIndexed(
            body,
            /(<c\b[^>]*?)(?:\/>|>[\s\S]*?<\/c>)/g,
            cells,
            (tag) => {
              const ref = /^([A-Z]+)(\d+)$/.exec(attribute(tag, 'r') ?? '')
              return ref && Number(ref[2]) === row ? columnNumber(ref[1]!) : NaN
            },
            (col, edit, cell) => {
              if (cell && !edit.occupiedByChart)
                throw new Error('The expanded chart range would overwrite another workbook cell.')
              const { value } = edit
              if (!cell && value === undefined) return ''
              const open =
                cell.match(/^<c\b[^>]*?(?=\/?>)/)?.[0] ?? `<c r="${colLetter(col - 2)}${row}"`
              if (attribute(open, 't') === 's') sharedStringsChanged = true
              const attrs = open.replace(/\s+t\s*=\s*(["']).*?\1/, '')
              const ext = cell.match(/<extLst\b[\s\S]*?<\/extLst>/)?.[0] ?? ''
              if (value === undefined) return ext ? attrs + '>' + ext + '</c>' : attrs + '/>'
              return typeof value === 'number'
                ? attrs + '><v>' + value + '</v>' + ext + '</c>'
                : attrs +
                    ' t="inlineStr"><is><t xml:space="preserve">' +
                    escapeXmlText(value) +
                    '</t></is>' +
                    ext +
                    '</c>'
            },
          )
          return open + '>' + patched + '</row>'
        },
      )
      return head + content + end
    },
  )
  const sheetXml = updated.replace(/<dimension\b[^>]*\/>/, (tag) => {
    const range = attribute(tag, 'ref') ?? ''
    const bounds = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(range)
    if (!bounds) return tag
    let firstCol = columnNumber(bounds[1]!)
    let firstRow = Number(bounds[2])
    let lastCol = columnNumber(bounds[3] ?? bounds[1]!)
    let lastRow = Number(bounds[4] ?? bounds[2])
    for (const [row, cells] of changes) {
      for (const [col, edit] of cells) {
        if (edit.value === undefined) continue
        firstCol = Math.min(firstCol, col)
        lastCol = Math.max(lastCol, col)
        firstRow = Math.min(firstRow, row)
        lastRow = Math.max(lastRow, row)
      }
    }
    if (
      firstCol === columnNumber(bounds[1]!) &&
      firstRow === Number(bounds[2]) &&
      lastCol === columnNumber(bounds[3] ?? bounds[1]!) &&
      lastRow === Number(bounds[4] ?? bounds[2])
    )
      return tag
    return tag.replace(
      /(\sref\s*=\s*)(["']).*?\2/,
      (_, key, quote) =>
        key +
        quote +
        columnLetters(firstCol) +
        firstRow +
        ':' +
        columnLetters(lastCol) +
        lastRow +
        quote,
    )
  })
  return { sheetXml, sharedStringsChanged }
}

/** Prepare all workbook and chart references before the owner mutates either part. */
export function patchChartWorkbook(
  bytes: Uint8Array,
  before: ChartWorkbookData,
  after: ChartWorkbookData,
  actual: string[],
  expected: string[],
  next: string[],
  workbookName: string,
  allowGrid: boolean,
): { bytes: Uint8Array; formulas: string[] } {
  const parts = unzipSync(bytes)
  const sources = readChartSources(parts, workbookName)
  const { sheets, formulas } = chartWorkbookEdits(
    before,
    after,
    actual,
    expected,
    next,
    sources.names,
    allowGrid,
  )
  if (!sheets.size) return { bytes, formulas }
  let sharedStringsChanged = false
  for (const [name, changes] of sheets) {
    const path = sources.sheets.get(name)
    if (!path || !parts[path]) throw new Error('Cannot locate the chart data worksheet.')
    sources.checkTableWrites(name, changes)
    const updated = patchWorksheet(strFromU8(parts[path]!), changes)
    parts[path] = strToU8(updated.sheetXml)
    if (updated.sharedStringsChanged) sharedStringsChanged = true
  }
  if (sharedStringsChanged) {
    const sstPath = sources.sharedStringsPath
    if (sstPath && parts[sstPath]) {
      parts[sstPath] = strToU8(
        strFromU8(parts[sstPath]!).replace(/<sst\b[^>]*>/, (tag) =>
          tag.replace(/\s+count\s*=\s*(["']).*?\1/, ''),
        ),
      )
    }
  }
  sources.checkDynamicReferences()
  return { bytes: zipSync(parts, { level: 6 }), formulas }
}
