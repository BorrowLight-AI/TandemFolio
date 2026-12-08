/** Look up a chart's source cells through relationships in its embedded XLSX. */
import { strFromU8 } from 'fflate'
import { unescapeXml } from './notes'
import { parseRelationships, relsPathFor, resolveTarget, type Relationship } from './zip'
import { dynamicChartReference, type ChartArea } from './chart-workbook-dynamic'
import {
  chartDefinedName,
  columnLetters,
  columnNumber,
  type ChartDefinedNames,
  type ChartSheetChanges,
} from './chart-workbook-ranges'

export function attribute(tag: string, name: string): string | undefined {
  return new RegExp('\\s' + name + '\\s*=\\s*(["\'])(.*?)\\1').exec(tag)?.[2]
}

function relationshipTarget(link: Relationship | undefined, owner: string, kind: string) {
  if (link?.type.endsWith('/' + kind) && link.targetMode !== 'External' && link.target)
    return resolveTarget(owner, link.target)
}

interface TableSource {
  sheet: string
  firstRow: number
  lastRow: number
  firstColumn: number
  columns: string[]
  calculatedColumns: Set<number>
  headers: number
  totals: number
}

function worksheetTables(parts: Record<string, Uint8Array>, sheets: Map<string, string>) {
  const byName = new Map<string, TableSource | null>()
  const bySheet = new Map<string, TableSource[]>()
  for (const [sheet, path] of sheets) {
    const rels = parts[relsPathFor(path)]
    if (!rels) continue
    const links = parseRelationships(strFromU8(rels))
    if (![...links.values()].some((link) => link.type.endsWith('/table'))) continue
    const xml = parts[path] && strFromU8(parts[path]!)
    const list = xml && /<tableParts\b[^>]*>([\s\S]*?)<\/tableParts>/.exec(xml)?.[1]
    for (const [item] of (list || '').matchAll(/<tablePart\s[^>]*>/g)) {
      const id = attribute(item, 'r:id')
      const part = id && relationshipTarget(links.get(id), path, 'table')
      if (!part || !parts[part]) continue
      const table = strFromU8(parts[part]!)
      const tag = /<table\s[^>]*>/.exec(table)?.[0] ?? ''
      const name = unescapeXml(
        attribute(tag, 'displayName') ?? attribute(tag, 'name') ?? '',
      ).toLowerCase()
      const bounds = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(attribute(tag, 'ref') ?? '')
      const columnList = /<tableColumns\b[^>]*>([\s\S]*?)<\/tableColumns>/.exec(table)?.[1] ?? ''
      const entries = [
        ...columnList.matchAll(/(<tableColumn\s[^>]*?)(?:\/>|>([\s\S]*?)<\/tableColumn>)/g),
      ]
      const columns = entries.map(([, col]) =>
        unescapeXml(attribute(col!, 'name') ?? '').toLowerCase(),
      )
      const calculatedColumns = new Set<number>()
      entries.forEach(([, , body], index) => {
        if (body && /<calculatedColumnFormula\b/.test(body)) calculatedColumns.add(index)
      })
      const headers = Number(attribute(tag, 'headerRowCount') ?? 1)
      const totals = Number(attribute(tag, 'totalsRowCount') ?? 0)
      if (!name) continue
      if (
        !bounds ||
        columns.length !== columnNumber(bounds[3]!) - columnNumber(bounds[1]!) + 1 ||
        columns.includes('') ||
        new Set(columns).size !== columns.length ||
        ![0, 1].includes(headers) ||
        ![0, 1].includes(totals)
      ) {
        byName.set(name, null)
        continue
      }
      const source = {
        sheet,
        firstRow: Number(bounds[2]),
        lastRow: Number(bounds[4]),
        firstColumn: columnNumber(bounds[1]!),
        columns,
        calculatedColumns,
        headers,
        totals,
      }
      byName.set(name, byName.has(name) ? null : source)
      const onSheet = bySheet.get(sheet) ?? []
      onSheet.push(source)
      bySheet.set(sheet, onSheet)
    }
  }
  return { byName, bySheet }
}

function checkTableWrites(tables: TableSource[], changes: ChartSheetChanges) {
  for (const table of tables) {
    for (const [row, cells] of changes) {
      if (row < table.firstRow || row > table.lastRow) continue
      for (const column of cells.keys()) {
        const index = column - table.firstColumn
        if (index < 0 || index >= table.columns.length) continue
        if (
          (table.headers && row === table.firstRow) ||
          (table.totals && row === table.lastRow) ||
          table.calculatedColumns.has(index)
        )
          throw new Error(
            'Editing a table header, totals row or calculated column requires changing the native workbook table.',
          )
      }
    }
  }
}

function tableReference(
  source: string,
  tables: Map<string, TableSource | null>,
): string | undefined {
  const match =
    /^(?:(?:'((?:[^']|'')+)'|([^'!,\s()[\]:]+))!)?([_\p{L}\\][\p{L}\p{N}_.\\]*)\[(.*)\]$/u.exec(
      source,
    )
  if (!match) return
  const table = tables.get(match[3]!.toLowerCase())
  const sheet = (match[1]?.replaceAll("''", "'") ?? match[2])?.toLowerCase()
  if (!table || (sheet !== undefined && table.sheet !== sheet)) return
  const spec = match[4]!
  const sectionOnly = /^(#Data|#Headers|#Totals|#All)$/i.test(spec)
  const nested =
    /^(?:\[(#Data|#Headers|#Totals|#All)\],\s*)?\[((?:'[\[\]'#@]|[^\[\]'])+)\](?:\s*:\s*\[((?:'[\[\]'#@]|[^\[\]'])+)\])?$/i.exec(
      spec,
    )
  const indexOf = (column: string) => {
    if (!/^(?:'[\[\]'#@]|[^\[\]'])+$/.test(column) || /^[#@]/.test(column)) return -1
    return table.columns.indexOf(column.replace(/'([\[\]'#@])/g, '$1').toLowerCase())
  }
  const startColumn = sectionOnly ? 0 : indexOf(nested?.[2] ?? spec)
  const endColumn = sectionOnly
    ? table.columns.length - 1
    : nested?.[3]
      ? indexOf(nested[3])
      : startColumn
  if (startColumn < 0 || endColumn < startColumn) return
  const section = (sectionOnly ? spec : (nested?.[1] ?? '#Data')).toLowerCase()
  let first = table.firstRow,
    last = table.lastRow
  if (section === '#data') {
    first += table.headers
    last -= table.totals
  }
  if (section === '#headers') last = first + table.headers - 1
  if (section === '#totals') first = last - table.totals + 1
  if (first > last) return
  const start = '$' + columnLetters(table.firstColumn + startColumn) + '$' + first
  const end = '$' + columnLetters(table.firstColumn + endColumn) + '$' + last
  return "'" + table.sheet.replaceAll("'", "''") + "'!" + start + (start === end ? '' : ':' + end)
}

function readOccupiedCells(xml: string) {
  const data = /<sheetData\b[^>]*>([\s\S]*?)<\/sheetData>/.exec(xml)?.[1] ?? ''
  const cells = []
  for (const [, tag, body] of data.matchAll(/(<c\s[^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
    if (!body) continue
    const type = attribute(tag!, 't') ?? 'n'
    const formula = /<f\b/.test(body)
    const raw = /<v\b[^>]*?(?:\/>|>([^<]*)<\/v>)/.exec(body)
    const value = raw ? (raw[1] ?? '') : undefined
    if (
      !formula &&
      !(type === 'inlineStr' && /<is\b/.test(body)) &&
      !(type === 'str' && raw) &&
      !value?.trim()
    )
      continue
    const address = /^([A-Z]+)([1-9]\d*)$/.exec(attribute(tag!, 'r') ?? '')
    if (!address) throw new Error('Cannot locate a cell used by a dynamic chart data range.')
    cells.push({
      row: Number(address[2]),
      column: columnNumber(address[1]!),
      type,
      body,
      formula,
      value,
    })
  }
  return cells
}

function stringText(item: string) {
  const runs = item.replace(/<rPh\b[^>]*?(?:\/>|>[\s\S]*?<\/rPh>)/g, '')
  return [...runs.matchAll(/<t\b[^>]*?(?:\/>|>([\s\S]*?)<\/t>)/g)]
    .map(([, text]) => unescapeXml(text ?? ''))
    .join('')
}

export function readChartSources(parts: Record<string, Uint8Array>, workbookName: string) {
  const path = 'xl/workbook.xml'
  const book = strFromU8(parts[path]!)
  const links = parseRelationships(strFromU8(parts[relsPathFor(path)]!))
  const sheets = new Map<string, string>()
  const worksheets = [...book.matchAll(/<sheet\s[^>]*>/g)].map(([tag]) => {
    const name = unescapeXml(attribute(tag, 'name') ?? '').toLowerCase()
    const id = attribute(tag, 'r:id')
    const target = id && relationshipTarget(links.get(id), path, 'worksheet')
    if (target && parts[target]) sheets.set(name, target)
    return name
  })
  const byScope: ChartDefinedNames['byScope'] = new Map()
  const definitions = /<definedNames\b[^>]*>([\s\S]*?)<\/definedNames>/.exec(book)?.[1] ?? ''
  for (const [, tag, formula] of definitions.matchAll(
    /(<definedName\b[^>]*>)([^<]*)<\/definedName>/g,
  )) {
    const name = unescapeXml(attribute(tag!, 'name') ?? '').toLowerCase()
    const index = attribute(tag!, 'localSheetId')
    const scope = index === undefined ? '' : worksheets[Number(index)]
    if (!name || scope === undefined) continue
    let scoped = byScope.get(scope)
    if (!scoped) byScope.set(scope, (scoped = new Map()))
    scoped.set(name, formula!)
  }
  let tables: ReturnType<typeof worksheetTables> | undefined
  const nativeTables = () => (tables ??= worksheetTables(parts, sheets))
  const table = (source: string) => tableReference(source, nativeTables().byName)
  const cachedCells = new Map<string, ReturnType<typeof readOccupiedCells>>()
  const occupied = (sheet: string) => {
    let cells = cachedCells.get(sheet)
    if (!cells) {
      cells = readOccupiedCells(strFromU8(parts[sheets.get(sheet)!]!))
      cachedCells.set(sheet, cells)
    }
    return cells
  }
  const sharedStringsPath = relationshipTarget(
    [...links.values()].find(
      (link) => link.type.endsWith('/sharedStrings') && link.targetMode !== 'External',
    ),
    path,
    'sharedStrings',
  )
  let strings: string[] | undefined
  const cellValue = (area: ChartArea) => {
    if (area.top !== area.bottom || area.left !== area.right) return
    const cell = occupied(area.sheet).find((c) => c.row === area.top && c.column === area.left)
    if (!cell || cell.formula) return
    if (cell.type === 'inlineStr') return stringText(cell.body)
    const raw = cell.value
    if (raw === undefined) return
    if (cell.type === 'str') return unescapeXml(raw)
    if (cell.type === 'n' && raw.trim() && Number.isFinite(Number(raw))) return Number(raw)
    if (cell.type === 's' && sharedStringsPath && parts[sharedStringsPath] && /^\d+$/.test(raw)) {
      strings ??= [
        ...strFromU8(parts[sharedStringsPath]!).matchAll(/<si\b[^>]*?(?:\/>|>([\s\S]*?)<\/si>)/g),
      ].map(([, item]) => stringText(item ?? ''))
      return strings[Number(raw)]
    }
  }
  const count = (area: ChartArea, numeric: boolean) => {
    let value = 0
    for (const cell of occupied(area.sheet)) {
      if (
        cell.row < area.top ||
        cell.row > area.bottom ||
        cell.column < area.left ||
        cell.column > area.right
      )
        continue
      if (numeric && cell.formula)
        throw new Error('The chart data range depends on a calculated cell.')
      if (
        !numeric ||
        cell.type === 'd' ||
        (cell.type === 'n' && Number.isFinite(Number(cell.value)))
      )
        value++
    }
    return value
  }
  const dynamic = new Map<string, { source: string; scope: string; address: string }>()
  const names: ChartDefinedNames = {
    workbookName,
    worksheets,
    byScope,
    tableReference: table,
    dynamicReference(source, scope) {
      if (!source.includes('(')) return
      const key = JSON.stringify([scope, source])
      const previous = dynamic.get(key)
      if (previous) return previous.address
      const address = dynamicChartReference(source, {
        scope,
        hasSheet: (sheet) => sheets.has(sheet),
        name: (text, inheritedScope) => chartDefinedName(text, inheritedScope, names),
        table,
        count,
        cell: cellValue,
      })
      if (address) dynamic.set(key, { source, scope, address })
      return address
    },
  }
  return {
    names,
    sheets,
    sharedStringsPath,
    checkDynamicReferences() {
      if (!dynamic.size) return
      const staged = readChartSources(parts, workbookName).names
      for (const { source, scope, address } of dynamic.values()) {
        if (staged.dynamicReference(source, scope) !== address)
          throw new Error('The data edit would move or resize its own dynamic chart data range.')
      }
    },
    checkTableWrites: (sheet: string, changes: ChartSheetChanges) =>
      checkTableWrites(nativeTables().bySheet.get(sheet) ?? [], changes),
  }
}
