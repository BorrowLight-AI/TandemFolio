// Modified by TandemFolio contributors for native table edits in the browser package writer.
import { childElements } from './xlsx-style-entries'
import {
  appendChild,
  attribute,
  escapeXml,
  opening,
  partChildren,
  prefix,
  unescapeXml,
} from './xlsx-package-xml'
import { areaToRef, parseRef, type TableArea } from './xlsx-table-add'

export const tableOptions = [
  'headerRow',
  'totalsRow',
  'bandedRows',
  'bandedColumns',
  'firstColumn',
  'lastColumn',
  'filterButton',
] as const
export type TableDesign = Partial<Record<(typeof tableOptions)[number], boolean | undefined>> & {
  name?: string | undefined
  area?: TableArea | undefined
  columnNames?: string[] | undefined
}

export function validTableName(name: string) {
  return (
    name.length <= 255 &&
    /^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.test(name) &&
    !/^(?:[a-z]{1,3}[0-9]+|r\d*c\d*|r|c)$/i.test(name)
  )
}

/** Change one opening-tag attribute, preserving other attributes and the namespace prefix. */
function attributeEdit(xml: string, key: string, value: string) {
  const tag = opening(xml)
  if (attribute(tag, key) === value) return xml
  const re = new RegExp('\\s' + key + '\\s*=\\s*(?:"[^"]*"|\'[^\']*\')')
  const pair = ' ' + key + '="' + escapeXml(value) + '"'
  const updated = re.test(tag)
    ? tag.replace(re, () => pair)
    : tag.replace(/\/?>$/, (close) => pair + close)
  return updated + xml.slice(tag.length)
}

export function designTableXml(source: string, edit: TableDesign) {
  const root = childElements(source)[0]
  if (!root) throw new Error('Missing table definition.')
  let xml = root.xml
  const tag = opening(xml),
    ns = prefix(root.name)
  const previous = parseRef(attribute(tag, 'ref') ?? '')
  const area = edit.area ?? previous
  const header = edit.headerRow ?? attribute(tag, 'headerRowCount') !== '0'
  const totals = edit.totalsRow ?? Number(attribute(tag, 'totalsRowCount')) > 0
  if (area.endRow - area.startRow + 1 <= Number(header) + Number(totals))
    throw new Error('An Excel table needs at least one data row.')
  if (edit.name !== undefined)
    xml = attributeEdit(attributeEdit(xml, 'name', edit.name), 'displayName', edit.name)
  if (edit.area) xml = attributeEdit(xml, 'ref', areaToRef(area))
  if (edit.headerRow !== undefined) xml = attributeEdit(xml, 'headerRowCount', header ? '1' : '0')
  if (edit.totalsRow !== undefined) {
    xml = attributeEdit(
      attributeEdit(xml, 'totalsRowCount', totals ? '1' : '0'),
      'totalsRowShown',
      totals ? '1' : '0',
    )
  }
  const oldColumns = partChildren(xml, 'tableColumns')[0]
  if (!oldColumns) throw new Error('Missing table column definitions.')
  if (
    area.startColumn !== previous.startColumn ||
    area.endColumn !== previous.endColumn ||
    edit.columnNames
  ) {
    const width = area.endColumn - area.startColumn + 1
    const originals = partChildren(oldColumns.xml, 'tableColumn')
    const names =
      edit.columnNames ??
      Array.from({ length: width }, (_, i) => {
        const column = originals[area.startColumn - previous.startColumn + i]
        return column ? (attribute(opening(column.xml), 'name') ?? '') : 'Column' + (i + 1)
      })
    if (
      names.length !== width ||
      names.some((n) => !n.trim() || n.length > 255) ||
      new Set(names.map((n) => n.toLowerCase())).size !== width
    )
      throw new Error('Each table column needs a unique name.')
    let nextId = Math.max(0, ...originals.map((c) => Number(attribute(opening(c.xml), 'id')) || 0))
    const columns = names.map((name, i) => {
      const old = originals[i + area.startColumn - previous.startColumn]
      return old
        ? attributeEdit(old.xml, 'name', name)
        : '<' + ns + 'tableColumn id="' + ++nextId + '" name="' + escapeXml(name) + '"/>'
    })
    const oldTag = opening(oldColumns.xml)
    const otherChildren = childElements(oldColumns.inner)
      .filter((c) => c.name !== ns + 'tableColumn')
      .map((c) => c.xml)
    const updated =
      attributeEdit(oldTag, 'count', String(width)) +
      columns.join('') +
      otherChildren.join('') +
      '</' +
      oldColumns.name +
      '>'
    xml = xml.replace(oldColumns.xml, () => updated)
  }
  const filter = partChildren(xml, 'autoFilter')[0]
  const showFilter = header && (edit.filterButton ?? (edit.headerRow === true || Boolean(filter)))
  const ref = areaToRef({ ...area, endRow: area.endRow - Number(totals) })
  if (!showFilter && filter) xml = xml.replace(filter.xml, '')
  if (showFilter) {
    const fresh = '<' + ns + 'autoFilter ref="' + ref + '"/>'
    if (filter) {
      const updated =
        area.startColumn === previous.startColumn && area.endColumn === previous.endColumn
          ? attributeEdit(filter.xml, 'ref', ref)
          : fresh
      xml = xml.replace(filter.xml, () => updated)
    } else xml = xml.replace(opening(xml), (first) => first + fresh)
  }
  const style = partChildren(xml, 'tableStyleInfo')[0]
  let styleXml = style?.xml ?? '<' + ns + 'tableStyleInfo/>'
  for (const [key, attr] of [
    ['bandedRows', 'showRowStripes'],
    ['bandedColumns', 'showColumnStripes'],
    ['firstColumn', 'showFirstColumn'],
    ['lastColumn', 'showLastColumn'],
  ] as const) {
    if (edit[key] !== undefined) styleXml = attributeEdit(styleXml, attr, edit[key] ? '1' : '0')
  }
  if (style) xml = xml.replace(style.xml, () => styleXml)
  else if (styleXml !== '<' + ns + 'tableStyleInfo/>') xml = appendChild(xml, () => styleXml)
  return source.replace(root.xml, () => xml)
}

/** Keep string constants, sheet qualifiers, external tables and bracketed column names verbatim. */
export function renameTableReferences(formula: string, from: string, to: string) {
  const tokens =
    /"(?:[^"]|"")*"|'(?:[^']|'')*'|\[(?:[^\[\]]|\[[^\]]*\])*\]|[\p{L}_\\][\p{L}\p{N}_.\\]*/gu
  return formula.replace(tokens, (token, at: number) =>
    token.toLowerCase() === from.toLowerCase() &&
    formula[at + token.length] === '[' &&
    formula[at - 1] !== ']'
      ? to
      : token,
  )
}

/** A worksheet-source relationship identifies an external workbook. */
export function renamePivotTableSource(xml: string, from: string, to: string) {
  return xml.replace(/<(?:[\w.-]+:)?worksheetSource(?=[\s/>])[^>]*>/g, tag => {
    if (/\s[\w.-]+:id\s*=/.test(tag) || attribute(tag,'name')?.toLowerCase() !== from.toLowerCase()) return tag
    return attributeEdit(tag,'name',to)
  })
}

export function renameTableInPart(xml: string, from: string, to: string) {
  return xml.replace(
    /(<((?:[\w.-]+:)?(?:f|definedName|calculatedColumnFormula|totalsRowFormula|formula[12]?))(?=[\s>])[^>]*>)([^<]*)(<\/\2>)/g,
    (all, start: string, _name: string, raw: string, end: string) => {
      const formula = unescapeXml(raw),
        updated = renameTableReferences(formula, from, to)
      return updated === formula
        ? all
        : start + updated.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;') + end
    },
  )
}
