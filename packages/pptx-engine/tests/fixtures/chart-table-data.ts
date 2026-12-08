import JSZip from 'jszip'
import { escapeXmlText } from '../../src/xml-utils'
import { openPptx, savePptx } from '../../src/index'
import {
  salesAreas,
  salesChart,
  salesChartWithNamedAreas,
  salesWorkbook,
} from './chart-reference-data'

export const tableSheet = 'xl/worksheets/sheet2.xml'
export const tablePart = 'xl/tables/sales-table.xml'
export const salesTableXml =
  '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="3" name="Sales" displayName="Sales" ref="D4:G8" totalsRowCount="1">' +
  '<autoFilter ref="D4:G7"/><tableColumns count="4"><tableColumn id="5" name="Quarter" totalsRowLabel="Total"/>' +
  '<tableColumn id="7" name="North" totalsRowFunction="sum"/><tableColumn id="11" name="South" totalsRowFunction="sum"/>' +
  '<tableColumn id="12" name="Check"/></tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>'

/** A chart with live table columns on its second worksheet and unrelated data on Sheet1. */
export async function salesChartWithTableSources(northSource = 'Sales[North]') {
  const deck = await openPptx(await salesChartWithNamedAreas())
  const book = await JSZip.loadAsync(deck.archive.entries.get(salesWorkbook)!)
  const sheet =
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
  const str = (address: string, value: string) =>
    '<c r="' + address + '" t="inlineStr"><is><t>' + value + '</t></is></c>'
  const row = (index: number, body: string) => '<row r="' + index + '">' + body + '</row>'
  book.file(
    tableSheet,
    sheet +
      '<dimension ref="D4:H8"/><sheetData>' +
      row(
        4,
        str('D4', 'Quarter') +
          str('E4', 'North') +
          str('F4', 'South') +
          str('G4', 'Check') +
          str('H4', "'销售, O''Brien'!E5:E7"),
      ) +
      [4, 5, 6]
        .map((south, i) => {
          const n = i + 5
          return row(
            n,
            str('D' + n, 'Q' + (i + 1)) +
              '<c r="E' +
              n +
              '"><v>' +
              (i + 1) * 10 +
              '</v></c><c r="F' +
              n +
              '"><v>' +
              south +
              '</v></c>' +
              '<c r="G' +
              n +
              '"><f>E' +
              n +
              '+F' +
              n +
              '</f><v>' +
              ((i + 1) * 10 + south) +
              '</v></c>',
          )
        })
        .join('') +
      row(
        8,
        str('D8', 'Total') +
          '<c r="E8"><f>SUBTOTAL(109,Sales[North])</f><v>60</v></c>' +
          '<c r="F8"><f>SUBTOTAL(109,Sales[South])</f><v>15</v></c>',
      ) +
      '</sheetData><tableParts count="1"><tablePart r:id="rId8"/></tableParts></worksheet>',
  )
  book.file(tablePart, salesTableXml)
  book.file(
    'xl/worksheets/_rels/sheet2.xml.rels',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/sales-table.xml"/></Relationships>',
  )
  book.file(
    '[Content_Types].xml',
    (await book.file('[Content_Types].xml')!.async('string')).replace(
      '</Types>',
      '<Override PartName="/' +
        tablePart +
        '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>',
    ),
  )
  book.file(
    'xl/workbook.xml',
    (await book.file('xl/workbook.xml')!.async('string')).replace(salesAreas, () =>
      escapeXmlText(northSource),
    ),
  )
  deck.archive.entries.set(salesWorkbook, await book.generateAsync({ type: 'uint8array' }))
  deck.archive.entries.set(
    salesChart,
    Buffer.from(
      deck.archive
        .readText(salesChart)!
        .replaceAll('Sheet1!$A$2:$A$4', 'Sales[Quarter]')
        .replace('Sheet1!$C$2:$C$4', 'Sales[[#Data],[South]]'),
    ),
  )
  return savePptx(deck)
}
