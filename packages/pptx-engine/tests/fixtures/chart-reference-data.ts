import JSZip from 'jszip'
import { addChart, createBlankPptx, openPptx, savePptx } from '../../src/index'

export const salesReference = "'销售, O''Brien'!Revenue"
export const salesAreas = "('销售, O''Brien'!$D$2:$E$2,Sheet1!$B$4)"
export const salesWorkbook = 'ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx'
export const salesChart = 'ppt/charts/chart1.xml'

/** A worksheet-scoped Revenue name shadows a workbook name for a different column. */
export async function salesChartWithNamedAreas() {
  const deck = await openPptx(await createBlankPptx())
  addChart(deck, 0, {
    kind: 'bar',
    categories: ['Q1', 'Q2', 'Q3'],
    series: [
      { name: 'North', values: [10, 20, 30] },
      { name: 'South', values: [4, 5, 6] },
    ],
    offset: { x: 250000, y: 250000, cx: 5500000, cy: 3500000 },
  })
  deck.archive.entries.set(
    salesChart,
    Buffer.from(
      deck.archive.readText(salesChart)!.replace('Sheet1!$B$2:$B$4', () => salesReference),
    ),
  )
  const book = await JSZip.loadAsync(deck.archive.entries.get(salesWorkbook)!)
  const workbookPath = 'xl/workbook.xml'
  book.file(
    workbookPath,
    (await book.file(workbookPath)!.async('string')).replace(
      '</sheets>',
      '<sheet name="销售, O\'Brien" sheetId="2" r:id="rId3"/></sheets>' +
        '<definedNames><definedName name="Revenue">Sheet1!$C$2:$C$4</definedName>' +
        '<definedName name="Revenue" localSheetId="1">' +
        salesAreas +
        '</definedName></definedNames>',
    ),
  )
  const rels = 'xl/_rels/workbook.xml.rels'
  book.file(
    rels,
    (await book.file(rels)!.async('string')).replace(
      '</Relationships>',
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>',
    ),
  )
  book.file(
    '[Content_Types].xml',
    (await book.file('[Content_Types].xml')!.async('string')).replace(
      '</Types>',
      '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
    ),
  )
  book.file(
    'xl/worksheets/sheet2.xml',
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="D2:F2"/>' +
      '<sheetData><row r="2"><c r="D2"><v>10</v></c><c r="E2"><v>20</v></c>' +
      '<c r="F2"><f>SUM(D2:E2)</f><v>30</v></c></row></sheetData></worksheet>',
  )
  deck.archive.entries.set(salesWorkbook, await book.generateAsync({ type: 'uint8array' }))
  return savePptx(deck)
}
