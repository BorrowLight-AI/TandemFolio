import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { editChartElement, getChartElementData, openPptx, savePptx } from '../src/index'
import { salesChart, salesReference, salesWorkbook } from './fixtures/chart-reference-data'
import {
  salesChartWithTableSources,
  salesTableXml,
  tablePart,
  tableSheet,
} from './fixtures/chart-table-data'

describe('PowerPoint chart data from embedded Excel references', () => {
  it('edits categories and series backed by a native Excel table on another worksheet', async () => {
    const deck = await openPptx(await salesChartWithTableSources())
    const original = await JSZip.loadAsync(deck.archive.entries.get(salesWorkbook)!)
    const id = deck.deck.slides[0]!.elements[0]!.id
    expect(
      editChartElement(deck, 0, id, {
        categories: ['Jan', 'Feb', 'Mar'],
        series: [
          { name: 'North', values: [11, 0, 33] },
          { name: 'South', values: [4, null, 6] },
        ],
      }),
    ).toBe(true)
    const saved = await openPptx(await savePptx(deck))
    const back = saved.deck.slides[0]!
    expect(getChartElementData(back, back.elements[0]!.id)?.series[0]?.values).toEqual([11, 0, 33])
    const book = await JSZip.loadAsync(saved.archive.entries.get(salesWorkbook)!)
    const xml = await book.file(tableSheet)!.async('string')
    expect(xml).toContain('<c r="D6" t="inlineStr"><is><t xml:space="preserve">Feb</t>')
    expect(xml).toContain('<c r="E6"><v>0</v></c><c r="F6"/><c r="G6"><f>E6+F6</f>')
    expect(xml).toContain('<c r="E8"><f>SUBTOTAL(109,Sales[North])</f>')
    for (const path of ['xl/workbook.xml', 'xl/worksheets/sheet1.xml', tablePart]) {
      expect(await book.file(path)!.async('string')).toBe(
        await original.file(path)!.async('string'),
      )
    }
    expect(await book.file(tablePart)!.async('string')).toBe(salesTableXml)
    expect(saved.archive.readText(salesChart)).toContain('<c:f>' + salesReference + '</c:f>')
    expect(saved.archive.readText(salesChart)).toContain('<c:f>Sales[[#Data],[South]]</c:f>')
  })

  it('keeps the chart and native table intact when renaming a table column through a linked series name', async () => {
    const deck = await openPptx(await salesChartWithTableSources())
    const chart = deck.archive
      .readText(salesChart)!
      .replace('Sheet1!$B$1', 'Sales[[#Headers],[North]]')
    deck.archive.entries.set(salesChart, Buffer.from(chart))
    const workbook = deck.archive.entries.get(salesWorkbook)!
    const id = deck.deck.slides[0]!.elements[0]!.id
    expect(() =>
      editChartElement(deck, 0, id, {
        series: [
          { name: 'Revised', values: [11, 22, 33] },
          { name: 'South', values: [4, 5, 6] },
        ],
      }),
    ).toThrow(/table (?:header|column)/i)
    expect(deck.archive.entries.get(salesWorkbook)).toEqual(workbook)
    expect(deck.archive.readText(salesChart)).toBe(chart)
  })

  it('updates a named OFFSET whose height counts occupied native table cells and keeps the formula when saved', async () => {
    const formula = "OFFSET('销售, O''Brien'!$D$5,0,1,COUNTA(Sales[Quarter]),1)"
    const deck = await openPptx(await salesChartWithTableSources(formula))
    const id = deck.deck.slides[0]!.elements[0]!.id
    expect(
      editChartElement(deck, 0, id, {
        series: [
          { name: 'North', values: [13, 0, null] },
          { name: 'South', values: [4, 5, 6] },
        ],
      }),
    ).toBe(true)
    const saved = await openPptx(await savePptx(deck))
    const book = await JSZip.loadAsync(saved.archive.entries.get(salesWorkbook)!)
    const xml = await book.file(tableSheet)!.async('string')
    expect(xml).toContain('<c r="E5"><v>13</v></c>')
    expect(xml).toContain('<c r="E6"><v>0</v></c>')
    expect(xml).toContain('<c r="E7"/>')
    expect(await book.file('xl/workbook.xml')!.async('string')).toContain(formula)
    expect(saved.archive.readText(salesChart)).toContain('<c:f>' + salesReference + '</c:f>')
  })

  it('leaves the chart and workbook untouched if clearing a point changes the dynamic range that owns it', async () => {
    const formula = "OFFSET('销售, O''Brien'!$E$5,0,0,COUNT(Sales[North]),1)"
    const deck = await openPptx(await salesChartWithTableSources(formula))
    const chart = deck.archive.readText(salesChart)
    const workbook = deck.archive.entries.get(salesWorkbook)
    const id = deck.deck.slides[0]!.elements[0]!.id
    expect(() =>
      editChartElement(deck, 0, id, {
        series: [
          { name: 'North', values: [13, null, 19] },
          { name: 'South', values: [4, 5, 6] },
        ],
      }),
    ).toThrow(/chart data range/i)
    expect(deck.archive.readText(salesChart)).toBe(chart)
    expect(deck.archive.entries.get(salesWorkbook)).toEqual(workbook)
  })

  it('follows INDEX endpoints from a table and a whole-column count while preserving the original named formula', async () => {
    const formula = "INDEX(Sales[North],1):INDEX(Sales[North],COUNTA('销售, O''Brien'!$D:$D)-2)"
    const deck = await openPptx(await salesChartWithTableSources(formula))
    const id = deck.deck.slides[0]!.elements[0]!.id
    expect(
      editChartElement(deck, 0, id, {
        series: [
          { name: 'North', values: [14, 24, 34] },
          { name: 'South', values: [4, 5, 6] },
        ],
      }),
    ).toBe(true)
    const book = await JSZip.loadAsync(deck.archive.entries.get(salesWorkbook)!)
    expect(await book.file('xl/workbook.xml')!.async('string')).toContain(formula)
    const xml = await book.file(tableSheet)!.async('string')
    expect(xml).toContain('<c r="E5"><v>14</v></c>')
    expect(xml).toContain('<c r="E7"><v>34</v></c>')
  })

  it('edits data addressed through INDIRECT text stored in a local cell and retains that text', async () => {
    const formula = "INDIRECT('销售, O''Brien'!$H$4)"
    const deck = await openPptx(await salesChartWithTableSources(formula))
    const id = deck.deck.slides[0]!.elements[0]!.id
    expect(
      editChartElement(deck, 0, id, {
        series: [
          { name: 'North', values: [17, 27, 37] },
          { name: 'South', values: [4, 5, 6] },
        ],
      }),
    ).toBe(true)
    const book = await JSZip.loadAsync(deck.archive.entries.get(salesWorkbook)!)
    const xml = await book.file(tableSheet)!.async('string')
    expect(xml).toContain('<c r="E6"><v>27</v></c>')
    expect(xml).toContain("'销售, O''Brien'!E5:E7</t>")
    expect(await book.file('xl/workbook.xml')!.async('string')).toContain(formula)
  })

  it('addresses one column of a multi-column structured reference by its table order', async () => {
    const formula = 'INDEX(sales[[#Data],[Quarter]:[South]],0,2)'
    const deck = await openPptx(await salesChartWithTableSources(formula))
    const id = deck.deck.slides[0]!.elements[0]!.id
    expect(
      editChartElement(deck, 0, id, {
        series: [
          { name: 'North', values: [14, 25, 36] },
          { name: 'South', values: [4, 5, 6] },
        ],
      }),
    ).toBe(true)
    const book = await JSZip.loadAsync(deck.archive.entries.get(salesWorkbook)!)
    expect(await book.file(tableSheet)!.async('string')).toContain('<c r="E6"><v>25</v></c>')
    expect(await book.file('xl/workbook.xml')!.async('string')).toContain(formula)
  })

  it('ignores formatted numeric cells with empty XML values when counting a whole-column chart source', async () => {
    const formula = "OFFSET('销售, O''Brien'!$E$5,0,0,COUNTA('销售, O''Brien'!$D:$D)-2,1)"
    const deck = await openPptx(await salesChartWithTableSources(formula))
    const book = await JSZip.loadAsync(deck.archive.entries.get(salesWorkbook)!)
    book.file(
      tableSheet,
      (await book.file(tableSheet)!.async('string')).replace(
        '</sheetData>',
        '<row r="9"><c r="D9" s="0"><v/></c></row></sheetData>',
      ),
    )
    deck.archive.entries.set(salesWorkbook, await book.generateAsync({ type: 'uint8array' }))
    const id = deck.deck.slides[0]!.elements[0]!.id
    expect(
      editChartElement(deck, 0, id, {
        series: [
          { name: 'North', values: [12, 22, 32] },
          { name: 'South', values: [4, 5, 6] },
        ],
      }),
    ).toBe(true)
    const updated = await JSZip.loadAsync(deck.archive.entries.get(salesWorkbook)!)
    expect(await updated.file(tableSheet)!.async('string')).toContain('<c r="D9" s="0"><v/></c>')
  })

  it('uses the correct worksheet-scoped name inside a dynamic range', async () => {
    const formula = 'OFFSET(StartingPoint,0,0,ROWS(Sales[Quarter]),1)'
    const deck = await openPptx(await salesChartWithTableSources(formula))
    const book = await JSZip.loadAsync(deck.archive.entries.get(salesWorkbook)!)
    book.file(
      'xl/workbook.xml',
      (await book.file('xl/workbook.xml')!.async('string')).replace(
        '</definedNames>',
        '<definedName name="StartingPoint">Sheet1!$C$2</definedName>' +
          '<definedName name="StartingPoint" localSheetId="1">\'销售, O\'\'Brien\'!$E$5</definedName></definedNames>',
      ),
    )
    deck.archive.entries.set(salesWorkbook, await book.generateAsync({ type: 'uint8array' }))
    const id = deck.deck.slides[0]!.elements[0]!.id
    expect(
      editChartElement(deck, 0, id, {
        series: [
          { name: 'North', values: [11, 23, 37] },
          { name: 'South', values: [4, 5, 6] },
        ],
      }),
    ).toBe(true)
    const updated = await JSZip.loadAsync(deck.archive.entries.get(salesWorkbook)!)
    expect(await updated.file(tableSheet)!.async('string')).toContain('<c r="E7"><v>37</v></c>')
    expect(await updated.file('xl/workbook.xml')!.async('string')).toContain(formula)
  })
})
