/**
 * Modified by TandemFolio contributors for browser-hosted chart workbook coverage.
 * A chart's embedded workbook, which PowerPoint opens for "Edit Data": written on insert,
 * rewritten in place on every data edit, and dropped with the chart.
 */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  addChart,
  createBlankPptx,
  deleteElement,
  editChartElement,
  getChartElementData,
  openPptx,
  savePptx,
  type NewChartOptions,
  type OpenedPptx,
} from '../src/index'
import { relsPathFor } from '../src/zip'
import {
  salesAreas,
  salesChart,
  salesChartWithNamedAreas,
  salesReference,
  salesWorkbook,
} from './fixtures/chart-reference-data'

const CHART_WORKBOOK_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package'
const OFF = { x: 0, y: 0, cx: 4000000, cy: 3000000 }
const SALES = {
  categories: ['Q1', 'Q2', 'Q3'],
  series: [
    { name: 'North', values: [10, 20, 30] },
    { name: 'South & East', values: [5, 15, 25] },
  ],
} satisfies Pick<NewChartOptions, 'categories' | 'series'>

const chartPaths = (opened: OpenedPptx) =>
  [...opened.archive.entries.keys()].filter((p) => /^ppt\/charts\/chart\d+\.xml$/.test(p))
const embeddings = (opened: OpenedPptx) =>
  [...opened.archive.entries.keys()].filter((p) => p.startsWith('ppt/embeddings/'))

/** Sheet1's cells, shared strings resolved: { A1: '', B1: 'North', B2: 10, … } */
async function sheetCells(bytes: Uint8Array): Promise<Record<string, string | number>> {
  const zip = await JSZip.loadAsync(bytes)
  const sst = (await zip.file('xl/sharedStrings.xml')!.async('string')).match(
    /<si><t[^>]*>[^<]*<\/t><\/si>/g,
  )!
  const strings = sst.map((si) => /<t[^>]*>([^<]*)</.exec(si)![1]!.replace(/&amp;/g, '&'))
  const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
  const cells: Record<string, string | number> = {}
  for (const [, ref, type, v] of sheet.matchAll(
    /<c r="([A-Z]+\d+)"( t="s")?><v>([^<]*)<\/v><\/c>/g,
  )) {
    cells[ref!] = type ? strings[Number(v)]! : Number(v)
  }
  return cells
}

function workbookOf(opened: OpenedPptx, chartPath: string) {
  const xml = opened.archive.readText(chartPath)!
  const rId =
    /<c:externalData r:id="([^"]+)"><c:autoUpdate val="0"\/><\/c:externalData><\/c:chartSpace>/.exec(
      xml,
    )?.[1]
  const rel = rId ? opened.archive.readRels(chartPath).get(rId) : undefined
  return { rId, rel, path: rel && `ppt/embeddings/${rel.target.split('/').pop()}` }
}

describe('chart workbook', () => {
  it.each(['title', 'data', 'growth'] as const)(
    'preserves workbook-only content after a %s edit',
    async (edit) => {
      const opened = await openPptx(await createBlankPptx())
      addChart(opened, 0, { kind: 'bar', ...SALES, offset: OFF })
      const [chartPath] = chartPaths(opened)
      const path = workbookOf(opened, chartPath!).path!
      const zip = await JSZip.loadAsync(opened.archive.entries.get(path)!)
      const sheet = 'xl/worksheets/sheet1.xml'
      const extra = '<c r="F2" s="0"><f>SUM(B2:C2)</f><v>15</v></c>'
      const formula = '<c r="C2"><f>2+3</f><v>5</v></c>'
      const xml = await zip.file(sheet)!.async('string')
      zip.file(sheet, xml.replace('<c r="C2"><v>5</v></c>', formula + extra))
      zip.file('xl/worksheets/sheet2.xml', xml)
      zip.file(
        'xl/workbook.xml',
        (await zip.file('xl/workbook.xml')!.async('string')).replace(
          '</sheets>',
          '<sheet name="Backup" sheetId="2" r:id="rId3"/></sheets>',
        ),
      )
      zip.file(
        'xl/_rels/workbook.xml.rels',
        (await zip.file('xl/_rels/workbook.xml.rels')!.async('string')).replace(
          '</Relationships>',
          '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>',
        ),
      )
      zip.file(
        '[Content_Types].xml',
        (await zip.file('[Content_Types].xml')!.async('string')).replace(
          '</Types>',
          '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
        ),
      )
      const bytes = await zip.generateAsync({ type: 'uint8array' })
      opened.archive.entries.set(path, bytes)
      const imported = await openPptx(await savePptx(opened))
      const id = imported.deck.slides[0]!.elements[0]!.id
      expect(
        editChartElement(
          imported,
          0,
          id,
          edit === 'title'
            ? { title: 'New title' }
            : edit === 'growth'
              ? {
                  categories: [...SALES.categories, 'Q4'],
                  series: [
                    { name: 'North', values: [22, 20, 30, 32] },
                    { name: 'South & East', values: [5, 15, 25, 35] },
                    { name: 'New', values: [3, 4, 5, 6] },
                  ],
                }
              : {
                  series: [{ name: 'North', values: [22, 20, 30] }, SALES.series[1]!],
                },
        ),
      ).toBe(true)
      const back = await openPptx(await savePptx(imported))
      const revised = back.archive.entries.get(path)!
      if (edit === 'title') expect(Buffer.from(revised).equals(Buffer.from(bytes))).toBe(true)
      const result = await JSZip.loadAsync(revised)
      expect(await result.file(sheet)!.async('string')).toContain(extra)
      expect(await result.file(sheet)!.async('string')).toContain(formula)
      expect(await result.file(sheet)!.async('string')).toContain(
        edit === 'title' ? '<v>10</v>' : '<v>22</v>',
      )
      if (edit === 'growth')
        expect(await result.file(sheet)!.async('string')).toContain('<c r="D5"><v>6</v></c>')
      expect(await result.file('xl/worksheets/sheet2.xml')?.async('string')).toBe(xml)
    },
  )

  it.each(['title', 'data'] as const)(
    'retains a quoted worksheet and an offset source rectangle on a %s edit',
    async (edit) => {
      const opened = await openPptx(await createBlankPptx())
      addChart(opened, 0, { kind: 'bar', ...SALES, offset: OFF })
      const [chartPath] = chartPaths(opened)
      const path = workbookOf(opened, chartPath!).path!
      const workbook = await JSZip.loadAsync(opened.archive.entries.get(path)!)
      const sheetPath = 'xl/worksheets/sheet1.xml'
      const sheet = (await workbook.file(sheetPath)!.async('string'))
        .replace(/<row r="(\d+)"/g, (_, row) => `<row r="${Number(row) + 4}"`)
        .replace(
          /r="([A-C])(\d+)"/g,
          (_, col: string, row) =>
            `r="${String.fromCharCode(col.charCodeAt(0) + 2)}${Number(row) + 4}"`,
        )
      workbook.file(
        sheetPath,
        sheet.replace(
          '</sheetData>',
          '<row r="12"><c r="B12"><f>3+4</f><v>7</v></c></row></sheetData>',
        ),
      )
      workbook.file(
        'xl/workbook.xml',
        (await workbook.file('xl/workbook.xml')!.async('string')).replace(
          'name="Sheet1"',
          `name="销售 O'Brien"`,
        ),
      )
      const rawWorksheet = "'销售 O''Brien'!"
      const chartXml = opened.archive
        .readText(chartPath!)!
        .replace(
          /<c:f>(.*?)<\/c:f>/g,
          (_, raw: string) =>
            '<c:f>' +
            raw
              .replace('Sheet1!', rawWorksheet)
              .replace(
                /\$([A-C])\$(\d+)/g,
                (_, col: string, row) =>
                  `$${String.fromCharCode(col.charCodeAt(0) + 2)}$${Number(row) + 4}`,
              ) +
            '</c:f>',
        )
        .replace(
          '<c:chartSpace ',
          '<c:chartSpace xmlns:c16="http://schemas.microsoft.com/office/drawing/2014/chart" ',
        )
        .replace(
          '<c:autoUpdate val="0"/>',
          '<c:autoUpdate val="1"/><c:extLst><c:ext uri="test"><c16:uniqueId val="demo"/></c:ext></c:extLst>',
        )
      opened.archive.entries.set(chartPath!, Buffer.from(chartXml))
      const bytes = await workbook.generateAsync({ type: 'uint8array' })
      opened.archive.entries.set(path, bytes)
      const back = await openPptx(await savePptx(opened))
      const id = back.deck.slides[0]!.elements[0]!.id
      expect(
        editChartElement(
          back,
          0,
          id,
          edit === 'title'
            ? { title: 'New title' }
            : { series: [{ name: 'North', values: [77, 20, 30] }, SALES.series[1]!] },
        ),
      ).toBe(true)
      const result = await openPptx(await savePptx(back))
      expect(result.archive.readText(chartPath!)!).toContain(`<c:f>${rawWorksheet}$D$6:$D$8</c:f>`)
      const updated = result.archive.entries.get(path)!
      if (edit === 'title') {
        expect(Buffer.from(updated).equals(Buffer.from(bytes))).toBe(true)
        expect(result.archive.readText(chartPath!)!).toContain('<c:autoUpdate val="1"/>')
        expect(result.archive.readText(chartPath!)!).toContain(
          'xmlns:c16="http://schemas.microsoft.com/office/drawing/2014/chart"',
        )
      } else {
        const xml = await (await JSZip.loadAsync(updated)).file(sheetPath)!.async('string')
        expect(xml).toContain('<c r="D6"><v>77</v></c>')
        expect(xml).toContain('<c r="B12"><f>3+4</f><v>7</v></c>')
      }
    },
  )

  it('edits the referenced points of a multi-area series and preserves cells between its ranges', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { kind: 'bar', ...SALES, offset: OFF })
    const chartPath = chartPaths(opened)[0]!
    const path = workbookOf(opened, chartPath).path!
    const source = '(Sheet1!$B$2,Sheet1!$E$3:$F$3)'
    opened.archive.entries.set(
      chartPath,
      Buffer.from(opened.archive.readText(chartPath)!.replace('Sheet1!$B$2:$B$4', () => source)),
    )
    const sheetPath = 'xl/worksheets/sheet1.xml'
    const workbook = await JSZip.loadAsync(opened.archive.entries.get(path)!)
    const unrelated = '<c r="B3"><f>2*10</f><v>20</v></c>'
    workbook.file(
      sheetPath,
      (await workbook.file(sheetPath)!.async('string'))
        .replace('<c r="B3"><v>20</v></c>', unrelated)
        .replace('<c r="C3"><v>15</v></c>', '$&<c r="E3"><v>20</v></c><c r="F3"><v>30</v></c>'),
    )
    opened.archive.entries.set(path, await workbook.generateAsync({ type: 'uint8array' }))
    const deck = await openPptx(await savePptx(opened))
    const id = deck.deck.slides[0]!.elements[0]!.id
    expect(
      editChartElement(deck, 0, id, {
        series: [{ name: 'North', values: [12, 22, 32] }, SALES.series[1]!],
      }),
    ).toBe(true)
    const back = await openPptx(await savePptx(deck))
    const chart = back.deck.slides[0]!.elements[0]!
    expect(getChartElementData(back.deck.slides[0]!, chart.id)?.series[0]?.values).toEqual([
      12, 22, 32,
    ])
    expect(back.archive.readText(chartPath)).toContain('<c:f>' + source + '</c:f>')
    const saved = await JSZip.loadAsync(back.archive.entries.get(path)!)
    const xml = await saved.file(sheetPath)!.async('string')
    for (const [address, value] of [
      ['B2', 12],
      ['E3', 22],
      ['F3', 32],
      ['B4', 30],
    ]) {
      expect(xml).toContain(`<c r="${address}"><v>${value}</v></c>`)
    }
    expect(xml).toContain(unrelated)
  })

  it('writes a sheet-scoped named series across both worksheets and retains its original name', async () => {
    const deck = await openPptx(await salesChartWithNamedAreas())
    const slide = deck.deck.slides[0]!
    const id = slide.elements[0]!.id
    const series = getChartElementData(slide, id)!.series
    series[0] = { name: 'North', values: [11, 22, 33] }
    expect(editChartElement(deck, 0, id, { series })).toBe(true)
    const reopened = await openPptx(await savePptx(deck))
    const book = await JSZip.loadAsync(reopened.archive.entries.get(salesWorkbook)!)
    const second = await book.file('xl/worksheets/sheet2.xml')!.async('string')
    expect(second).toContain('<c r="D2"><v>11</v></c><c r="E2"><v>22</v></c>')
    expect(second).toContain('<f>SUM(D2:E2)</f>')
    expect(await book.file('xl/worksheets/sheet1.xml')!.async('string')).toContain(
      '<c r="B4"><v>33</v></c>',
    )
    expect(await book.file('xl/workbook.xml')!.async('string')).toContain(salesAreas)
    expect(reopened.archive.readText(salesChart)).toContain('<c:f>' + salesReference + '</c:f>')
  })

  it('keeps a linked chart title, source formats and external-data settings when editing a named series', async () => {
    const original = await openPptx(await salesChartWithNamedAreas())
    const title =
      '<c:title><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache>' +
      '<c:ptCount val="1"/><c:pt idx="0"><c:v>North</c:v></c:pt></c:strCache></c:strRef></c:tx></c:title>'
    const fmt = '<c:formatCode>#0.00</c:formatCode>'
    const xml = original.archive
      .readText(salesChart)!
      .replace('<c:chart>', '<c:chart>' + title)
      .replace('<c:formatCode>General</c:formatCode>', fmt)
      .replace('<c:autoUpdate val="0"/>', '<c:autoUpdate val="1"/>')
    original.archive.entries.set(salesChart, Buffer.from(xml))
    const deck = await openPptx(await savePptx(original))
    const slide = deck.deck.slides[0]!
    const series = getChartElementData(slide, slide.elements[0]!.id)!.series
    series[0] = { name: 'North', values: [10, 75, 30] }
    expect(editChartElement(deck, 0, slide.elements[0]!.id, { series })).toBe(true)
    const saved = await openPptx(await savePptx(deck))
    const expected = xml.replace(
      '<c:pt idx="1"><c:v>20</c:v></c:pt>',
      '<c:pt idx="1"><c:v>75</c:v></c:pt>',
    )
    expect(saved.archive.readText(salesChart)).toBe(expected)
  })

  it('edits named source points in workbook order when the slide plots dates chronologically', async () => {
    const original = await openPptx(await salesChartWithNamedAreas())
    const dates = [45295, 45293, 45294]
    const numCache =
      '<c:numCache><c:formatCode>yyyy-mm-dd</c:formatCode><c:ptCount val="3"/>' +
      dates.map((value, i) => '<c:pt idx="' + i + '"><c:v>' + value + '</c:v></c:pt>').join('') +
      '</c:numCache>'
    const source = '<c:cat><c:numRef><c:f>Sheet1!$A$2:$A$4</c:f>' + numCache + '</c:numRef></c:cat>'
    original.archive.entries.set(
      salesChart,
      Buffer.from(
        original.archive
          .readText(salesChart)!
          .replace(/<c:cat>[\s\S]*?<\/c:cat>/g, () => source)
          .replaceAll('c:catAx', 'c:dateAx'),
      ),
    )
    const book = await JSZip.loadAsync(original.archive.entries.get(salesWorkbook)!)
    const sheetPath = 'xl/worksheets/sheet1.xml'
    book.file(
      sheetPath,
      (await book.file(sheetPath)!.async('string')).replace(
        /<c r="A([2-4])" t="s"><v>\d+<\/v><\/c>/g,
        (_, row: string) => '<c r="A' + row + '"><v>' + dates[Number(row) - 2] + '</v></c>',
      ),
    )
    original.archive.entries.set(salesWorkbook, await book.generateAsync({ type: 'uint8array' }))
    const deck = await openPptx(await savePptx(original))
    const slide = deck.deck.slides[0]!
    const chart = slide.elements[0]!
    expect(chart.type === 'chart' && chart.chart.series[0]?.values).toEqual([20, 30, 10])
    const series = getChartElementData(slide, chart.id)!.series
    expect(series[0]?.values).toEqual([10, 20, 30])
    series[0]!.values[0] = 77
    expect(editChartElement(deck, 0, chart.id, { series })).toBe(true)
    const back = await openPptx(await savePptx(deck))
    const data = await JSZip.loadAsync(back.archive.entries.get(salesWorkbook)!)
    expect(await data.file('xl/worksheets/sheet2.xml')!.async('string')).toContain(
      '<c r="D2"><v>77</v></c><c r="E2"><v>20</v></c>',
    )
    expect(back.archive.readText(salesChart)).toContain(source)
    const reopened = back.deck.slides[0]!.elements[0]!
    expect(reopened.type === 'chart' && reopened.chart.series[0]?.values).toEqual([20, 30, 77])
    const labels = getChartElementData(back.deck.slides[0]!, reopened.id)!.categories.slice()
    labels[0] = '2024-01-10'
    expect(editChartElement(back, 0, reopened.id, { categories: labels })).toBe(true)
    const dated = await openPptx(await savePptx(back))
    const datedBook = await JSZip.loadAsync(dated.archive.entries.get(salesWorkbook)!)
    expect(await datedBook.file(sheetPath)!.async('string')).toContain('<c r="A2"><v>45301</v></c>')
    expect(dated.archive.readText(salesChart)).toContain(numCache.replace('45295', '45301'))
  })

  it('grows and trims a direct union along its last range and reopens with the right point count', async () => {
    const input = await openPptx(await salesChartWithNamedAreas())
    const reference = "('销售, O''Brien'!$D$2,Sheet1!$B$3:$B$4)"
    input.archive.entries.set(
      salesChart,
      Buffer.from(
        input.archive
          .readText(salesChart)!
          .replace(salesReference, () => reference)
          .replace('<c:autoUpdate val="0"/>', '<c:autoUpdate val="1"/>')
          .replace('<c:formatCode>General</c:formatCode>', '<c:formatCode>0.000</c:formatCode>'),
      ),
    )
    const deck = await openPptx(await savePptx(input))
    const id = deck.deck.slides[0]!.elements[0]!.id
    const rows = ['Q1', 'Q2', 'Q3', 'Q4']
    expect(
      editChartElement(deck, 0, id, {
        categories: rows,
        series: [
          { name: 'North', values: [10, 20, 30, 40] },
          { name: 'South', values: [4, 5, 6, 7] },
        ],
      }),
    ).toBe(true)
    const grown = await openPptx(await savePptx(deck))
    const slide = grown.deck.slides[0]!
    expect(getChartElementData(slide, slide.elements[0]!.id)?.series[0]?.values).toEqual([
      10, 20, 30, 40,
    ])
    expect(grown.archive.readText(salesChart)).toContain(reference.replace('$B$4', () => '$B$5'))
    expect(grown.archive.readText(salesChart)).toContain('<c:formatCode>0.000</c:formatCode>')
    expect(grown.archive.readText(salesChart)).toContain('<c:autoUpdate val="1"/>')
    const book = await JSZip.loadAsync(grown.archive.entries.get(salesWorkbook)!)
    expect(await book.file('xl/worksheets/sheet1.xml')!.async('string')).toContain(
      '<c r="B5"><v>40</v></c>',
    )
    expect(
      editChartElement(grown, 0, slide.elements[0]!.id, {
        categories: rows.slice(0, 2),
        series: [
          { name: 'North', values: [10, 20] },
          { name: 'South', values: [4, 5] },
        ],
      }),
    ).toBe(true)
    const trimmed = await openPptx(await savePptx(grown))
    expect(trimmed.archive.readText(salesChart)).toContain("('销售, O''Brien'!$D$2,Sheet1!$B$3)")
    expect(
      getChartElementData(trimmed.deck.slides[0]!, trimmed.deck.slides[0]!.elements[0]!.id)
        ?.categories,
    ).toEqual(['Q1', 'Q2'])
  })

  it('renames a literal series while editing a named range without claiming the workbook header', async () => {
    const input = await openPptx(await salesChartWithNamedAreas())
    input.archive.entries.set(
      salesChart,
      Buffer.from(
        input.archive
          .readText(salesChart)!
          .replace(/<c:tx>[\s\S]*?<\/c:tx>/, '<c:tx><c:v>North</c:v></c:tx>'),
      ),
    )
    const deck = await openPptx(await savePptx(input))
    const slide = deck.deck.slides[0]!
    const series = getChartElementData(slide, slide.elements[0]!.id)!.series
    series[0] = { name: 'Net north', values: [15, 20, 30] }
    expect(editChartElement(deck, 0, slide.elements[0]!.id, { series })).toBe(true)
    const back = await openPptx(await savePptx(deck))
    expect(back.archive.readText(salesChart)).toContain('<c:tx><c:v>Net north</c:v></c:tx>')
    const workbook = back.archive.entries.get(salesWorkbook)!
    expect((await sheetCells(workbook)).B1).toBe('North')
    expect(
      await (await JSZip.loadAsync(workbook)).file('xl/worksheets/sheet2.xml')!.async('string'),
    ).toContain('<c r="D2"><v>15</v></c>')
  })

  it('protects an occupied cell even when the expanding series asks for a blank there', async () => {
    const deck = await openPptx(await createBlankPptx())
    const chart = addChart(deck, 0, { kind: 'bar', ...SALES, offset: OFF })!
    const path = workbookOf(deck, chartPaths(deck)[0]!).path!
    const book = await JSZip.loadAsync(deck.archive.entries.get(path)!)
    const sheet = 'xl/worksheets/sheet1.xml'
    book.file(
      sheet,
      (await book.file(sheet)!.async('string')).replace(
        '<c r="C2"><v>5</v></c>',
        '$&<c r="D2"><f>1+2</f><v>3</v></c>',
      ),
    )
    const bytes = await book.generateAsync({ type: 'uint8array' })
    deck.archive.entries.set(path, bytes)
    expect(() =>
      editChartElement(deck, 0, chart.elementId, {
        series: [...SALES.series, { name: 'West', values: [null, 4, 5] }],
      }),
    ).toThrow(/overwrite/)
    expect(deck.archive.entries.get(path)).toBe(bytes)
  })

  it('leaves the source untouched when a data edit would split an array formula', async () => {
    const opened = await openPptx(await createBlankPptx())
    const added = addChart(opened, 0, { kind: 'bar', ...SALES, offset: OFF })!
    const path = workbookOf(opened, chartPaths(opened)[0]!).path!
    const book = await JSZip.loadAsync(opened.archive.entries.get(path)!)
    const sheet = 'xl/worksheets/sheet1.xml'
    book.file(
      sheet,
      (await book.file(sheet)!.async('string')).replace(
        '<c r="B2"><v>10</v>',
        '<c r="B2"><f t="array" ref="B2:B3">ROW()*5</f><v>10</v>',
      ),
    )
    const bytes = await book.generateAsync({ type: 'uint8array' })
    opened.archive.entries.set(path, bytes)
    expect(() =>
      editChartElement(opened, 0, added.elementId, {
        series: [{ name: 'North', values: [10, 99, 30] }, SALES.series[1]!],
      }),
    ).toThrow(/formula/)
    expect(opened.archive.entries.get(path)).toBe(bytes)
  })

  it('a new chart carries the workbook PowerPoint edits, with its data laid out as the chart references it', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { kind: 'bar', ...SALES, offset: OFF })
    const saved = await savePptx(opened)
    const back = await openPptx(saved)
    const [chartPath] = chartPaths(back)
    const { rel, path } = workbookOf(back, chartPath!)

    expect(rel?.type).toBe(CHART_WORKBOOK_REL_TYPE)
    expect(rel?.target).toBe('../embeddings/Microsoft_Excel_Worksheet1.xlsx')
    expect(back.archive.readText('[Content_Types].xml')).toContain(
      '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>',
    )
    expect(await sheetCells(back.archive.entries.get(path!)!)).toEqual({
      A1: '',
      B1: 'North',
      C1: 'South & East',
      A2: 'Q1',
      B2: 10,
      C2: 5,
      A3: 'Q2',
      B3: 20,
      C3: 15,
      A4: 'Q3',
      B4: 30,
      C4: 25,
    })
    const chartXml = back.archive.readText(chartPath!)!
    expect(chartXml).toContain('<c:f>Sheet1!$C$1</c:f>')
    expect(chartXml).toContain('<c:f>Sheet1!$B$2:$B$4</c:f>')
  })

  it('a data edit rewrites the same workbook, and a style edit keeps it in step', async () => {
    const opened = await openPptx(await createBlankPptx())
    const added = addChart(opened, 0, { kind: 'bar', ...SALES, offset: OFF })!
    const [chartPath] = chartPaths(opened)
    const before = workbookOf(opened, chartPath!)

    expect(
      editChartElement(opened, 0, added.elementId, {
        categories: ['Jan', 'Feb'],
        series: [{ name: 'Total', values: [7, 8] }],
      }),
    ).toBe(true)
    const reopened = await openPptx(await savePptx(opened))
    const el = reopened.deck.slides[0]!.elements.at(-1)!
    expect(editChartElement(reopened, 0, el.id, { kind: 'line', gridlines: true })).toBe(true)
    const back = await openPptx(await savePptx(reopened))

    const after = workbookOf(back, chartPath!)
    expect(after).toEqual(before)
    expect(embeddings(back)).toEqual([before.path])
    expect(await sheetCells(back.archive.entries.get(after.path!)!)).toEqual({
      A1: '',
      B1: 'Total',
      A2: 'Jan',
      B2: 7,
      A3: 'Feb',
      B3: 8,
    })
  })

  it("a scatter chart's x values are numbers in column A", async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, {
      kind: 'scatter',
      categories: ['1.5', 'n/a', '4'],
      series: [{ name: 'y', values: [3, 6, 9] }],
      offset: OFF,
    })
    const chart = opened.deck.slides[0]!.elements[0]!
    expect(getChartElementData(opened.deck.slides[0]!, chart.id)?.categories).toEqual([
      '1.5',
      '2',
      '4',
    ])
    const { path } = workbookOf(opened, chartPaths(opened)[0]!)
    const cells = await sheetCells(opened.archive.entries.get(path!)!)
    expect([cells.A2, cells.A3, cells.A4]).toEqual([1.5, 2, 4])
  })

  it('a chart linked to another data source gets its own workbook, and the old source goes', async () => {
    const opened = await openPptx(await createBlankPptx())
    const added = addChart(opened, 0, { kind: 'bar', ...SALES, offset: OFF })!
    const [chartPath] = chartPaths(opened)
    const { path } = workbookOf(opened, chartPath!)
    const relsPath = relsPathFor(chartPath!)
    opened.archive.entries.delete(path!)
    opened.archive.entries.set('ppt/embeddings/oleObject1.bin', new Uint8Array([1, 2, 3]))
    opened.archive.entries.set(
      relsPath,
      Buffer.from(
        opened.archive
          .readText(relsPath)!
          .replace(
            /Type="[^"]+" Target="[^"]+"/,
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="../embeddings/oleObject1.bin"',
          ),
      ),
    )

    expect(editChartElement(opened, 0, added.elementId, { title: 'Sales' })).toBe(true)
    const after = workbookOf(opened, chartPath!)
    expect(after.rel?.type).toBe(CHART_WORKBOOK_REL_TYPE)
    expect([...opened.archive.readRels(chartPath!).values()].map((r) => r.type)).toEqual([
      CHART_WORKBOOK_REL_TYPE,
    ])
    expect(embeddings(opened)).toEqual([after.path])
  })

  it('preserves an unchanged intentionally blank chart cell after editing category text', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, {
      kind: 'line',
      categories: ['Jan', 'Feb', 'Mar'],
      series: [{ name: 'Sales', values: [1, null, 3] }],
      offset: OFF,
    })
    const deck = await openPptx(await savePptx(opened))
    const id = deck.deck.slides[0]!.elements[0]!.id
    expect(editChartElement(deck, 0, id, { categories: ['January', 'Feb', 'Mar'] })).toBe(true)
    const saved = await openPptx(await savePptx(deck))
    const chartPath = chartPaths(saved)[0]!
    const workbook = workbookOf(saved, chartPath)
    expect((await sheetCells(saved.archive.entries.get(workbook.path!)!)).B3).toBeUndefined()
    const el = saved.deck.slides[0]!.elements[0]!
    expect(el.type === 'chart' && el.chart.series[0]?.values).toEqual([1, null, 3])
  })

  it('deleting the chart drops its workbook', async () => {
    const opened = await openPptx(await createBlankPptx())
    const added = addChart(opened, 0, { kind: 'pie', ...SALES, offset: OFF })!
    expect(embeddings(opened)).toHaveLength(1)
    expect(deleteElement(opened, added.slide, added.elementId)).toBe(true)
    expect(embeddings(opened)).toEqual([])
  })

  it('detaches data edits from a workbook still used by a different chart', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { kind: 'bar', ...SALES, offset: OFF })
    addChart(opened, 0, { kind: 'line', ...SALES, offset: OFF })
    const [firstChart, secondChart] = chartPaths(opened)
    const original = workbookOf(opened, firstChart!)
    const second = workbookOf(opened, secondChart!)
    const otherRels = relsPathFor(secondChart!)
    opened.archive.entries.set(
      otherRels,
      Buffer.from(
        opened.archive.readText(otherRels)!.replace(second.rel!.target, original.rel!.target),
      ),
    )
    opened.archive.entries.delete(second.path!)
    const shared = await JSZip.loadAsync(opened.archive.entries.get(original.path!)!)
    shared.file('customXml/item1.xml', '<comment>Keep my workbook</comment>')
    const sharedBytes = await shared.generateAsync({ type: 'uint8array' })
    opened.archive.entries.set(original.path!, sharedBytes)
    expect(
      editChartElement(opened, 0, opened.deck.slides[0]!.elements[0]!.id, { title: 'Title' }),
    ).toBe(true)
    expect(workbookOf(opened, firstChart!).path).toBe(original.path)
    expect(
      editChartElement(opened, 0, opened.deck.slides[0]!.elements[0]!.id, {
        categories: ['New'],
        series: [{ name: 'Updated', values: [90] }],
      }),
    ).toBe(true)
    const back = await openPptx(await savePptx(opened))
    const edited = workbookOf(back, firstChart!)
    expect(edited.path).not.toBe(original.path)
    expect((await sheetCells(back.archive.entries.get(edited.path!)!)).B2).toBe(90)
    expect(
      Buffer.from(back.archive.entries.get(original.path!)!).equals(Buffer.from(sharedBytes)),
    ).toBe(true)
    const copy = await JSZip.loadAsync(back.archive.entries.get(edited.path!)!)
    expect(await copy.file('customXml/item1.xml')?.async('string')).toBe(
      '<comment>Keep my workbook</comment>',
    )
    expect((await sheetCells(back.archive.entries.get(original.path!)!)).B2).toBe(10)
  })

  it.each(['cache-only', 'external'])(
    'embeds a private workbook when editing a %s chart',
    async (mode) => {
      const opened = await openPptx(await createBlankPptx())
      const added = addChart(opened, 0, { kind: 'bar', ...SALES, offset: OFF })!
      const [chart] = chartPaths(opened)
      const old = workbookOf(opened, chart!)
      opened.archive.entries.delete(old.path!)
      if (mode === 'cache-only') {
        opened.archive.entries.delete(relsPathFor(chart!))
        opened.archive.entries.set(
          chart!,
          Buffer.from(
            opened.archive
              .readText(chart!)!
              .replace(/<c:externalData[^>]*>.*?<\/c:externalData>/, ''),
          ),
        )
      } else {
        const rels = relsPathFor(chart!)
        opened.archive.entries.set(
          rels,
          Buffer.from(
            opened.archive
              .readText(rels)!
              .replace(
                `Target="${old.rel!.target}"`,
                'TargetMode="External" Target="file:///finance.xlsx"',
              ),
          ),
        )
      }
      expect(
        editChartElement(opened, 0, added.elementId, {
          categories: ['June'],
          series: [{ name: 'Sales', values: [72] }],
        }),
      ).toBe(true)
      const back = await openPptx(await savePptx(opened))
      const workbook = workbookOf(back, chart!)
      expect(workbook.rel?.targetMode).toBeUndefined()
      expect(back.archive.readRels(chart!).size).toBe(1)
      expect((await sheetCells(back.archive.entries.get(workbook.path!)!)).B2).toBe(72)
    },
  )
})
