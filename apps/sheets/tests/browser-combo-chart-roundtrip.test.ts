/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
const COMBO_CHART =
  '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
  '<c:chart>' +
  '<c:plotArea><c:layout/>' +
  '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>' +
  '<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Sales</c:v></c:tx>' +
  '<c:cat/><c:val/></c:ser><c:gapWidth val="150"/>' +
  '<c:axId val="1"/><c:axId val="2"/></c:barChart>' +
  '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>' +
  '<c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:v>Growth</c:v></c:tx>' +
  '<c:cat/><c:val/></c:ser><c:marker val="1"/>' +
  '<c:axId val="3"/><c:axId val="4"/></c:lineChart>' +
  '<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
  '<c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
  '<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
  '<c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:crossAx val="1"/></c:valAx>' +
  '<c:valAx><c:axId val="4"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
  '<c:delete val="0"/><c:axPos val="r"/><c:crossAx val="3"/><c:crosses val="max"/></c:valAx>' +
  '<c:catAx><c:axId val="3"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
  '<c:delete val="1"/><c:axPos val="b"/><c:crossAx val="4"/></c:catAx>' +
  '</c:plotArea></c:chart></c:chartSpace>'

import JSZip from 'jszip'
import { it, expect } from 'vitest'
import { openBrowserWorkbook } from '../src/host/browser-workbook'
import { buildEditFixture } from './fixture-builder'
it('preserves grouped categories and point color when a neighboring series is renamed', async () => {
  const baseline = await openBrowserWorkbook(await buildEditFixture(), 'base.xlsx')
  await baseline.applyVisuals([
    {
      sheetName: 'Data',
      anchor: {
        fromRow: 0,
        fromColumn: 0,
        toRow: 8,
        toColumn: 3,
        fromRowOffset: 0,
        fromColumnOffset: 0,
        toRowOffset: 0,
        toColumnOffset: 0,
      },
      chart: {
        chartType: 'line',
        title: 'Sample',
        series: [{ name: 'A', categories: ['a', 'b'], values: [1, 2] }],
      },
    },
  ])
  const src = await JSZip.loadAsync(await baseline.save())
  const path = 'xl/charts/chart2.xml'
  const col =
    '<c:cat><c:multiLvlStrRef><c:f>Data!$A$1:$B$2</c:f><c:multiLvlStrCache><c:ptCount val="2"/><c:lvl><c:pt idx="0"><c:v>Jan</c:v></c:pt><c:pt idx="1"><c:v>Feb</c:v></c:pt></c:lvl><c:lvl><c:pt idx="0"><c:v>2026</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>'
  const point =
    '<c:dPt><c:idx val="0"/><c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr></c:dPt>'
  const value =
    '<c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt></c:numLit></c:val>'
  const xml = COMBO_CHART.replace(
    'xmlns:c=',
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c=',
  )
    .replace('<c:cat/><c:val/>', () => point + col + value)
    .replace(
      '<c:cat/><c:val/>',
      () =>
        '<c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>Jan</c:v></c:pt><c:pt idx="1"><c:v>Feb</c:v></c:pt></c:strLit></c:cat>' +
        value,
    )
  src.file(path, xml)
  const book = await openBrowserWorkbook(
    await src.generateAsync({ type: 'uint8array' }),
    'example.xlsx',
  )
  const chart = book.visuals.find((v) => v.kind === 'chart')!.chart!
  expect(chart.series[0]!.categories).toEqual(['Jan', 'Feb'])
  expect(chart.series[0]!.color).toBeUndefined()
  expect(chart.series[0]!.pointColors).toEqual([{ index: 0, color: '#FF0000' }])
  const entries = chart.series.map((e, i) => ({
    ...e,
    name: i === 1 ? 'Renamed' : e.name,
    plot: i === 0 ? ('barChart' as const) : ('lineChart' as const),
  }))
  await book.applyChartEdits([{ chartPath: path, seriesSet: entries }])
  const saved = await JSZip.loadAsync(await book.save())
  const out = await saved.file(path)!.async('text')
  expect(out).toContain(col)
  expect(out).toContain(point)
  expect(out).not.toContain('</c:tx><c:spPr>')
  await expect(
    book.applyChartEdits([
      {
        chartPath: path,
        seriesSet: entries.map((entry, i) =>
          i === 0 ? { ...entry, categories: ['Q1', 'Q2'] } : entry,
        ),
      },
    ]),
  ).rejects.toThrow(/multi.level/i)
  const unchanged = await JSZip.loadAsync(await book.save())
  expect(await unchanged.file(path)!.async('string')).toEqual(out)
})
