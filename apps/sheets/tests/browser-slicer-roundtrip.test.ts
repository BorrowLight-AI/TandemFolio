// Modified by TandemFolio contributors: browser-host PivotChart and slicer integration.
import JSZip from 'jszip'
import { installCachedOlapView } from '../../../tests/visual/olap-slicer-fixture'
import { describe, expect, it } from 'vitest'
import { openBrowserWorkbook } from '../src/host/browser-workbook'

const WORKSHEET = `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
</worksheet>`

const WORKBOOK = `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets>
  <pivotCaches><pivotCache cacheId="7" r:id="rId2"/></pivotCaches>
  <calcPr fullCalcOnLoad="1"/>
</workbook>`

const WORKBOOK_RELS = `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/>
</Relationships>`

const PIVOT_TABLE = `<?xml version="1.0" encoding="UTF-8"?>
<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="Pivot1" cacheId="7"/>`

const PIVOT_CACHE = `<?xml version="1.0" encoding="UTF-8"?>
<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
  <cacheSource type="worksheet"><worksheetSource ref="A1:C4" sheet="Data"/></cacheSource>
  <cacheFields count="1"><cacheField name="Region" numFmtId="0"><sharedItems count="3"><s v="East"/><s v="West"/><s v="North"/></sharedItems></cacheField></cacheFields>
</pivotCacheDefinition>`

const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
</Types>`

function fixture() {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', CONTENT_TYPES)
  zip.file('xl/workbook.xml', WORKBOOK)
  zip.file('xl/_rels/workbook.xml.rels', WORKBOOK_RELS)
  zip.file('xl/worksheets/sheet1.xml', WORKSHEET)
  zip.file(
    'xl/worksheets/_rels/sheet1.xml.rels',
    '<Relationships><Relationship Id="pRel1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>',
  )
  zip.file('xl/pivotTables/pivotTable1.xml', PIVOT_TABLE)
  zip.file('xl/pivotCache/pivotCacheDefinition1.xml', PIVOT_CACHE)
  zip.file('custom/owned.xml', '<foreign/>')
  return zip
}

const control = {
  worksheetPath: 'xl/worksheets/sheet1.xml',
  pivotPath: 'xl/pivotTables/pivotTable1.xml',
  sourceName: 'Region',
  caption: 'Sales regions',
  items: [
    { x: 0, selected: true },
    { x: 1, selected: false },
    { x: 2, selected: true },
  ],
}

async function withReportPivots(zip: JSZip) {
  const sheetRels = 'xl/worksheets/_rels/sheet1.xml.rels'
  const bookRels = 'xl/_rels/workbook.xml.rels'
  const sheetLink = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet'
  const pivotLink = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable'
  const link = (number: number) => `<Relationship Id="p${number}" Type="${pivotLink}" Target="../pivotTables/pivotTable${number}.xml"/>`
  zip.file('xl/workbook.xml', (await zip.file('xl/workbook.xml')!.async('string')).replace('</sheets>', '<sheet name="Other" sheetId="7" r:id="rOther"/></sheets>'))
  zip.file(bookRels, (await zip.file(bookRels)!.async('string')).replace('</Relationships>', `<Relationship Id="rOther" Type="${sheetLink}" Target="worksheets/sheet2.xml"/></Relationships>`))
  zip.file('xl/worksheets/sheet2.xml', WORKSHEET)
  zip.file('xl/worksheets/_rels/sheet2.xml.rels', `<Relationships>${link(2)}</Relationships>`)
  zip.file(sheetRels, (await zip.file(sheetRels)!.async('string')).replace('</Relationships>', link(3) + '</Relationships>'))
  for (const number of [2, 3]) zip.file(`xl/pivotTables/pivotTable${number}.xml`, PIVOT_TABLE.replace('Pivot1', 'Pivot' + number))
  return zip
}

describe('browser workbook slicer persistence', () => {
  it('reads the visible OLAP level, cached positions, parents and saved selections from an imported workbook', async () => {
    const file = await openBrowserWorkbook(await fixture().generateAsync({ type: 'uint8array' }), 'regions.xlsx')
    await file.applyVisuals([], { slicers: [{ ...control, name: 'GeoView', cacheName: 'Slicer_Geo' }], removals: [] })
    const zip = await JSZip.loadAsync(await file.save())
    await installCachedOlapView(zip, 'GeoView', 'Slicer_Geo', 'xl/slicerCaches/slicerCache1.xml')
    const opened = await openBrowserWorkbook(await zip.generateAsync({ type: 'uint8array' }), 'cities.xlsx')
    expect(await opened.readSlicers()).toMatchObject([{
      caption: 'Cube regions', sourceName: '[Geo].[Area]',
      olap: {
        level: 1, levelName: '[Geo].[City]', levelCaption: 'City', totalMembers: 1002,
        members: [
          { index: 1000, name: '[Geo].&[MTL]', caption: 'Montréal', parents: ['[Geo].[CA]'], noData: false },
          { index: 1001, name: '[Geo].&[TO]', caption: 'Toronto', parents: ['[Geo].[CA]'], noData: true },
        ],
        selections: [{ name: '[Geo].&[MTL]', parents: ['[Geo].[CA]'] }],
      },
    }])
  })

  it('retains a cached OLAP view and hierarchy when editing and removing its worksheet slicer sibling', async () => {
    const file = await openBrowserWorkbook(await fixture().generateAsync({ type: 'uint8array' }), 'dashboard.xlsx')
    await file.applyVisuals([], { slicers: [control, { ...control, name: 'GeoView', cacheName: 'Slicer_Geo' }], removals: [] })
    const zip = await JSZip.loadAsync(await file.save())
    const { view, hierarchy, viewsPath, cachePath } = await installCachedOlapView(zip, 'GeoView', 'Slicer_Geo', 'xl/slicerCaches/slicerCache2.xml')
    const ext = '<x14:extLst><x14:ext uri="template"><display:theme/></x14:ext></x14:extLst>'
    zip.file(viewsPath, (await zip.file(viewsPath)!.async('string')).replace('</x14:slicers>', ext + '</x14:slicers>'))
    const dashboard = await openBrowserWorkbook(await zip.generateAsync({ type: 'uint8array' }), 'dashboard.xlsx')
    const [regions] = await dashboard.readSlicers()
    await dashboard.applyVisuals([], { slicers: [{ ...control, ...regions!, items: [{ x: 1, selected: true }] }], removals: [] })
    const assertCube = async (bytes: Uint8Array) => {
      const saved = await JSZip.loadAsync(bytes)
      const part = await saved.file(viewsPath)!.async('string')
      expect(part).toContain(view)
      expect(part).toContain('xmlns:display="urn:display"')
      expect(part).toContain(ext)
      expect(await saved.file(cachePath)!.async('string')).toBe(hierarchy)
    }
    const filtered = await dashboard.save()
    await assertCube(filtered)
    const reopened = await openBrowserWorkbook(filtered, 'filtered.xlsx')
    await reopened.applyVisuals([], { slicers: [], removals: [regions!] })
    await assertCube(await reopened.save())
  })

  it('resolves just the reports named by an imported slicer across worksheets', async () => {
    const workbook = await openBrowserWorkbook(await fixture().generateAsync({ type: 'uint8array' }), 'reports.xlsx')
    await workbook.applyVisuals([], { slicers: [control], removals: [] })
    const zip = await withReportPivots(await JSZip.loadAsync(await workbook.save()))
    const cachePath = 'xl/slicerCaches/slicerCache1.xml'
    const cache = await zip.file(cachePath)!.async('string')
    zip.file(cachePath, cache.replace('<pivotTable tabId="1" name="Pivot1"/>',
      '<pivotTable tabId="7" name="Pivot2"/><pivotTable tabId="1" name="Pivot1"/>'))
    const reopened = await openBrowserWorkbook(await zip.generateAsync({ type: 'uint8array' }), 'reports.xlsx')
    const imported = await reopened.readSlicers()
    expect(imported).toMatchObject([{
      sheetId: 'sheet-1', pivotPaths: ['xl/pivotTables/pivotTable2.xml', control.pivotPath],
    }])
    const pivotPaths = [control.pivotPath, 'xl/pivotTables/pivotTable3.xml']
    await reopened.applyVisuals([], { slicers: [{ ...control, ...imported[0]!, pivotPaths }], removals: [] })
    const bytes = await reopened.save()
    const saved = await JSZip.loadAsync(bytes)
    const reportList = (await saved.file(cachePath)!.async('string')).match(/<pivotTables>.*?<\/pivotTables>/)?.[0]
    expect(reportList).toBe('<pivotTables><pivotTable tabId="1" name="Pivot1"/><pivotTable tabId="1" name="Pivot3"/></pivotTables>')
    expect(await (await openBrowserWorkbook(bytes, 'report-connections.xlsx')).readSlicers()).toMatchObject([{ pivotPaths }])
  })
  it('saves, reopens, updates and removes a slicer while preserving the pivot and foreign parts', async () => {
    const zip = fixture()
    const workbook = await openBrowserWorkbook(
      await zip.generateAsync({ type: 'uint8array' }),
      'data.xlsx',
    )
    await workbook.applyVisuals([], { slicers: [control], removals: [] })
    const reopened = await openBrowserWorkbook(await workbook.save(), 'data.xlsx')
    const [restored] = await reopened.readSlicers()
    expect(restored).toMatchObject({
      sourceName: 'Region',
      caption: 'Sales regions',
      selectedItems: [0, 2],
      pivotCacheDefinitionPath: 'xl/pivotCache/pivotCacheDefinition1.xml',
    })
    await reopened.applyVisuals([], {
      slicers: [
        {
          ...control,
          ...restored!,
          items: control.items.map((item) => ({ ...item, selected: true })),
        },
      ],
      removals: [],
    })
    const updated = await openBrowserWorkbook(await reopened.save(), 'data.xlsx')
    expect(await updated.readSlicers()).toMatchObject([
      { partPath: restored!.partPath, selectedItems: [0, 1, 2] },
    ])
    await updated.applyVisuals([], { slicers: [], removals: [restored!] })
    const saved = await updated.save()
    const clean = await openBrowserWorkbook(saved, 'data.xlsx')
    expect(await clean.readSlicers()).toEqual([])
    const pkg = await JSZip.loadAsync(saved)
    expect(await pkg.file('custom/owned.xml')!.async('string')).toBe('<foreign/>')
    expect(pkg.file('xl/pivotTables/pivotTable1.xml')).toBeTruthy()
    expect(pkg.file(restored!.cachePath)).toBeNull()
  })
})

it('preserves a bound x15 timeline when editing and removing the last x14 slicer', async () => {
  const workbook = await openBrowserWorkbook(
    await fixture().generateAsync({ type: 'uint8array' }),
    'mixed.xlsx',
  )
  await workbook.applyVisuals([], { slicers: [control], removals: [] })
  const original = await JSZip.loadAsync(await workbook.save())
  const ns = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main'
  const relNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const wbRef = `<ext uri="{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}" xmlns:x15="${ns}"><x15:timelineCacheRefs><x15:timelineCacheRef r:id="rIdTC" xmlns:r="${relNs}"/></x15:timelineCacheRefs></ext>`
  const sheetRef = `<ext uri="{7E03D99C-DC04-49d9-9315-930204A7B6E9}" xmlns:x15="${ns}"><x15:timelineRefs><x15:timelineRef r:id="rIdTL" xmlns:r="${relNs}"/></x15:timelineRefs></ext>`
  const rel = 'http://schemas.microsoft.com/office/2011/relationships/'
  const cacheRel = `<Relationship Id="rIdTC" Type="${rel}timelineCache" Target="timelineCaches/timelineCache1.xml"/>`
  const viewRel = `<Relationship Id="rIdTL" Type="${rel}timeline" Target="../timelines/timeline1.xml"/>`
  const overrides =
    '<Override PartName="/xl/timelineCaches/timelineCache1.xml" ContentType="application/vnd.ms-excel.timelineCache+xml"/><Override PartName="/xl/timelines/timeline1.xml" ContentType="application/vnd.ms-excel.timeline+xml"/>'
  const pivotPath = 'xl/pivotCache/pivotCacheDefinition1.xml'
  const pivotXml = await original.file(pivotPath)!.async('string')
  const cacheId = /<x14:pivotCacheDefinition\b[^>]*\bpivotCacheId="(\d+)"/.exec(pivotXml)![1]
  const sharedPivotExtension = `<p14:pivotCacheDefinition pivotCacheId="${cacheId}" slicerData="0"/>`
  original.file(
    pivotPath,
    pivotXml
      .replace('<cacheFields count="1">', '<cacheFields count="2">')
      .replace(
        '</cacheFields>',
        '<cacheField name="Date"><sharedItems containsDate="1" count="1"><d v="2024-01-01T00:00:00"/></sharedItems></cacheField></cacheFields>',
      )
      .replace('xmlns:x14=', 'xmlns:p14=')
      .replace(`<x14:pivotCacheDefinition pivotCacheId="${cacheId}"/>`, sharedPivotExtension),
  )
  const dateRange = '<bounds startDate="2024-01-01T00:00:00" endDate="2025-01-01T00:00:00"/>'
  const cache = `<timelineCacheDefinition xmlns="${ns}" name="Timeline_Date" sourceName="Date"><pivotTables><pivotTable tabId="1" name="Pivot1"/></pivotTables><state name="Date" pivotCacheId="${cacheId}" filterType="unknown">${dateRange}</state></timelineCacheDefinition>`
  const view = `<timelines xmlns="${ns}"><timeline name="Date" cache="Timeline_Date" caption="Date" level="2" selectionLevel="2"/></timelines>`
  original.file('xl/timelineCaches/timelineCache1.xml', cache)
  original.file('xl/timelines/timeline1.xml', view)
  const drawingNs = 'http://schemas.microsoft.com/office/drawing/2012/timeslicer'
  const timelineFrame =
    '<xdr:oneCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
    '<xdr:ext cx="2000000" cy="800000"/><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="15" name="Date"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>' +
    '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>' +
    `<a:graphic><a:graphicData uri="${drawingNs}"><tsle:timeslicer xmlns:tsle="${drawingNs}" name="Date"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>`
  const preserved = [
    ['xl/drawings/drawing1.xml', '</xdr:wsDr>', timelineFrame],
    ['xl/workbook.xml', '</extLst>', wbRef],
    ['xl/worksheets/sheet1.xml', '</extLst>', sheetRef],
    ['xl/_rels/workbook.xml.rels', '</Relationships>', cacheRel],
    ['xl/worksheets/_rels/sheet1.xml.rels', '</Relationships>', viewRel],
    ['[Content_Types].xml', '</Types>', overrides],
  ] as const
  for (const [path, closing, fragment] of preserved) {
    const xml = await original.file(path)!.async('string')
    expect(xml).toContain(closing)
    original.file(path, xml.replace(closing, fragment + closing))
  }

  async function checkTimeline(bytes: Uint8Array) {
    const saved = await JSZip.loadAsync(bytes)
    expect(await saved.file('xl/timelines/timeline1.xml')!.async('string')).toBe(view)
    expect(await saved.file('xl/timelineCaches/timelineCache1.xml')!.async('string')).toBe(cache)
    for (const [path, , fragment] of preserved) {
      expect(await saved.file(path)!.async('string'), path).toContain(fragment)
    }
    expect(await saved.file(pivotPath)!.async('string')).toContain(sharedPivotExtension)
  }
  const loaded = await openBrowserWorkbook(
    await original.generateAsync({ type: 'uint8array' }),
    'mixed.xlsx',
  )
  const [slicer] = await loaded.readSlicers()
  expect(slicer?.selectedItems).toEqual([0, 2])
  await loaded.applyVisuals([], {
    slicers: [
      {
        ...control,
        ...slicer!,
        items: control.items.map((item) => ({ ...item, selected: item.x === 1 })),
      },
    ],
    removals: [],
  })
  const updated = await loaded.save()
  await checkTimeline(updated)
  const reopened = await openBrowserWorkbook(updated, 'mixed.xlsx')
  expect(await reopened.readSlicers()).toMatchObject([{ selectedItems: [1] }])
  await reopened.applyVisuals([], { slicers: [], removals: [slicer!] })
  const removed = await reopened.save()
  await checkTimeline(removed)
  expect(await (await openBrowserWorkbook(removed, 'mixed.xlsx')).readSlicers()).toEqual([])
})

it('writes 1904 numeric pivot members and restores the same native timeline months', async () => {
  const zip = fixture()
  const wb = await zip.file('xl/workbook.xml')!.async('string')
  zip.file('xl/workbook.xml', wb.replace('<sheets>', '<workbookPr date1904="1"/><sheets>'))
  const pivot = PIVOT_CACHE.replace('name="Region"', 'name="Date"')
    .replace(/<sharedItems[^>]*>[\s\S]*?<\/sharedItems>/, '<sharedItems count="2"><n v="44196"/><n v="44227"/></sharedItems>')
  zip.file('xl/pivotCache/pivotCacheDefinition1.xml',pivot)
  const book = await openBrowserWorkbook(await zip.generateAsync({type:'uint8array'}), '1904.xlsx')
  expect(book.date1904()).toBe(true)
  const jan=2025*12
  const timeline = {worksheetPath:control.worksheetPath,pivotPath:control.pivotPath, sourceName:'Date',
    minMonth:jan,maxMonth:jan+1,range:{start:jan+1,end:jan+1}}
  await book.applyVisuals([], undefined, {timelines:[timeline],removals:[]})
  const bytes = await book.save()
  const saved = await JSZip.loadAsync(bytes)
  const cache = await saved.file('xl/pivotCache/pivotCacheDefinition2.xml')!.async('string')
  expect(cache).toContain('<d v="2025-01-01T00:00:00"/>')
  expect(cache).toContain('<d v="2025-02-01T00:00:00"/>')
  expect(await (await openBrowserWorkbook(bytes,'1904.xlsx')).readTimelines()).toMatchObject([timeline])
})

it('restores a quarterly timeline with a leap-day selection and preserves the exact dates when its view changes to years', async () => {
  const zip = fixture()
  zip.file('xl/pivotCache/pivotCacheDefinition1.xml', PIVOT_CACHE.replace('name="Region"', 'name="Date"')
    .replace('<s v="East"/><s v="West"/><s v="North"/>', '<d v="2024-02-28T00:00:00"/><d v="2024-02-29T00:00:00"/><d v="2024-03-01T00:00:00"/>'))
  const book = await openBrowserWorkbook(await zip.generateAsync({ type: 'uint8array' }), 'quarter.xlsx')
  const february = 2024 * 12 + 1
  const timeline = {
    worksheetPath: control.worksheetPath, pivotPath: control.pivotPath, sourceName: 'Date', caption: 'Date',
    minMonth: february, maxMonth: february + 1, level: 'quarter' as const, selectionLevel: 'day' as const,
    dateBounds: { start: '2024-02-28', end: '2024-03-01' }, range: { start: '2024-02-29', end: '2024-02-29' },
  }
  await book.applyVisuals([], undefined, { timelines: [timeline], removals: [] })
  const first = await JSZip.loadAsync(await book.save())
  const viewPath = 'xl/timelines/timeline1.xml'
  const view = await first.file(viewPath)!.async('string')
  expect(view).toMatch(/level="1" selectionLevel="3"/)
  first.file(viewPath, view.replace('level="1"', 'style="TimelineStyleDark2" level="1"'))
  await withReportPivots(first)
  const cachePath = 'xl/timelineCaches/timelineCache1.xml'
  const cacheXml = await first.file(cachePath)!.async('string')
  first.file(cachePath, cacheXml.replace('</pivotTables>', '<pivotTable tabId="7" name="Pivot2"/></pivotTables>'))
  const reopened = await openBrowserWorkbook(await first.generateAsync({ type: 'uint8array' }), 'quarter.xlsx')
  const [actual] = await reopened.readTimelines()
  expect(actual).toMatchObject({ ...timeline, pivotPaths: [control.pivotPath, 'xl/pivotTables/pivotTable2.xml'] })
  await reopened.applyVisuals([], undefined, { timelines: [{ ...actual!, level: 'year' }], removals: [] })
  const last = await JSZip.loadAsync(await reopened.save())
  expect(await last.file(viewPath)!.async('string')).toContain('style="TimelineStyleDark2" level="0" selectionLevel="3"')
  expect(await last.file(actual!.cachePath)!.async('string')).toBe(await first.file(actual!.cachePath)!.async('string'))
  const second = 'xl/pivotTables/pivotTable2.xml'
  const rebound = await openBrowserWorkbook(await last.generateAsync({ type: 'uint8array' }), 'year.xlsx')
  await rebound.applyVisuals([], undefined, { timelines: [{ ...(await rebound.readTimelines())[0]!,
    pivotPath: second, pivotPaths: [second] }], removals: [] })
  const saved = await JSZip.loadAsync(await rebound.save())
  const cache = await saved.file(cachePath)!.async('string')
  expect(cache.match(/<pivotTables>.*?<\/pivotTables>/)?.[0]).toBe('<pivotTables><pivotTable tabId="7" name="Pivot2"/></pivotTables>')
  expect(cache.match(/<state\b.*?<\/state>/)?.[0]).toBe(cacheXml.match(/<state\b.*?<\/state>/)?.[0])
})

it('writes a native month timeline beside an x14 slicer, restores its range and removes only its own parts', async () => {
  const zip = fixture()
  const pivotSource = PIVOT_CACHE.replace('count="1"><cacheField', 'count="2"><cacheField').replace(
    '</cacheFields>',
    '<cacheField name="Date"><sharedItems count="2"><s v="2024-01-03"/><s v="2024-06-07"/></sharedItems></cacheField></cacheFields>',
  )
  zip.file('xl/pivotCache/pivotCacheDefinition1.xml', pivotSource)
  const book = await openBrowserWorkbook(
    await zip.generateAsync({ type: 'uint8array' }),
    'dates.xlsx',
  )
  const january = 2024 * 12
  const timeline = {
    worksheetPath: control.worksheetPath,
    pivotPath: control.pivotPath,
    sourceName: 'Date',
    caption: 'Invoice date',
    minMonth: january,
    maxMonth: january + 5,
    range: { start: january + 1, end: january + 2 },
  }
  await book.applyVisuals(
    [],
    { slicers: [control], removals: [] },
    { timelines: [timeline], removals: [] },
  )
  const bytes = await book.save()
  const pack = await JSZip.loadAsync(bytes)
  const part = await pack.file('xl/timelines/timeline1.xml')!.async('string')
  expect(part).toContain('selectionLevel="2"')
  const cache = await pack.file('xl/timelineCaches/timelineCache1.xml')!.async('string')
  expect(cache).toContain('startDate="2024-02-01T00:00:00"')
  expect(cache).toContain('endDate="2024-03-31T00:00:00"')
  const pivotDefinition = await pack
    .file('xl/pivotCache/pivotCacheDefinition1.xml')!
    .async('string')
  const timelineDefinition = await pack
    .file('xl/pivotCache/pivotCacheDefinition2.xml')!
    .async('string')
  const definitionId = timelineDefinition.match(
    /<x14:pivotCacheDefinition[^>]*pivotCacheId="(\d+)"/,
  )?.[1]
  expect(definitionId).toBeTruthy()
  expect(cache).toContain(`pivotCacheId="${definitionId}"`)
  expect(pivotDefinition).not.toContain(`pivotCacheId="${definitionId}"`)
  expect(timelineDefinition).toContain('<d v="2024-01-03T00:00:00"/>')
  expect(timelineDefinition).toContain('containsDate="1"')
  expect(pivotDefinition).toContain('<s v="2024-01-03"/>')
  expect(timelineDefinition).toContain('timelineData="1"')
  expect(await pack.file('xl/workbook.xml')!.async('string')).toContain('timelineCachePivotCaches')
  expect(cache).toContain('sourceName="Date"')
  expect(cache).toContain('minimalRefreshVersion=')
  expect(await pack.file('xl/drawings/drawing1.xml')!.async('string')).toContain('2012/timeslicer')
  const reopened = await openBrowserWorkbook(bytes, 'dates.xlsx')
  const [restored] = await reopened.readTimelines()
  expect(restored).toMatchObject(timeline)
  await reopened.applyVisuals([], undefined, {
    timelines: [{ ...timeline, ...restored!, range: null }],
    removals: [],
  })
  const clear = await openBrowserWorkbook(await reopened.save(), 'dates.xlsx')
  expect(await clear.readTimelines()).toMatchObject([{ range: null, name: restored!.name }])
  await clear.applyVisuals([], undefined, { timelines: [], removals: [restored!] })
  const removed = await JSZip.loadAsync(await clear.save())
  expect(removed.file(restored!.cachePath)).toBeNull()
  expect(removed.file(restored!.partPath)).toBeNull()
  expect(removed.file('xl/pivotCache/pivotCacheDefinition2.xml')).toBeNull()
  expect(await removed.file('xl/workbook.xml')!.async('string')).not.toContain(
    'timelineCachePivotCaches',
  )
  expect(await removed.file('xl/workbook.xml')!.async('string')).not.toContain('timelineCacheRef')
  expect(await removed.file('xl/drawings/drawing1.xml')!.async('string')).not.toContain(
    '2012/timeslicer',
  )
  for (const path of [
    'xl/slicers/slicer1.xml',
    'xl/slicerCaches/slicerCache1.xml',
    'custom/owned.xml',
  ]) {
    expect(await removed.file(path)!.async('string')).toBe(await pack.file(path)!.async('string'))
  }
})

it('keeps the other timeline and source records when two date fields share a worksheet', async () => {
  const zip = fixture()
  const january = 2024 * 12
  const dateField = (name: string) =>
    `<cacheField name="${name}"><sharedItems containsDate="1" count="1"><d v="2024-01-08T00:00:00"/></sharedItems></cacheField>`
  zip.file(
    'xl/pivotCache/pivotCacheDefinition1.xml',
    PIVOT_CACHE.replace('count="1"><cacheField', 'count="3"><cacheField').replace(
      '</cacheFields>',
      dateField('Start') + dateField('End') + '</cacheFields>',
    ),
  )
  const root = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
  zip.file(
    'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels',
    `<Relationships><Relationship Id="rId1" Type="${root}pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>`,
  )
  const records =
    '<pivotCacheRecords count="1"><r><x v="0"/><x v="0"/><x v="0"/></r></pivotCacheRecords>'
  zip.file('xl/pivotCache/pivotCacheRecords1.xml', records)
  const book = await openBrowserWorkbook(
    await zip.generateAsync({ type: 'uint8array' }),
    'dates.xlsx',
  )
  const timeline = (name: string) => ({
    worksheetPath: control.worksheetPath,
    pivotPath: control.pivotPath,
    sourceName: name,
    caption: name,
    minMonth: january,
    maxMonth: january,
    range: null,
  })
  await book.applyVisuals([], undefined, {
    timelines: [timeline('Start'), timeline('End')],
    removals: [],
  })
  const first = await openBrowserWorkbook(await book.save(), 'dates.xlsx')
  const [start, end] = await first.readTimelines()
  expect(start!.partPath).toBe(end!.partPath)
  expect(start!.cachePath).not.toBe(end!.cachePath)
  await first.applyVisuals([], undefined, { timelines: [], removals: [start!] })
  const bytes = await first.save()
  const restored = await openBrowserWorkbook(bytes, 'dates.xlsx')
  expect((await restored.readTimelines()).map((entry) => entry.sourceName)).toEqual(['End'])
  const pack = await JSZip.loadAsync(bytes)
  expect(await pack.file('xl/pivotCache/pivotCacheRecords1.xml')!.async('string')).toBe(records)
  expect(pack.file('xl/pivotCache/pivotCacheRecords2.xml')).toBeNull()
  expect(await pack.file('xl/pivotCache/pivotCacheRecords3.xml')!.async('string')).toBe(records)
  const drawing = await pack.file('xl/drawings/drawing1.xml')!.async('string')
  expect(drawing).toContain('name="End"')
  expect(drawing).not.toContain('name="Start"')
})
