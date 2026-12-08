/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'

import {
  applyCellEditsToXlsx,
  assertOnlyTouchedEntriesChanged,
} from '../src/gateway/xlsx-gateway'
import { applyFilterState, FilterEditError } from '../src/gateway/xlsx-filter'
import { buildStructureFixture } from './fixture-builder'

const AREA = { startRow: 0, endRow: 9, startColumn: 0, endColumn: 3 }

const worksheet = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>Name</t></is></c></row>
    <row r="2"><c r="A2"><v>1</v></c></row>
    <row r="3" hidden="1"><c r="A3"><v>2</v></c></row>
    <row r="5" ht="20" customHeight="1"><c r="A5"><v>4</v></c></row>
  </sheetData>
</worksheet>`

describe('applyFilterState', () => {
  it('writes a values filter with hidden rows and creates missing row elements', () => {
    const xml = applyFilterState(worksheet, {
      sheetName: 'Data',
      filter: {
        range: AREA,
        columns: [{ colId: 0, values: ['1', '4'], blank: true }],
      },
      hiddenRows: [2, 3],
      visibilityRange: AREA,
    })
    expect(xml).toContain(
      '<autoFilter ref="A1:D10"><filterColumn colId="0">'
      + '<filters blank="1"><filter val="1"/><filter val="4"/></filters>'
      + '</filterColumn></autoFilter>',
    )
    // Row 3 (index 2) stays hidden, row 4 (index 3) has no element yet and is
    // created hidden, row 5 keeps its height and gets unhidden semantics.
    expect(xml).toContain('<row r="3" hidden="1">')
    expect(xml).toContain('<row r="4" hidden="1"/>')
    expect(xml).toContain('<row r="5" ht="20" customHeight="1">')
    // Header row is never touched.
    expect(xml).toContain('<row r="1">')
  })

  it('unhides previously hidden rows that the filter no longer excludes', () => {
    const xml = applyFilterState(worksheet, {
      sheetName: 'Data',
      filter: { range: AREA, columns: [] },
      hiddenRows: [],
      visibilityRange: AREA,
    })
    expect(xml).toContain('<row r="3"><c r="A3">')
    expect(xml).toContain('<autoFilter ref="A1:D10"/>')
  })

  it('replaces an existing autoFilter in place and can remove it', () => {
    const withFilter = `<worksheet><sheetData><row r="2" hidden="1"><c r="A2"><v>1</v></c></row></sheetData><autoFilter ref="A1:B5"><filterColumn colId="1"><filters><filter val="x"/></filters></filterColumn></autoFilter><mergeCells count="1"><mergeCell ref="C1:D1"/></mergeCells></worksheet>`
    const replaced = applyFilterState(withFilter, {
      sheetName: 'Data',
      filter: { range: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 1 }, columns: [] },
      hiddenRows: [],
      visibilityRange: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 1 },
    })
    expect(replaced).toContain('<autoFilter ref="A1:B5"/><mergeCells')
    expect(replaced).not.toContain('filterColumn')
    expect(replaced).toContain('<row r="2"><c r="A2">')

    const removed = applyFilterState(withFilter, {
      sheetName: 'Data',
      filter: null,
      hiddenRows: [],
      visibilityRange: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 1 },
    })
    expect(removed).not.toContain('autoFilter')
    expect(removed).toContain('<row r="2"><c r="A2">')
  })

  it('serializes custom criteria and rejects unknown operators', () => {
    const xml = applyFilterState(worksheet, {
      sheetName: 'Data',
      filter: {
        range: AREA,
        columns: [{
          colId: 2,
          customs: {
            and: true,
            filters: [
              { val: 5, operator: 'greaterThan' },
              { val: '*end', operator: 'equal' },
            ],
          },
        }],
      },
      hiddenRows: [],
      visibilityRange: AREA,
    })
    expect(xml).toContain(
      '<filterColumn colId="2"><customFilters and="1">'
      + '<customFilter operator="greaterThan" val="5"/><customFilter val="*end"/>'
      + '</customFilters></filterColumn>',
    )
    expect(() => applyFilterState(worksheet, {
      sheetName: 'Data',
      filter: {
        range: AREA,
        columns: [{ colId: 0, customs: { filters: [{ val: 1, operator: 'aboveAverage' }] } }],
      },
      hiddenRows: [],
      visibilityRange: AREA,
    })).toThrow(FilterEditError)
  })

  it('escapes filter values', () => {
    const xml = applyFilterState(worksheet, {
      sheetName: 'Data',
      filter: {
        range: AREA,
        columns: [{ colId: 0, values: ['a<b>&"\''] }],
      },
      hiddenRows: [],
      visibilityRange: AREA,
    })
    expect(xml).toContain('<filter val="a&lt;b&gt;&amp;&quot;&apos;"/>')
  })
})

describe('filter save integration', () => {
  it('writes the autoFilter through the preservation pipeline', async () => {
    const mutation = await applyCellEditsToXlsx(
      await buildStructureFixture(),
      [],
      [],
      [],
      undefined,
      [{
        sheetName: 'Data',
        filter: {
          range: { startRow: 0, endRow: 9, startColumn: 0, endColumn: 3 },
          columns: [{ colId: 0, values: ['1', '10'] }],
        },
        hiddenRows: [1, 3],
        visibilityRange: { startRow: 0, endRow: 9, startColumn: 0, endColumn: 3 },
      }],
    )
    expect(() => assertOnlyTouchedEntriesChanged(mutation)).not.toThrow()
    expect(mutation.touchedEntries).toContain('xl/worksheets/sheet1.xml')
    const zip = await JSZip.loadAsync(mutation.buffer)
    const sheet = await zip.file('xl/worksheets/sheet1.xml')?.async('text')
    expect(sheet).toContain('<autoFilter ref="A1:D10"><filterColumn colId="0">')
    expect(sheet).toContain('<row r="2" hidden="1">')
    expect(sheet).toContain('<row r="4" hidden="1">')
    expect(sheet).toContain('<row r="10"><c r="A10">')
  })
})

describe('table filter save routing', () => {
  const range = { startRow: 0, endRow: 4, startColumn: 1, endColumn: 3 }
  async function source(attributes = '', autoFilter = '<autoFilter ref="B1:D5"/>') {
    const zip = await JSZip.loadAsync(await buildStructureFixture())
    const sheet = 'xl/worksheets/sheet1.xml'
    const xml = (await zip.file(sheet)!.async('text')).replace(/<autoFilter[^>]*\/>/, '')
    zip.file(
      sheet,
      xml.replace(
        '</worksheet>',
        '<tableParts count="1"><tablePart r:id="rTable"/></tableParts></worksheet>',
      ),
    )
    zip.file(
      'xl/worksheets/_rels/sheet1.xml.rels',
      '<Relationships><Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/sales.xml" Id="rTable"/></Relationships>',
    )
    zip.file(
      'xl/tables/sales.xml',
      `<table name="Sales" ref="B1:D5" ${attributes}>${autoFilter}<tableColumns/></table>`,
    )
    return zip.generateAsync({ type: 'nodebuffer' })
  }

  it('keeps the totals row and other table metadata intact when criteria are set or cleared', async () => {
    const state = {
      sheetName: 'Data',
      filter: {
        range,
        columns: [{ colId: 1, customs: { filters: [{ val: 7, operator: 'greaterThan' }] } }],
      },
      visibilityRange: range,
      hiddenRows: [2, 4],
    }
    const first = await applyCellEditsToXlsx(
      await source('totalsRowCount="1"'),
      [],
      [],
      [],
      undefined,
      [state],
    )
    const zip = await JSZip.loadAsync(first.buffer)
    const table = await zip.file('xl/tables/sales.xml')!.async('text')
    expect(table).toContain('<autoFilter ref="B1:D4"><filterColumn colId="1"><customFilters>')
    expect(table).toContain('operator="greaterThan" val="7"')
    const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
    expect(sheet).not.toContain('<autoFilter')
    expect(sheet).not.toMatch(/<row[^>]*r="5"[^>]*hidden="1"/)
    const cleared = await applyCellEditsToXlsx(first.buffer, [], [], [], undefined, [
      { ...state, filter: null, hiddenRows: [] },
    ])
    const reopened = await JSZip.loadAsync(cleared.buffer)
    expect(await reopened.file('xl/tables/sales.xml')!.async('text')).toContain(
      '<autoFilter ref="B1:D4"/><tableColumns/>',
    )
  })

  it('rejects a filter spanning a table boundary before writing the package', async () => {
    const crossing = { ...range, startColumn: 0 }
    await expect(
      applyCellEditsToXlsx(await source(), [], [], [], undefined, [
        {
          sheetName: 'Data',
          filter: { range: crossing, columns: [] },
          visibilityRange: crossing,
          hiddenRows: [],
        },
      ]),
    ).rejects.toThrow(/table boundary/)
  })

  it('retains native sort conditions while changing table criteria and protects unsupported filters', async () => {
    const sort = '<sortState ref="B2:D5"><sortCondition ref="D2:D5"/></sortState>'
    const criteria = {
      sheetName: 'Data',
      filter: { range, columns: [{ colId: 0, values: ['a'] }] },
      visibilityRange: range,
      hiddenRows: [],
    }
    const native = await source('', `<autoFilter ref="B1:D5">${sort}</autoFilter>`)
    const saved = await applyCellEditsToXlsx(native, [], [], [], undefined, [criteria])
    const zip = await JSZip.loadAsync(saved.buffer)
    expect(await zip.file('xl/tables/sales.xml')!.async('text')).toContain(sort + '</autoFilter>')
    const unsupported = await source(
      '',
      '<autoFilter ref="B1:D5"><filterColumn colId="1"><top10 val="3"/></filterColumn></autoFilter>',
    )
    await expect(
      applyCellEditsToXlsx(unsupported, [], [], [], undefined, [criteria]),
    ).rejects.toThrow(/unsupported table filter/)
  })

  it('removes a headerless table’s filter buttons', async () => {
    const result = await applyCellEditsToXlsx(
      await source('headerRowCount="0"'),
      [],
      [],
      [],
      undefined,
      [
        {
          sheetName: 'Data',
          filter: null,
          visibilityRange: range,
          hiddenRows: [],
        },
      ],
    )
    const zip = await JSZip.loadAsync(result.buffer)
    expect(await zip.file('xl/tables/sales.xml')!.async('text')).not.toContain('<autoFilter')
  })
})
