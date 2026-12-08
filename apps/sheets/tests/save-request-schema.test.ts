/**
 * The main process parses every save through workbookSaveRequestSchema, so its
 * "at least one edit" refine must exempt explicit Save As — a clean workbook
 * saved to a new path is a valid request with nothing to apply.
 */
import { describe, expect, it } from 'vitest'
import { workbookSaveRequestSchema } from '../src/shared/desktop-api'

function emptyRequest(mode: 'save' | 'save-as') {
  return {
    sessionId: '5d4f6f7a-1c2b-4e3d-9a8f-0b1c2d3e4f5a',
    mode,
    edits: [],
    structuralOps: [],
    chartEdits: [],
    visualEdits: [],
    visualAdditions: [],
    tableAdditions: [],
    pivotAdditions: [],
    sheetOps: [],
    sheetOrder: [],
    filterStates: [],
    hyperlinkEdits: [],
    cfStates: [],
    dvStates: [],
    pageSetupStates: [],
    noteStates: [],
    formulaValues: [],
    pivotCacheRefreshPaths: [],
    pivotRefreshUpdates: [],
    sheetProtections: [],
    sparklineAdditions: [],
    definedNamesState: null,
  }
}

describe('workbookSaveRequestSchema', () => {
  it('accepts cached results for a live formula graph larger than the cell edit batch', () => {
    const formulaValues = Array.from({ length: 10_002 }, (_, row) => ({
      sheetId: 'sheet-1', row, column: 0, value: row + 5,
    }))
    expect(workbookSaveRequestSchema.safeParse({ ...emptyRequest('save-as'), formulaValues }).success).toBe(true)
  })

  it('accepts an empty save-as request', () => {
    expect(() => workbookSaveRequestSchema.parse(emptyRequest('save-as'))).not.toThrow()
  })

  it('still rejects an empty ordinary save', () => {
    expect(() => workbookSaveRequestSchema.parse(emptyRequest('save'))).toThrow(/at least one edit/)
  })

  it('accepts a native theme-only ordinary save', () => {
    expect(() =>
      workbookSaveRequestSchema.parse({
        ...emptyRequest('save'),
        themeState: {
          colors: {
            name: 'Forest',
            values: [
              '#FFFFFF', '#1E2B20', '#E9F2EB', '#375E43', '#217346', '#4EA72E',
              '#92D050', '#FFC000', '#3E8E8B', '#70AD47', '#217346', '#954F72',
            ],
          },
        },
      }),
    ).not.toThrow()
  })

  it('accepts a workbook-protection-only ordinary save', () => {
    expect(() =>
      workbookSaveRequestSchema.parse({
        ...emptyRequest('save'),
        workbookProtectionState: { lockStructure: true },
      }),
    ).not.toThrow()
  })

  it('accepts an allow-edit-range-only ordinary save', () => {
    expect(() =>
      workbookSaveRequestSchema.parse({
        ...emptyRequest('save'),
        protectedRangeStates: [
          { sheetId: 'sheet-1', ranges: [{ name: 'Inputs', sqref: 'B2:B10' }] },
        ],
      }),
    ).not.toThrow()
  })
})
