// Modified by TandemFolio contributors for community #2225 PivotTable value display modes.
export const PIVOT_SHOW_DATA_AS = [
  'percentOfTotal',
  'percentOfRow',
  'percentOfCol',
  'percentOfParentRow',
  'percentOfParentCol',
  'index',
  'percentOf',
  'percentOfParent',
  'difference',
  'percentDiff',
  'runTotal',
  'percentOfRunningTotal',
  'rankAscending',
  'rankDescending',
] as const
export type PivotShowDataAs = (typeof PIVOT_SHOW_DATA_AS)[number]

/// Modes that reference a base field (the "Base field" picker of Excel's Show
/// Value As dialog): everything except the pure-ratio and index modes.
export const PIVOT_SHOW_DATA_AS_BASE_FIELD: readonly PivotShowDataAs[] = [
  'percentOf',
  'percentOfParent',
  'difference',
  'percentDiff',
  'runTotal',
  'percentOfRunningTotal',
  'rankAscending',
  'rankDescending',
]

/// Modes that also reference a base item of the base field (the "Base item"
/// picker): the difference/percent family. rank/runTotal/parent modes keep
/// baseItem at 0.
export const PIVOT_SHOW_DATA_AS_BASE_ITEM: readonly PivotShowDataAs[] = [
  'percentOf',
  'difference',
  'percentDiff',
]

export function showDataAsNeedsBaseField(mode: PivotShowDataAs): boolean {
  return PIVOT_SHOW_DATA_AS_BASE_FIELD.includes(mode)
}

export function showDataAsNeedsBaseItem(mode: PivotShowDataAs): boolean {
  return PIVOT_SHOW_DATA_AS_BASE_ITEM.includes(mode)
}

/// OOXML dataField@showDataAs spelling: our "% Of…" mode is plain "percent" in
/// the file (ECMA-376 ST_ShowDataAs); every other mode writes its own name.
export function showDataAsToOoxml(mode: PivotShowDataAs): string {
  return mode === 'percentOf' ? 'percent' : mode
}

/// Inverse of showDataAsToOoxml; null = not a supported showDataAs value.
export function showDataAsFromOoxml(value: string): PivotShowDataAs | null {
  if (value === 'percent') return 'percentOf'
  return isPivotShowDataAs(value) ? value : null
}

/// Excel's special dataField@baseItem values for "(previous)" / "(next)"
/// (MS-XLSB iBaseItem, reused by OOXML): an index larger than any item list.
/// Recognized only to fail closed on files that carry them.
export const PIVOT_BASE_ITEM_PREVIOUS = 1048828
export const PIVOT_BASE_ITEM_NEXT = 1048829

/// Modes that keep the General number format (no implicit 0.00%).
const NON_PERCENT_MODES: readonly string[] = [
  'difference',
  'runTotal',
  'rankAscending',
  'rankDescending',
  'index',
]

/// Percent modes default to Excel's 0.00% (numFmtId 10); difference, running
/// total, ranks and index stay General.
export function showDataAsIsPercent(mode: PivotShowDataAs | undefined): boolean {
  return mode !== undefined && !NON_PERCENT_MODES.includes(mode)
}

export function isPivotShowDataAs(value: string): value is PivotShowDataAs {
  return (PIVOT_SHOW_DATA_AS as readonly string[]).includes(value)
}

// MS-XLSX §2.2.4.5. These modes belong to the Office 2010 extension.
export const PIVOT_SHOW_AS_EXT = '{E15A36E0-9728-4E99-A89B-3F7291B0FE68}'
export const X14_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
export function isX14ShowDataAs(mode: PivotShowDataAs): boolean {
  return (
    mode === 'rankAscending' ||
    mode === 'rankDescending' ||
    mode === 'percentOfParent' ||
    mode === 'percentOfParentRow' ||
    mode === 'percentOfParentCol' ||
    mode === 'percentOfRunningTotal'
  )
}
