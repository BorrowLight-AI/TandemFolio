// Modified by TandemFolio contributors for the community #2194 PivotTable aggregations.
export const STATISTICAL_PIVOT_AGGREGATIONS = ['stdDev', 'stdDevp', 'var', 'varp'] as const
type StatisticalAggregation = (typeof STATISTICAL_PIVOT_AGGREGATIONS)[number]
export const PIVOT_AGGREGATIONS = [
  'sum',
  'count',
  'average',
  'max',
  'min',
  ...STATISTICAL_PIVOT_AGGREGATIONS,
] as const
export type PivotAggregation = (typeof PIVOT_AGGREGATIONS)[number]

export const PIVOT_AGG_CAPTIONS: Record<PivotAggregation, string> = {
  sum: 'Sum',
  count: 'Count',
  average: 'Average',
  max: 'Max',
  min: 'Min',
  stdDev: 'StdDev',
  stdDevp: 'StdDevp',
  var: 'Var',
  varp: 'Varp',
}

export function isStatisticalPivotAggregation(value: string): value is StatisticalAggregation {
  return STATISTICAL_PIVOT_AGGREGATIONS.some((mode) => mode === value)
}

/** Welford's update avoids subtracting two nearly equal sums of squares. */
export function statisticalPivotValue(
  mode: StatisticalAggregation,
  values: readonly unknown[],
): number | null {
  let count = 0
  let mean = 0
  let m2 = 0
  for (const value of values) {
    if (typeof value !== 'number' || !Number.isFinite(value)) continue
    count++
    const delta = value - mean
    mean += delta / count
    m2 += delta * (value - mean)
  }
  const divisor = mode === 'stdDev' || mode === 'var' ? count - 1 : count
  if (divisor <= 0) return null
  const variance = m2 / divisor
  return mode === 'stdDev' || mode === 'stdDevp' ? Math.sqrt(variance) : variance
}
