/** Two-dimensional plot families that can share a category and value axis pair. */
export const CATEGORY_COMBO_PLOTS = ['barChart', 'areaChart', 'lineChart'] as const
export type ComboPlotFamily = (typeof CATEGORY_COMBO_PLOTS)[number]

export function isCategoryComboPlot(type: string | undefined): type is ComboPlotFamily {
  return CATEGORY_COMBO_PLOTS.some(family => family === type)
}
