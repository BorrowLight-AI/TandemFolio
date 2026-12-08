/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import type { CustomTableStyle } from './desktop-api'

export const xlsxTableStyles = Object.entries({ Light: 21, Medium: 28, Dark: 11 }).flatMap(
  ([family, count]) => Array.from({ length: count }, (_, index) => `TableStyle${family}${index + 1}`),
)

export function resolveTableStyle(name: string, custom: readonly CustomTableStyle[] = []): string {
  const match = name.toLowerCase()
  const style = custom.find(item => item.name.toLowerCase() === match)?.name ??
    xlsxTableStyles.find(item => item.toLowerCase() === match)
  if (!style) throw new Error(`Unknown Excel table style: ${name}`)
  return style
}
