/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import type { WorkbookRichRun } from '../shared/desktop-api'

export function readUnderline(xml: string): Pick<WorkbookRichRun, 'underline' | 'underlineStyle'> {
  const tag = /<u\b[^>]*>/.exec(xml)?.[0]
  const value = tag && /\bval=["']([^"']*)["']/.exec(tag)?.[1]
  if (!tag || value === 'none' || value === '0' || value === 'false') return { underline: false }
  if (value === 'double' || value === 'singleAccounting' || value === 'doubleAccounting') {
    return { underline: true, underlineStyle: value }
  }
  return { underline: true }
}

export function serializeRichRuns(runs: readonly WorkbookRichRun[]): string {
  return runs
    .map(
      (run) =>
        `<r>${serializeRunProperties(run)}<t xml:space="preserve">${escapeXmlText(run.text)}</t></r>`,
    )
    .join('')
}

/// `<rPr>` for one inline-string run; empty string when the run is plain.
function serializeRunProperties(run: WorkbookRichRun): string {
  const parts: string[] = []
  if (run.bold) parts.push('<b/>')
  if (run.italic) parts.push('<i/>')
  if (run.strikethrough) parts.push('<strike/>')
  if (run.underline) parts.push(run.underlineStyle ? `<u val="${run.underlineStyle}"/>` : '<u/>')
  if (run.size !== undefined) parts.push(`<sz val="${run.size}"/>`)
  if (run.color !== undefined) {
    const hex = run.color.replace(/^#/, '').toUpperCase()
    if (/^[0-9A-F]{6}$/.test(hex)) parts.push(`<color rgb="FF${hex}"/>`)
  }
  if (run.family !== undefined) {
    parts.push(`<rFont val="${escapeXmlAttribute(run.family)}"/>`)
  }
  if (run.vertAlign !== undefined) parts.push(`<vertAlign val="${run.vertAlign}"/>`)
  return parts.length === 0 ? '' : `<rPr>${parts.join('')}</rPr>`
}

export function escapeXmlText(input: string): string {
  return input.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;')
}

export function escapeXmlAttribute(input: string): string {
  return escapeXmlText(input).replaceAll('"', '&quot;').replaceAll("'", '&apos;')
}
