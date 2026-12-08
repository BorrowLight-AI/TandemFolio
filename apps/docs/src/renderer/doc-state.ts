// Modified by TandemFolio contributors for live header/footer revision display.
/**
 * Shared document-state types and header/footer helpers used by App.tsx and
 * the extracted action modules (file-actions, review-actions, …).
 */
import { applyHeaderFooterDecisions, hfContentFromXml, sectionReferenceEdits } from '@genoffice/docx-engine'
import type { HeaderFooter, HeaderFooterRevision, HfPartInfo, ParsedDocFull, SectionInfo } from '@genoffice/docx-engine'

/** first-page / even-page header & footer variants */
export type HfVariantKey = 'headerFirst' | 'footerFirst' | 'headerEven' | 'footerEven'
export type HfVariantsState = Record<HfVariantKey, HeaderFooter | null>
export type HfView = 'default' | 'first' | 'even'

export const EMPTY_HF_VARIANTS: HfVariantsState = {
  headerFirst: null,
  footerFirst: null,
  headerEven: null,
  footerEven: null,
}

export interface DocState {
  parsed: ParsedDocFull
  /** null until a new document is saved for the first time */
  filePath: string | null
  fileName: string
  hash: string
  /** created from the built-in blank template (its numbering ids are known) */
  isBlank?: boolean
  /** desired open password is set for the next save; toggled via Review > Protect */
  encrypted?: boolean
}

/** A restored recovery snapshot has not reached the original path yet. */
export function openedFileStartsDirty(result: { recovered?: boolean }): boolean {
  return result.recovered === true
}

/** Pending numbering definitions to append (saved via SaveOptions.numbering) */
export interface PendingNumbering {
  newDefs: Array<{
    numId: string
    kind: 'bullet' | 'ordered'
    levels?: import('@genoffice/docx-engine').CustomNumberingLevel[]
  }>
  restartNums: Array<{
    numId: string
    abstractNumId: string
    startOverrides: Record<number, number>
  }>
}

export function hfFromPart(part: HfPartInfo | null | undefined): HeaderFooter | null {
  // image-only parts (logo headers/footers) are not empty — the canvas path
  // (hfHasVisibleContent) already counts images; keep both checks aligned
  if (
    !part ||
    (!part.text && !part.hasPageNumber && part.paras.length === 0 && !part.images?.length)
  )
    return null
  return {
    text: part.text,
    pageNumber: part.hasPageNumber,
    paras: part.paras.length > 0 ? part.paras : undefined,
  }
}

export function reviewedHeaderFooterParts(
  parts: Record<string, HfPartInfo> = {},
  review: HeaderFooterRevision[] | null,
  doc?: Pick<ParsedDocFull, 'styles' | 'themeColors'>,
) {
  if (!review?.some((r) => r.decision)) return parts
  const out = { ...parts }
  for (const [id, part] of Object.entries(parts)) {
    if (!part.source) continue
    const decisions = review.filter((r) => r.decision && r.part === part.source!.path)
    if (!decisions.length) continue
    const hidden = new Set<string>()
    const xml = applyHeaderFooterDecisions(part.source.xml, decisions, hidden)
    out[id] = {
      ...part,
      ...hfContentFromXml(xml, doc?.themeColors, doc?.styles, part.source.tableMedia),
      images: part.images?.filter((image) => !image.revisionId || !hidden.has(image.revisionId)),
    }
  }
  return out
}

export function reviewedHeaderFooterSections(
  sections: SectionInfo[], parts: Record<string, HfPartInfo> | undefined, review: HeaderFooterRevision[] | null,
) {
  const edits = sectionReferenceEdits(sections, parts, review)
  if (!edits.length) return sections
  const result = sections.slice()
  for (const { sectionIndex, kind, variant, to } of edits) {
    const key = kind === 'header' ? 'headerRefs' : 'footerRefs'
    const section = result[sectionIndex]!
    const refs = { ...section[key] }
    if (to === null) delete refs[variant]
    else refs[variant] = to
    result[sectionIndex] = { ...section, [key]: refs }
  }
  return result
}

/**
 * Variant a resting canvas header/footer area shows (no variant chip picked):
 * the header area sits on page 1 (titlePg -> first-page variant, blank when
 * that part is absent — Word semantics), the footer area on the last page.
 */
export function restingHfAreaVariant(
  kind: 'header' | 'footer',
  opts: { titlePg: boolean; evenOddHf: boolean; pageCount: number; lastPageNo?: number },
): HfView {
  if (kind === 'header') return opts.titlePg ? 'first' : 'default'
  if (opts.titlePg && opts.pageCount <= 1) return 'first'
  if (opts.evenOddHf && (opts.lastPageNo ?? opts.pageCount) % 2 === 0) return 'even'
  return 'default'
}

export function hfVariantsFromParsed(parsed: ParsedDocFull): HfVariantsState {
  return {
    headerFirst: hfFromPart(parsed.headerFirst),
    footerFirst: hfFromPart(parsed.footerFirst),
    headerEven: hfFromPart(parsed.headerEven),
    footerEven: hfFromPart(parsed.footerEven),
  }
}
