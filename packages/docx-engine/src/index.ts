// Modified by TandemFolio contributors: resolve Word paragraph-mark revisions through the mounted editor.
export * from './types'
export { applyTrackedChangesXml, readTrackedChangeRecords, type TrackedChangeRecord } from './revision-xml'
export { parseFontTable } from './font-table'
export { hfContentFromXml, parseDocx, styleRunFormat, type ParseExtras } from './parse'
export {
  saveDocx,
  findChartWorkbookPath,
  readDocxPartBase64,
  type SaveBlock,
  type SaveNote,
  type SaveOptions,
  type StyleUpsert,
  type ParsedDocFull,
} from './patch'
export {
  TABLE_HEADER_FILL,
  applyImageWrap,
  applyImageZOrder,
  buildAnchoredTextboxParagraphXml,
  buildShapeParagraphXml,
  buildTextboxParagraphXml,
  buildWordArtParagraphXml,
  type AnchoredTextboxOptions,
  type TextboxContentParagraph,
  generateCaptionXml,
  generateIndexFieldXml,
  generateParagraphXml,
  generateTableModelXml,
  nextBookmarkIdAllocator,
  generateTableXml,
  generateTocFieldXml,
  mergePPrFormat,
  setPPrChange,
  stripPPrChange,
  setParagraphMarkRevision,
  patchFieldParagraphXml,
  patchImageParagraphXml,
  patchMathTokens,
  patchTableCellTexts,
  patchTextboxHeights,
  patchTextboxParas,
  patchTextboxSizes,
  patchShapeStyles,
  type ShapeStylePatch,
  patchDrawingExtent,
  buildLineParagraphXml,
  LINE_KINDS,
  type TextboxSizePatch,
  type CellParaPatch,
  type CellParagraphReview,
  type CellTextsPatch,
  type ReviewedTableRows,
  clearRowRevision,
  patchReviewedRows,
  type FieldTextPatch,
  type GenerateContext,
  type ImagePatch,
  type TextboxParaPatch,
  type TextboxParasPatchSet,
  type TableGenOptions,
  type TocEntry,
} from './generate'
export {
  buildChartPartXml,
  buildChartWorkbookXlsxBase64,
  patchChartWorkbookXlsxBase64,
  parseChartPartXml,
  patchChartPartXml,
  lumHex,
  CHART_WORKBOOK_REL_TYPE,
  type ChartPatch,
  type ChartSeriesPatch,
} from './chart'
export {
  latexToOmml,
  mathParagraphXml,
  mathTokensOf,
  ommlFragmentsOf,
  ommlToLatex,
  ommlToMathML,
} from './math'
export { scanBody, type BodyElement, type BodyScan } from './scan'
export {
  BLANK_BULLET_NUM_ID,
  BLANK_ORDERED_NUM_ID,
  buildBlankDocx,
  type BlankDocxOptions,
  type CustomNumberingLevel,
} from './blank'
export {
  DEFAULT_SECTION,
  applySectionSettings,
  applyPageNumType,
  applySectionStartType,
  applySectionTitlePage,
  readPageColor,
  readSections,
  readSectionSettings,
  sectionSettingsFromXml,
} from './section'
export { nextNoteId, parseNotesXml, noteRevisions, reviewedNotes, comparisonNotes, type NoteKind } from './notes'
export { readWatermarkText } from './watermark'
export {
  INK_NAME_PREFIX,
  anchoredInkRunXml,
  findInkRuns,
  injectInkRunsIntoParagraph,
  stripInkRuns,
} from './ink'
export { bibliographyLine, citationText, parseSourcesXml } from './sources'
export { readThemeColors, readThemeFonts } from './theme'
export { hashProtectionPassword, verifyProtectionPassword } from './protection'
export { decodeSymbolChar, decodeSymbolText, isSymbolFont, toSymbolPua } from './symbol-fonts'
export {
  bulletMarkerScale,
  computeListMarkerInfos,
  computeListMarkers,
  customEnumItems,
  formatNumber,
  markerTabAdvance,
  type ListItemRef,
  type ListMarkerInfo,
} from './list-markers'

export { compareDocuments, comparisonBlockText, comparisonParagraphPairs, comparisonTextMoves, type CompareOptions, type CompareGranularity, type CompareIgnore } from './compare'
export { applyHeaderFooterDecisions, headerFooterSlots, headerFooterRevisions, sectionReferenceEdits, sectionStoryPairs, type HeaderFooterRevision, type HeaderFooterSlot } from './header-footer-review'
