// Modified by TandemFolio contributors: exact-session document replacement and recovery.
import {
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useReducer,
  useRef,
  useState,
  useSyncExternalStore,
} from 'react'
import type { CSSProperties, MouseEvent as ReactMouseEvent } from 'react'
import { EditorContent, useEditor } from '@tiptap/react'
import type { Editor } from '@tiptap/core'
import { DOMParser as PmDOMParser } from '@tiptap/pm/model'
import { NodeSelection } from '@tiptap/pm/state'
import { markdownPasteHtml } from './editor/markdown-paste'
import {
  type Block,
  type CommentInfo,
  type CustomNumberingLevel,
  type DocProtection,
  type HeaderFooter,
  type HeaderFooterRevision,
  type HfImage,
  type NoteInfo,
  type SectionInfo,
  type SectionSettings,
  type SourceInfo,
  type StyleUpsert,
  type ThemeColors,
  type ThemeFonts,
} from '@genoffice/docx-engine'
import { parseDocx, readSections, reviewedNotes } from '@genoffice/docx-engine'
import type { OpenFileResult } from '../shared/lite-api'
import { asianCharCount, countWords, documentTextForWordCount, nonAsianWordCount } from './word-count'
import { CommentsPanel } from './components/CommentsPanel'
import { EquationModal } from './components/EquationModal'
import { HeaderFooterArea } from './components/HeaderFooterArea'
import { PageEndnotes, PageFootnotes } from './components/PageNoteAreas'
import { PaginationPreview } from './components/PaginationPreview'
import {
  appendEndnotesBlock,
  appendFloatSpillBlock,
  assignSections,
  effectiveHfRefs,
  lineStartAnchor,
  liveSections,
  nextLineAnchor,
  measureBlocks,
  docGridPitchPt,
  type LineAnchor,
  pageNumbers,
  sliceWithLineSplit,
  tableRowFlags,
  type BlockBox,
  type BlockMeta,
  type PageNoteItem,
  pageAt,
  singleCutCell,
  columnLayoutSpecs,
  vAlignShiftSpecs,
  sectionWidthSpecs,
  sectionGridPitchPt,
  sectionGridPitchSpecs,
  docCharSpacePt,
  sectionCharSpaceSpecs,
  type ColumnBlockPlacement,
  sectionBidi,
  sectionColGeom,
  sectionColumns,
  sectionFirstPages,
  sectionGeoms,
  sectionPageBox,
  effectiveTopPx,
  effectiveBottomPx,
  endnotesAnchorY,
  formatPageNumber,
  visiblePageCount,
  type SectionGeom,
  type SectionHfHeights,
  type PageSlice,
  type SliceOutputs,
} from './pagination'
import {
  GAP_BAND,
  alignGapHfStrips,
  alignTableGapFills,
  clampCellBoxTops,
  pageBorderStyleOf,
  setFloatVShifts,
  setOversizeClips,
  setPageGaps,
  setRowFills,
  syncAnchorBands,
  syncFloatShifts,
  syncPageBorders,
  type PageGapSpec,
} from './editor/pagination-gaps'
import { setColumnLayout } from './editor/column-layout'
import { syncMarginAnnotations } from './editor/margin-annotations'
import {
  hfHasVisibleContent,
  makeGapHfEl,
  makeHfFloatImgEl,
  type HfFloatBox,
} from './editor/hf-dom'
import {
  estimateFootnoteHeight,
  estimateHfHeight,
  FOOTNOTE_SEPARATOR_H,
  textHasCjk,
} from './line-metrics'
import { saveUntilPersisted } from './save-until-persisted'
import { cachedByDoc } from './doc-cache'
import { useShallowStable, useStableCallbacks } from './use-stable'
import { FindPanel } from './components/FindPanel'
import { ShortcutsDialog } from './components/ShortcutsDialog'
import { WordCountDialog, type DocStats } from './components/WordCountDialog'
import { Ribbon } from './components/Ribbon'
import { computeFormatState } from './components/ribbon-format-state'
import { IconRedo, IconUndo } from './components/icons'
import { EditorLanguageMenu, EditorSaveIcon } from '@genoffice/ui'
import { ToastHost } from './components/toast'
import {
  LinkInsertModal,
  applyParagraphStyle,
  clearParagraphFormatting,
  imageSizeOf,
  insertImageFromDataUrl,
  insertImageViaDialog,
  insertPageBreakAt,
  insertTableAt,
  setParaAttrs,
  type InkPenSettings,
  type RevisionDisplayMode,
  type ViewMode,
} from './components/ribbon-tabs'
import { applyCase, nextCaseMode, selectionText } from './editor/case-transform'
import { stepHangingIndent, stepParagraphIndent } from './editor/indent'
import { ComparePanel } from './components/ComparePanel'
import {
  EditorContextMenu,
  FontDialog,
  ParagraphDialog,
  type ContextMenuState,
} from './components/ContextMenu'
import { PromptModal } from './components/PromptModal'
import { t, useI18n } from './i18n/locale'
import {
  getActiveSubEditor,
  setActiveSubEditor,
  subscribeSubEditorState,
} from './editor/active-editor'
import { exportRedlineCopy, type CompareEntry, type DocumentComparisonOptions } from './editor/compare'
import {
  applyDocxDocumentDesign,
  type DocxDocumentDesignField,
  type DocxDocumentDesignState,
} from './editor/document-design'
import { collectHeadings } from './editor/headings'
import { applyTocPageDisplays } from './editor/toc-refresh'
import { setSelectionAlign } from './editor/direction'
import { serializeParagraphTabStops } from './editor/tab-stops'
import {
  insertDocxField,
  type DocxFieldInstruction,
  updateDocxFields,
} from './editor/field-actions'
import {
  collectDocxNotes,
  type ManagedDocxNoteKey,
  type ManagedDocxNoteState,
} from './editor/note-actions'
import { collectDocxSources, upsertDocxSource } from './editor/source-actions'
import { collectDocxComments } from './editor/comments'

import {
  editorExtensions,
  findFloatImageAt,
  resolvedCommentsPluginKey,
  revisionDisplayState,
} from './editor/extensions'
import { type InkAnnotation, type InkTool } from './editor/ink'
import { InkOverlay } from './components/InkOverlay'
import {
  collectRevisions,
  gotoRevision,
  setDocxRevisionTracking,
  type TrackChangesStorage,
} from './editor/revisions'
import { NavPane } from './components/NavPane'
import { Ruler } from './components/Ruler'
import { docBodyFont, docLineFactor, docThemeCss } from './doc-style-css'
import {
  attachMcpLiveSession,
  replaceLiveEditorDocument,
  getLiveEditorActivity,
  readSafeStorageItem,
  subscribeLiveEditorActivity,
  writeSafeStorageItem,
} from '@tandemfolio/host-bridge'
import { McpFullscreenButton } from './host/McpFullscreenButton'
import { createDocxRecoverySnapshot, loadStagedDocx } from './host/docx-commands'
import { buildDocxSelectionContext } from './host/document-context'
import { executeDocxOperation } from './operations/registry'
import { insertSectionBreakAfterBlock, resolveSectionBreakSource } from './editor/section-actions'
import {
  applySectionSettingsOverrides,
  collectSectionSettingsOverrides,
  headerFooterEditAt,
  sectionHeaderFooterEdits,
  isDocxPageNumberFormat,
  setDocumentDifferentOddEvenPages,
  setHeaderFooterValue,
  setHeaderFooterPageNumber,
  setSectionDifferentFirstPage,
  setSectionLayoutOverride,
  setSectionPageNumbering,
  type DocxPageNumberFormat,
  type HeaderFooterEdit,
  type HeaderFooterVariant,
} from './editor/section-layout'
import { isDocDirty } from './doc-dirty'
import {
  EMPTY_HF_VARIANTS,
  hfFromPart,
  reviewedHeaderFooterParts,
  reviewedHeaderFooterSections,
  restingHfAreaVariant,
  type DocState,
  type HfVariantKey,
  type HfVariantsState,
  type HfView,
  type PendingNumbering,
} from './doc-state'
import {
  exportPdf as exportPdfImpl,
  buildDocBytes,
  loadFile as loadFileImpl,
  newFile as newFileImpl,
  save as saveImpl,
  writeRecoveryCopy as writeRecoveryCopyImpl,
  type FileActionContext,
} from './file-actions'
import {
  allocateListNumId as allocateListNumIdImpl,
  continueNumberingAt as continueNumberingAtImpl,
  continueNumbering as continueNumberingImpl,
  createCustomListDef as createCustomListDefImpl,
  restartNumberingAt as restartNumberingAtImpl,
  restartNumbering as restartNumberingImpl,
  type NumberingContext,
} from './numbering-actions'
import {
  addInk as addInkImpl,
  cancelNewComment as cancelNewCommentImpl,
  clearInks as clearInksImpl,
  compareWithFile as compareWithFileImpl,
  deleteComment as deleteCommentImpl,
  deleteNote as deleteNoteImpl,
  handleRevision as handleRevisionImpl,
  removeInks as removeInksImpl,
  replyToComment as replyToCommentImpl,
  resolveComment as resolveCommentImpl,
  startNewComment as startNewCommentImpl,
  submitNewComment as submitNewCommentImpl,
  submitNote as submitNoteImpl,
  submitProtectModal as submitProtectModalImpl,
  toggleProtection as toggleProtectionImpl,
  type NotePrompt,
  type ProtectModalState,
  type ReviewContext,
} from './review-actions'

const IS_MAC = navigator.platform.toLowerCase().includes('mac')

const twipsToPx = (twips: number) => (twips / 1440) * 96

/** tiny stable string hash for decoration keys */
function hashStr(str: string): number {
  let h = 0
  for (let i = 0; i < str.length; i++) h = (h * 31 + str.charCodeAt(i)) | 0
  return h
}

const EMPTY_BLOCKS: Block[] = []

function commitDocumentDesignState(
  state: FileActionContext,
  design: DocxDocumentDesignState,
  fields: readonly DocxDocumentDesignField[],
): void {
  if (fields.includes('pageColor')) {
    state.setPageColor(design.pageColor)
    state.setPageColorDirty(true)
  }
  if (fields.includes('watermark')) {
    state.setWatermark(design.watermark)
    state.setWatermarkDirty(true)
  }
  if (fields.includes('themeFonts')) {
    state.setThemeFonts(design.themeFonts)
    state.setThemeFontsDirty(true)
  }
  if (fields.includes('themeColors')) {
    state.setThemeColors(design.themeColors)
    state.setThemeColorsDirty(true)
  }
  state.dirtyRef.current = true
}

// O(doc) derivations cached by PM doc reference: caret moves and unrelated
// state updates reuse the last result instead of re-walking the whole document
const wordCountOfDoc = cachedByDoc((d) => countWords(documentTextForWordCount(d)))
const revisionCountOfDoc = cachedByDoc((d) => collectRevisions(d).length)

/**
 * Document position of a measured line-start DOM anchor. posAtDOM works from the DOM
 * tree, unlike posAtCoords whose viewport hit-testing returns degenerate positions for
 * lines scrolled off-screen (which misplaced page-break markers into table bodies,
 * inflating the canvas table by a phantom anonymous row and skewing pagination).
 */
function posFromAnchor(view: Editor['view'], anchor: LineAnchor): number | undefined {
  try {
    const pos =
      anchor.node instanceof Element
        ? anchor.node.parentNode
          ? view.posAtDOM(
              anchor.node.parentNode,
              Array.prototype.indexOf.call(anchor.node.parentNode.childNodes, anchor.node),
            )
          : -1
        : view.posAtDOM(anchor.node, anchor.charOffset)
    return pos >= 0 ? pos : undefined
  } catch {
    return undefined
  }
}

/** Clean pasted Word/web HTML: mso conditional comments, <o:p>, and unwrapping <li><p>x</p></li> */
function cleanPastedHtml(html: string): string {
  return unwrapSingleCellTable(
    html
      .replace(/<!--\[if[\s\S]*?<!\[endif\]-->/g, '')
      .replace(/<o:p>[\s\S]*?<\/o:p>/g, '')
      .replace(/<li([^>]*)>\s*<p[^>]*>([\s\S]*?)<\/p>\s*<\/li>/g, '<li$1>$2</li>'),
  )
}

export function unwrapSingleCellTable(html: string): string {
  if (!/<table/i.test(html)) return html
  try {
    const doc = new window.DOMParser().parseFromString(html, 'text/html')
    const body = doc.body
    const tables = body.querySelectorAll('table')
    if (tables.length !== 1) return html
    const table = tables[0]!
    if ((body.textContent ?? '').trim() !== (table.textContent ?? '').trim()) return html
    if ([...body.querySelectorAll('img,svg,video,hr')].some((element) => !table.contains(element))) {
      return html
    }
    const cells = table.querySelectorAll('td,th')
    if (cells.length !== 1 || cells[0]!.querySelector('table')) return html
    return cells[0]!.innerHTML
  } catch {
    return html
  }
}

/** All runs a footnote/endnote reference may live in: paragraph runs, plus table
 *  cell paragraphs (incl. nested tables) — refs inside cells still print their
 *  note at the page bottom like Word */
function blockNoteScanRuns(b: Block): NonNullable<Block['runs']> {
  const out: NonNullable<Block['runs']> = []
  if (b.runs) out.push(...b.runs)
  const walkTable = (table: NonNullable<Block['table']> | undefined): void => {
    for (const row of table?.rows ?? []) {
      for (const cell of row) {
        for (const p of cell.richParas ?? []) out.push(...p.runs)
        for (const nested of cell.nestedTables ?? []) walkTable(nested)
      }
    }
  }
  if (b.table) walkTable(b.table)
  return out
}

/** Footnote area at the top of a page gap (previous page's bottom): absolutely positioned in the content area, double-click an entry to edit */
function makeGapNotesEl(
  items: PageNoteItem[],
  leftPx: number,
  widthPx: number,
  heightPx: number,
  onEdit: (id: string) => void,
): HTMLElement {
  const wrap = document.createElement('div')
  wrap.className = 'page-gap-notes'
  wrap.style.left = `${leftPx}px`
  wrap.style.width = `${widthPx}px`
  wrap.style.height = `${heightPx}px`
  for (const it of items) {
    const row = document.createElement('div')
    row.className = 'page-gap-note'
    row.title = t('appDblclickEditFootnote')
    // entries get fixed heights from the estimates: rendering matches the engine's reservation bookkeeping exactly, no more overflow
    row.style.height = `${it.height}px`
    const sup = document.createElement('sup')
    sup.textContent = String(it.no)
    row.append(sup)
    if (it.richParas) {
      it.richParas.forEach((para, pi) => {
        if (pi > 0) row.append(document.createElement('br'))
        for (const run of para) {
          const span = document.createElement('span')
          span.textContent = run.text
          if (run.bold) span.style.fontWeight = '600'
          if (run.italic) span.style.fontStyle = 'italic'
          const deco = [run.underline && 'underline', run.strike && 'line-through'].filter(Boolean)
          if (deco.length > 0) span.style.textDecoration = deco.join(' ')
          if (run.color) span.style.color = `#${run.color}`
          if (run.sizeHalfPoints) span.style.fontSize = `${run.sizeHalfPoints / 2}pt`
          row.append(span)
        }
      })
    } else {
      const span = document.createElement('span')
      span.textContent = it.text
      row.append(span)
    }
    row.addEventListener('dblclick', () => onEdit(it.id))
    wrap.appendChild(row)
  }
  return wrap
}

function subscribeDocxEditorActivity(listener: () => void): () => void {
  return subscribeLiveEditorActivity(() => {
    if (!getLiveEditorActivity()) {
      // Protected tables and textbox sub-editors intentionally keep pending edits
      // in their own DOM until focus leaves. Flush them into the authoritative
      // ProseMirror document before React releases those node views.
      window.dispatchEvent(new Event('docs-commit-tables'))
    }
    listener()
  })
}

export function App() {
  // subscribe to language switches for re-render; strings all go through module-level t, so memoized callbacks never capture stale closures
  const { lang } = useI18n()
  const editorActive = useSyncExternalStore(
    subscribeDocxEditorActivity,
    getLiveEditorActivity,
    () => true,
  )
  const [doc, setDoc] = useState<DocState | null>(null)
  const [storyReview, setStoryReview] = useState<HeaderFooterRevision[] | null>(null)
  const shownHfParts = useMemo(() => reviewedHeaderFooterParts(doc?.parsed.hfParts, storyReview, doc?.parsed), [doc, storyReview])
  /** true until the pending-open / new-blank boot checks settle; the start screen stays hidden meanwhile */
  const bootPendingRef = useRef<Promise<[OpenFileResult | null, boolean]> | null>(null)
  const bootHandledRef = useRef(false)
  const [_recent, setRecent] = useState<string[]>([])
  const [ribbonTabRequest, setRibbonTabRequest] = useState<{ tab: string; nonce: number } | null>(
    null,
  )
  const [status, setStatus] = useState('')
  const [zoom, setZoom] = useState(100)
  const [darkCanvas, setDarkCanvas] = useState(false)
  const [section, setSection] = useState<SectionSettings | null>(null)
  /** All sections (readSections): pagination/preview use per-section geometry; layout edits apply to the cursor's section */
  const [sourceSections, setSections] = useState<SectionInfo[]>([])
  const sections = useMemo(() => reviewedHeaderFooterSections(sourceSections, doc?.parsed.hfParts, storyReview), [sourceSections, doc, storyReview])
  const [sectionDirty, setSectionDirty] = useState(false)
  /** Index of the cursor's section (maintained by selectionUpdate) */
  const [activeSection, setActiveSection] = useState(0)
  /** Indexes of edited non-final sections (their section-break paragraphs' sectPr is rewritten on save) */
  const [sectionsDirty, setSectionsDirty] = useState<number[]>([])
  /** Start type pending write to the trailing sectPr after inserting a continuous section break */
  const [trailingStartType, setTrailingStartType] = useState<SectionInfo['startType'] | null>(null)
  const [pageColor, setPageColor] = useState<string | null>(null)
  const [pageColorDirty, setPageColorDirty] = useState(false)
  const [header, setHeader] = useState<HeaderFooter | null>(null)
  const [footer, setFooter] = useState<HeaderFooter | null>(null)
  const [hfVariants, setHfVariants] = useState<HfVariantsState>(EMPTY_HF_VARIANTS)
  const [titlePg, setTitlePg] = useState(false)
  const [titlePgDirty, setTitlePgDirty] = useState(false)
  const [evenOddHf, setEvenOddHf] = useState(false)
  const [evenOddHfDirty, setEvenOddHfDirty] = useState(false)
  const [hfView, setHfViewState] = useState<HfView>('default')
  /** false until the user picks a variant (chip/toggle); resting areas then follow their page's variant instead */
  const [hfViewTouched, setHfViewTouched] = useState(false)
  const setHfView = (v: HfView) => {
    setHfViewState(v)
    setHfViewTouched(true)
  }
  const [pageInfo, setPageInfo] = useState({ current: 1, total: 1 })
  // last page's number for the document-end footer: text for the page marker, num for
  // even/odd parity (section restarts / pageNumberFmt make both differ from the physical count)
  const [lastPageNo, setLastPageNo] = useState<{ text: string; num: number } | null>(null)
  /** Page-number-format dialog; accepted state is written through the Undo-owned section journal. */
  const [pgNumModal, setPgNumModal] = useState<{
    fmt: DocxPageNumberFormat
    start: string
  } | null>(null)
  /** Pending numbering definitions to append (saved via SaveOptions.numbering; restart numbering / new list definitions) */
  const [pendingNumbering, setPendingNumbering] = useState<PendingNumbering>({
    newDefs: [],
    restartNums: [],
  })
  const numberingDirty =
    pendingNumbering.newDefs.length > 0 || pendingNumbering.restartNums.length > 0
  /** Render mirror of the Undo-owned header/footer journal; never used as save authority. */
  const [headerFooterOverrides, setHeaderFooterOverrides] = useState<
    Array<HeaderFooterEdit & { sectionIndex: number }>
  >([])
  /** The canvas header/footer area always views/edits the first section (multi-section docs: later sections inherit its refs) */
  const hfSectionClamped = 0
  const multiHf = sections.length > 1
  const effRefsAll = useMemo(() => effectiveHfRefs(sections), [sections])
  const refsBeforeReview = useMemo(() => sections === sourceSections ? undefined : effectiveHfRefs(sourceSections), [sections, sourceSections])
  const sectionIndices = useMemo(
    () => new Map(sections.map((s, i) => [s.lastBlockIndex, i])),
    [sections],
  )
  const effHfView: HfView =
    (hfView === 'first' && !titlePg) || (hfView === 'even' && !evenOddHf) ? 'default' : hfView
  /** Effective indexed part: Undo journal override first, then the parsed section reference. */
  const headerFooterValueAt = useCallback(
    (
      sectionIndex: number,
      kind: 'header' | 'footer',
      variant: HeaderFooterVariant,
      refs = effRefsAll[sectionIndex],
    ): HeaderFooter | null => {
      const edited = headerFooterEditAt(headerFooterOverrides, sections, sectionIndex, kind, variant)
      if (edited) return edited
      const rId = refs?.[kind]?.[variant]
      if (rId) return hfFromPart(shownHfParts[rId])
      if (sectionIndex !== sections.length - 1 || refsBeforeReview?.[sectionIndex]?.[kind][variant]) return null
      if (variant === 'default') return kind === 'header' ? header : footer
      const key: HfVariantKey = `${kind}${variant === 'first' ? 'First' : 'Even'}`
      return hfVariants[key]
    },
    [headerFooterOverrides, effRefsAll, shownHfParts, sections, refsBeforeReview, header, footer, hfVariants],
  )
  /** Variant an on-canvas area shows/edits: explicit chip choice wins; at rest the header area is page 1 and the footer area the last page */
  const areaView = (kind: 'header' | 'footer'): HfView =>
    hfViewTouched
      ? effHfView
      : restingHfAreaVariant(kind, {
          titlePg,
          evenOddHf,
          pageCount: pageInfo.total,
          ...(lastPageNo ? { lastPageNo: lastPageNo.num } : {}),
        })
  const headerAreaView = areaView('header')
  const footerAreaView = areaView('footer')
  const shownHeader = headerFooterValueAt(hfSectionClamped, 'header', headerAreaView)
  const shownFooter = headerFooterValueAt(hfSectionClamped, 'footer', footerAreaView)
  const storyImagesAt = useCallback((sectionIndex: number, kind: 'header' | 'footer', variant: HfView, refs = effRefsAll[sectionIndex]) => {
    const id = refs?.[kind]?.[variant]
    let images = id ? shownHfParts[id]?.images : undefined
    if (!id && sectionIndex === sections.length - 1 && !refsBeforeReview?.[sectionIndex]?.[kind][variant]) {
      const parsed = doc?.parsed
      images = variant === 'default' ? (kind === 'header' ? parsed?.headerImages : parsed?.footerImages) ?? undefined
        : parsed?.[`${kind}${variant === 'first' ? 'First' : 'Even'}`]?.images
    }
    const added = headerFooterEditAt(headerFooterOverrides, sections, sectionIndex, kind, variant)?.picturesToInsert
    if (!added?.length) return images
    return [...added.map(({ mime, base64, widthPx, heightPx, align }, index) =>
      ({ dataUrl: `data:${mime};base64,${base64}`, widthPx, heightPx, align, paragraphOffset: -1 - index })), ...(images ?? [])]
  }, [doc, sections, headerFooterOverrides, effRefsAll, shownHfParts, refsBeforeReview])
  const hfImagesOf = (kind: 'header' | 'footer') =>
    storyImagesAt(hfSectionClamped, kind, kind === 'header' ? headerAreaView : footerAreaView)

  const commitHfVariant = (
    kind: 'header' | 'footer',
    variant: HeaderFooterVariant,
    next: HeaderFooter,
    sectionIndex = hfSectionClamped,
  ) => {
    if (!editor || sections.length === 0) return
    setHeaderFooterValue(
      editor,
      { sectionIndex, kind, variant, value: next },
      sections,
      headerFooterValueAt(sectionIndex, kind, variant),
    )
  }
  const commitHf = (kind: 'header' | 'footer', next: HeaderFooter) =>
    commitHfVariant(kind, kind === 'header' ? headerAreaView : footerAreaView, next)
  const insertHfPicture = async (sectionIndex: number, kind: 'header' | 'footer', variant: HeaderFooterVariant) => {
    if (!editor || !editor.isEditable || !doc) return
    try {
      const picked = await window.desktop.pickImage()
      if (!picked) return
      const size = await imageSizeOf(`data:${picked.mime};base64,${picked.base64}`)
      if (fileCtxRef.current.doc?.parsed !== doc.parsed || editor.isDestroyed || !editor.isEditable) return
      const settings = sections[sectionIndex]?.settings
      if (!settings) return
      const width = twipsToPx(settings.pageWidth - settings.marginLeft - settings.marginRight)
      const scale = Math.min(1, Math.max(1, Math.min(4096, width)) / size.width, 4096 / size.height)
      const picture = { mime: picked.mime, base64: picked.base64, widthPx: Math.max(1, Math.round(size.width * scale)),
        heightPx: Math.max(1, Math.round(size.height * scale)), align: 'left' as const }
      const value = headerFooterValueAt(sectionIndex, kind, variant) ?? { text: '' }
      const result = setHeaderFooterValue(editor, { sectionIndex, kind, variant, value, picture }, sections)
      if (!result.ok) setStatus(result.message)
    } catch {
      setStatus(t('ribbonImageLoadFail'))
    }
  }
  /** "Different first page" toggle, shared by the ribbon checkbox and the on-page chip */
  const toggleTitlePg = (on: boolean) => {
    if (!editor || sections.length === 0) return
    const result = setSectionDifferentFirstPage(
      editor,
      { sectionIndex: hfSectionClamped, enabled: on },
      sections,
    )
    if (!result.ok) return
    setTitlePg(on)
    setSections((current) =>
      current.map((section, index) =>
        index === hfSectionClamped ? { ...section, titlePg: on } : section,
      ),
    )
    setHfView(on ? 'first' : 'default')
    setStatus(on ? t('appTitlePgOn') : t('appTitlePgOff'))
  }
  const [showMarks, setShowMarks] = useState(false)
  const [showRuler, setShowRuler] = useState(false)
  const [showNav, setShowNav] = useState(false)
  const [viewMode, setViewMode] = useState<ViewMode>('print')
  const [readMode, setReadMode] = useState(false)
  const [showGrid, setShowGrid] = useState(false)
  const [splitView, setSplitView] = useState(false)
  const [showPagePreview, setShowPagePreview] = useState(false)
  const [splitHtml, setSplitHtml] = useState('')
  const [showFind, setShowFind] = useState(false)
  const [findFocusReplace, setFindFocusReplace] = useState(0)
  const [showShortcuts, setShowShortcuts] = useState(false)
  const ribbonActionsRef = useRef<{
    stepFontSize?: (direction: 1 | -1) => void
    nudgeFontSize?: (direction: 1 | -1) => void
  }>({})
  const [showComments, setShowComments] = useState(false)
  /** Style definitions pending write-back (key = styleId), saved via SaveOptions.styleUpserts */
  const [styleUpserts, setStyleUpserts] = useState<Record<string, StyleUpsert>>({})
  const [comments, setComments] = useState<CommentInfo[]>([])
  const [commentsDirty, setCommentsDirty] = useState(false)
  const commentStateRef = useRef<CommentInfo[]>(comments)
  const parsedCommentsRef = useRef<readonly CommentInfo[]>(doc?.parsed.comments ?? [])
  commentStateRef.current = comments
  parsedCommentsRef.current = doc?.parsed.comments ?? []
  const [watermark, setWatermark] = useState<string | null>(null)
  const [watermarkDirty, setWatermarkDirty] = useState(false)
  const [inkAnnotations, setInkAnnotations] = useState<InkAnnotation[]>([])
  const [inksDirty, setInksDirty] = useState(false)
  const [inkTool, setInkTool] = useState<InkTool>('select')
  const [inkPen, setInkPen] = useState<InkPenSettings>({ color: 'C00000', width: 2 })
  const [inkHighlighter, setInkHighlighter] = useState<InkPenSettings>({
    color: 'FFFF00',
    width: 10,
  })
  const [sourceFootnotes, setFootnotes] = useState<NoteInfo[]>([])
  const footnotes = useMemo(() => reviewedNotes(sourceFootnotes, 'footnote', storyReview), [sourceFootnotes, storyReview])
  /** Footnote ids already shown in canvas page gaps (the end-of-document list skips them to avoid duplication) */
  const [gapNoteIds, setGapNoteIds] = useState<Set<string>>(new Set())
  const [sourceEndnotes, setEndnotes] = useState<NoteInfo[]>([])
  const endnotes = useMemo(() => reviewedNotes(sourceEndnotes, 'endnote', storyReview), [sourceEndnotes, storyReview])
  const [endnotesAreaTop, setEndnotesAreaTop] = useState<number | null>(null)
  const [notesDirty, setNotesDirty] = useState(false)
  const managedNotesRef = useRef<Map<ManagedDocxNoteKey, ManagedDocxNoteState>>(new Map())
  const noteStateRef = useRef({ footnotes, endnotes })
  noteStateRef.current = { footnotes, endnotes }
  const [sources, setSources] = useState<SourceInfo[]>([])
  const [sourcesDirty, setSourcesDirty] = useState(false)
  const sourceStateRef = useRef<SourceInfo[]>(sources)
  const parsedSourcesRef = useRef<readonly SourceInfo[]>(doc?.parsed.sources ?? [])
  sourceStateRef.current = sources
  parsedSourcesRef.current = doc?.parsed.sources ?? []
  const [themeFonts, setThemeFonts] = useState<ThemeFonts | null>(null)
  const [themeFontsDirty, setThemeFontsDirty] = useState(false)
  const [themeColors, setThemeColors] = useState<ThemeColors | null>(null)
  const [themeColorsDirty, setThemeColorsDirty] = useState(false)
  const [commentComposing, setCommentComposing] = useState(false)
  const [trackChanges, setTrackChanges] = useState(false)
  const [revisionDisplay, setRevisionDisplay] = useState<RevisionDisplayMode>('all')
  // the original view restores old formatting via decorations: sync the mode and trigger one repaint
  useEffect(() => {
    revisionDisplayState.mode = revisionDisplay
    if (editor) editor.view.dispatch(editor.state.tr.setMeta('addToHistory', false))
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [revisionDisplay])
  const delSectBreaks = useMemo(
    () =>
      revisionDisplay === 'original'
        ? undefined
        : new Set(
            (doc?.parsed.blocks ?? [])
              .filter((block) => block.paraMarkDel && block.docxIndex != null)
              .map((block) => block.docxIndex as number),
          ),
    [doc, revisionDisplay],
  )
  const [protection, setProtection] = useState<DocProtection | null>(null)
  const [protectionDirty, setProtectionDirty] = useState(false)
  const [compareResult, setCompareResult] = useState<{
    otherName: string
    entries: CompareEntry[]
  } | null>(null)
  const [autoSave, setAutoSave] = useState(
    () => readSafeStorageItem('tandemfolio.autoSave') === '1',
  )
  // tab closed but this renderer kept alive (shell freeze workaround): go inert
  const [tornDown, setTornDown] = useState(false)
  const [docCss, setDocCss] = useState('')
  // Live CJK-ness of the body while editing; overrides docCss's --doc-line-factor
  const [liveDocCjk, setLiveDocCjk] = useState<boolean | null>(null)
  const [stats, setStats] = useState<DocStats | null>(null)
  const [showLinkModal, setShowLinkModal] = useState(false)
  const [showEquationModal, setShowEquationModal] = useState(false)
  const [eqEditTarget, setEqEditTarget] = useState<{
    pos: number
    latex: string
    kind: 'inline' | 'block'
  } | null>(null)
  const [ctxMenu, setCtxMenu] = useState<ContextMenuState | null>(null)
  const [showFontDialog, setShowFontDialog] = useState(false)
  const [showParaDialog, setShowParaDialog] = useState(false)
  const [, forceRender] = useReducer((x: number) => x + 1, 0)
  const dirtyRef = useRef(false)
  const mcpRecoveryVersionRef = useRef(0)
  const mcpRecoveryStateRef = useRef<readonly unknown[] | null>(null)
  // serializes save(): overlapping saves (Cmd+S vs autosave timer vs blur) would
  // otherwise race on the write + reparse + setContent sequence
  const saveInFlightRef = useRef(false)
  // set when a save wrote successfully but the editor changed while it was in
  // flight, so the file on disk is already one step behind. save() still counts
  // as succeeded; callers that must not lose data (the close guard) save again.
  const saveIncompleteRef = useRef(false)

  const editorRef = useRef<Editor | null>(null)
  const editor = useEditor({
    extensions: editorExtensions,
    content: { type: 'doc', content: [{ type: 'docParagraph' }] },
    editorProps: {
      // Word checks spelling as you type by default
      attributes: { class: 'doc-page', spellcheck: 'true' },
      // Word/web HTML cleanup: strip mso comments and <o:p>, unwrap <li><p>x</p></li>
      // (docListItem is an inline container; block-level p would shatter the list)
      transformPastedHTML: cleanPastedHtml,
      // clipboard images (screenshots/copied images): become inline images; mixed content
      // with HTML still uses default parsing (text in the HTML takes priority)
      handlePaste: (view, event) => {
        const data = event.clipboardData
        if (!data) return false
        const html = data.getData('text/html')
        // pasting block HTML onto an empty paragraph: replace wholesale (ProseMirror's default
        // first-block merge would demote headings to body text; Word keeps the source block format on empty paragraphs)
        const { $from, empty: selEmpty } = view.state.selection
        if (
          html &&
          selEmpty &&
          $from.parent.isTextblock &&
          $from.parent.content.size === 0 &&
          $from.depth === 1
        ) {
          try {
            const dom = new window.DOMParser().parseFromString(cleanPastedHtml(html), 'text/html')
            const parser =
              view.someProp('clipboardParser') ?? PmDOMParser.fromSchema(view.state.schema)
            const parsed = parser.parse(dom.body)
            if (parsed.content.childCount > 0) {
              view.dispatch(
                view.state.tr.replaceWith($from.before(1), $from.after(1), parsed.content),
              )
              return true
            }
          } catch {
            /* fall back to default paste on parse failure */
          }
        }
        const imageFile = [...data.items]
          .find((item) => item.type.startsWith('image/'))
          ?.getAsFile()
        const text = data.getData('text/plain')
        if (imageFile && !text.trim()) {
          const reader = new FileReader()
          reader.onload = () => {
            const ed = editorRef.current
            if (ed && typeof reader.result === 'string') {
              void insertImageFromDataUrl(ed, reader.result, 'Image (pasted)')
            }
          }
          reader.readAsDataURL(imageFile)
          return true
        }
        // text/plain-only Markdown (code blocks, terminals, .md files, LLM
        // output): convert and insert as formatted content instead of literal
        // "## Heading" / "**bold**" characters
        if (!html && text) {
          const markdownHtml = markdownPasteHtml(text)
          if (markdownHtml !== null) {
            try {
              // cleanPastedHtml unwraps <li><p>…</p></li> from loose lists —
              // docListItem only allows inline content and would shatter them.
              const dom = new window.DOMParser().parseFromString(
                cleanPastedHtml(markdownHtml),
                'text/html',
              )
              const parser = PmDOMParser.fromSchema(view.state.schema)
              if (
                selEmpty &&
                $from.parent.isTextblock &&
                $from.parent.content.size === 0 &&
                $from.depth === 1
              ) {
                // same wholesale replace as block HTML onto an empty paragraph
                const parsed = parser.parse(dom.body)
                if (parsed.content.childCount > 0) {
                  view.dispatch(
                    view.state.tr.replaceWith($from.before(1), $from.after(1), parsed.content),
                  )
                  return true
                }
              } else {
                view.dispatch(
                  view.state.tr.replaceSelection(parser.parseSlice(dom.body)).scrollIntoView(),
                )
                return true
              }
            } catch {
              /* fall back to default literal paste on parse failure */
            }
          }
        }
        return false
      },
    },
    onSelectionUpdate: () => forceRender(),
    // typing in the main document takes ribbon routing back from any textbox
    onFocus: () => setActiveSubEditor(null),
    onUpdate: ({ editor: updatedEditor }) => {
      setStoryReview(updatedEditor.state.doc.attrs.headerFooterReview)
      dirtyRef.current = true
      if (managedNotesRef.current.size > 0) {
        const current = noteStateRef.current
        const next = collectDocxNotes(
          updatedEditor,
          current.footnotes,
          current.endnotes,
          managedNotesRef.current,
        )
        if (JSON.stringify(next) !== JSON.stringify(current)) {
          noteStateRef.current = next
          setFootnotes(next.footnotes)
          setEndnotes(next.endnotes)
          setNotesDirty(true)
        }
      }
      const nextSources = collectDocxSources(updatedEditor, parsedSourcesRef.current)
      if (JSON.stringify(nextSources) !== JSON.stringify(sourceStateRef.current)) {
        sourceStateRef.current = nextSources
        setSources(nextSources)
        setSourcesDirty(true)
      }
      const nextComments = collectDocxComments(updatedEditor, parsedCommentsRef.current)
      if (JSON.stringify(nextComments) !== JSON.stringify(commentStateRef.current)) {
        commentStateRef.current = nextComments
        setComments(nextComments)
        setCommentsDirty(true)
      }
      forceRender()
    },
  })

  // textbox sub-editors: re-render the ribbon on focus/selection changes and
  // mark the document dirty when their content changes
  useEffect(
    () =>
      subscribeSubEditorState((docChanged) => {
        if (docChanged) {
          dirtyRef.current = true
          mcpRecoveryVersionRef.current += 1
        }
        forceRender()
      }),
    [],
  )

  useEffect(() => {
    const notePendingProtectedEdit = (event: Event) => {
      const target = event.target as HTMLElement | null
      if (!target?.closest('.doc-protected, .doc-nested-table')) return
      dirtyRef.current = true
      mcpRecoveryVersionRef.current += 1
    }
    window.addEventListener('input', notePendingProtectedEdit, true)
    return () => window.removeEventListener('input', notePendingProtectedEdit, true)
  }, [])

  useEffect(() => {
    void window.desktop.getRecentFiles().then(setRecent)
  }, [])

  useEffect(() => {
    writeSafeStorageItem('tandemfolio.autoSave', autoSave ? '1' : '0')
  }, [autoSave])

  // Pinch-to-zoom: Chromium delivers trackpad pinch as a wheel event
  // with ctrlKey set. Also support ⌘+scroll. Must be non-passive to preventDefault.
  useEffect(() => {
    const onWheel = (e: WheelEvent) => {
      if (!e.ctrlKey && !e.metaKey) return
      if (!(e.target as HTMLElement | null)?.closest?.('.editor-scroll')) return
      e.preventDefault()
      setZoom((z) => Math.min(200, Math.max(50, z - e.deltaY * 0.6)))
    }
    window.addEventListener('wheel', onWheel, { passive: false })
    return () => window.removeEventListener('wheel', onWheel)
  }, [])

  const isProtected = !!protection?.enforced && protection.edit === 'readOnly'

  // Read Mode / Restrict Editing: the document becomes read-only; Esc leaves Read Mode
  useEffect(() => {
    if (!editor) return
    editor.setEditable(!readMode && !isProtected)
    if (!readMode) return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setReadMode(false)
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [editor, readMode, isProtected])

  // Track Changes: the recorder plugin reads its toggle from extension storage
  useEffect(() => {
    if (!editor) return
    const storage = editor.storage.trackChanges as TrackChangesStorage
    storage.enabled = trackChanges
  }, [editor, trackChanges])

  // window title follows the document, so the OS window list and Switch Window show file names
  useEffect(() => {
    document.title = doc ? doc.fileName : 'GenOffice Docs'
  }, [doc])

  useEffect(() => window.desktop.onTeardown?.(() => setTornDown(true)), [])

  // Keep host chrome in sync with the renderer's appearance.
  useEffect(() => {
    window.desktop.reportViewMenuState?.({ darkCanvas })
  }, [darkCanvas])

  // Crash-recovery copy: while the document is dirty, push a serialized
  // copy to the main process every 30s; a normal save (or discarding on close) removes
  // it, and reopening the file offers Restore/Discard when a newer copy exists.
  useEffect(() => {
    if (tornDown) return
    const timer = window.setInterval(() => {
      void writeRecoveryCopyImpl(fileCtxRef.current)
    }, 30_000)
    return () => window.clearInterval(timer)
  }, [tornDown])

  // Recompute the document-level line-height factor while editing:
  // docStyleCss decides it once at parse time, so typing CJK into a blank document
  // kept the Western factor until save/reopen (whole page ~8% shorter than the file).
  useEffect(() => {
    setLiveDocCjk(null)
  }, [doc])
  useEffect(() => {
    if (!editor) return
    const recompute = () => {
      let has = false
      editor.state.doc.descendants((node) => {
        if (has) return false
        if (node.isText && node.text && textHasCjk(node.text)) has = true
        return !has
      })
      setLiveDocCjk(has)
    }
    let timer = 0
    const onUpdate = () => {
      window.clearTimeout(timer)
      timer = window.setTimeout(recompute, 300)
    }
    editor.on('update', onUpdate)
    return () => {
      window.clearTimeout(timer)
      editor.off('update', onUpdate)
    }
  }, [editor])

  // Split pane: keep the read-only bottom copy in sync with the editor (debounced)
  useEffect(() => {
    if (!splitView || !editor) return
    const sync = () => setSplitHtml(editor.getHTML())
    sync()
    let timer = 0
    const onUpdate = () => {
      window.clearTimeout(timer)
      timer = window.setTimeout(sync, 300)
    }
    editor.on('update', onUpdate)
    return () => {
      window.clearTimeout(timer)
      editor.off('update', onUpdate)
    }
  }, [splitView, editor])

  // Mixed-paper menu export: after the preview mounts and renders, the merge export resumes automatically
  const pendingMixedExportRef = useRef<boolean | string>(false)

  /** App state bundle for the extracted file actions (file-actions.ts); refreshed every render. */
  const fileCtxRef = useRef<FileActionContext>(null as unknown as FileActionContext)
  fileCtxRef.current = {
    editor,
    doc,
    dirtyRef,
    saveInFlightRef,
    saveIncompleteRef,
    pendingMixedExportRef,
    setStatus,
    setRecent,
    setDoc,
    setDocCss,
    setShowPagePreview,
    section,
    sectionDirty,
    sections,
    sectionsDirty,
    trailingStartType,
    setSection,
    setSections,
    setSectionDirty,
    setSectionsDirty,
    setTrailingStartType,
    pageColor,
    pageColorDirty,
    setPageColor,
    setPageColorDirty,
    header,
    footer,
    setHeader,
    setFooter,
    hfVariants,
    setHfVariants,
    headerFooterOverrides,
    titlePg,
    titlePgDirty,
    evenOddHf,
    evenOddHfDirty,
    setTitlePg,
    setTitlePgDirty,
    setEvenOddHf,
    setEvenOddHfDirty,
    // opening a document resets to the resting per-page variant selection
    setHfView: (v: HfView) => {
      setHfViewState(v)
      setHfViewTouched(false)
    },
    pendingNumbering,
    numberingDirty,
    setPendingNumbering,
    styleUpserts,
    setStyleUpserts,
    comments,
    commentsDirty,
    setComments,
    setCommentsDirty,
    setShowComments,
    setCommentComposing,
    watermark,
    watermarkDirty,
    setWatermark,
    setWatermarkDirty,
    inkAnnotations,
    inksDirty,
    setInkAnnotations,
    setInksDirty,
    setInkTool,
    footnotes,
    endnotes,
    notesDirty,
    setFootnotes,
    setEndnotes,
    setNotesDirty,
    sources,
    sourcesDirty,
    setSources,
    setSourcesDirty,
    themeFonts,
    themeFontsDirty,
    themeColors,
    themeColorsDirty,
    setThemeFonts,
    setThemeFontsDirty,
    setThemeColors,
    setThemeColorsDirty,
    setTrackChanges,
    protection,
    protectionDirty,
    setProtection,
    setProtectionDirty,
    setCompareResult,
  }

  useEffect(() => {
    if (!editor) return
    let signature = JSON.stringify(collectSectionSettingsOverrides(editor))
    const syncSectionOverrides = () => {
      const overrides = collectSectionSettingsOverrides(editor)
      const nextSignature = JSON.stringify(overrides)
      if (nextSignature === signature) return
      signature = nextSignature
      setHeaderFooterOverrides(sectionHeaderFooterEdits(overrides))
      const parsed = fileCtxRef.current.doc?.parsed
      if (!parsed) return
      const effective = applySectionSettingsOverrides(readSections(parsed), overrides)
      setSections((current) =>
        current.map((section, index) => ({
          ...section,
          settings: effective[index]?.settings ?? section.settings,
          titlePg: effective[index]?.titlePg ?? section.titlePg,
          pageNumberFmt: effective[index]?.pageNumberFmt,
          pageNumberStart: effective[index]?.pageNumberStart,
        })),
      )
      if (effective[0]) setTitlePg(effective[0].titlePg)
      const oddEvenOverride = overrides.find((override) => override.evenOddHeaders !== undefined)
      setEvenOddHf(oddEvenOverride?.evenOddHeaders ?? parsed.evenAndOddHeaders ?? false)
      const finalSettings = effective[effective.length - 1]?.settings
      if (finalSettings) setSection(finalSettings)
    }
    editor.on('update', syncSectionOverrides)
    return () => {
      editor.off('update', syncSectionOverrides)
    }
  }, [editor])

  const loadFile = useCallback((result: OpenFileResult | null) => {
    managedNotesRef.current.clear()
    return loadFileImpl(fileCtxRef.current, result)
  }, [])

  // file renamed externally (renamed in the shell Home list) → sync the save path and title-bar file name (content unchanged)
  useEffect(
    () =>
      window.desktop.onRenamedDocx(({ oldPath, newPath }) => {
        setDoc((prev) =>
          prev && prev.filePath === oldPath
            ? {
                ...prev,
                filePath: newPath,
                fileName: newPath.split(/[\\/]/).pop() ?? prev.fileName,
              }
            : prev,
        )
      }),
    [],
  )

  useEffect(() => {
    if (!editor) return
    const unsubscribe = window.desktop.onOpenDocx((result) => {
      void loadFile(result)
    })
    // With no pending file the window lands directly in the editor on a blank document.
    // StrictMode runs the mount effect twice but the pending queues can only be consumed
    // once, so the consume Promise lives in a ref and its result is processed only once.
    bootPendingRef.current ??= Promise.all([
      window.desktop.consumePendingOpenDocx(),
      // Still consume the one-shot new-blank flag so it doesn't leak into the next open
      window.desktop.consumeNewBlankDoc(),
    ])
    void bootPendingRef.current
      .then(async ([pending]) => {
        if (bootHandledRef.current) return
        bootHandledRef.current = true
        if (pending) await loadFile(pending)
        else await newFile(false)
      })
      // Open failures also land on a blank document, or the tab stays at "Opening…" forever
      .catch(() => {
        if (bootHandledRef.current) return
        bootHandledRef.current = true
        void newFile(false).catch(() => {})
      })
    return unsubscribe
    // newFile depends on editor (already in deps); we capture it by closure
    // rather than listing it to avoid a forward-reference TypeScript error
    // (newFile is declared after this effect in source order).
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editor, loadFile])

  const openFile = useCallback(async () => {
    const opened = await window.desktop.openDocx()
    if (opened) await replaceLiveEditorDocument(() => loadFile(opened))
  }, [loadFile])

  /** New document from the built-in blank template. */
  const newFile = useCallback((replace = true) => {
    managedNotesRef.current.clear()
    const create = () => newFileImpl(fileCtxRef.current)
    return replace ? replaceLiveEditorDocument(create) : create()
  }, [])

  const openRecent = useCallback(
    async (path: string) => {
      await loadFile(await window.desktop.openDocxPath(path))
    },
    [loadFile],
  )

  const save = useCallback(async (saveAs: boolean, auto = false) => {
    const saved = await saveImpl(fileCtxRef.current, saveAs, auto)
    if (saved) managedNotesRef.current.clear()
    return saved
  }, [])

  // Inserting a section break needs one save/reparse for section geometry to take effect.
  // The break's start type itself lives on the inserted ProseMirror node, so Undo removes it.
  const pendingSectionSaveRef = useRef(false)
  useEffect(() => {
    if (pendingSectionSaveRef.current && doc?.filePath) {
      pendingSectionSaveRef.current = false
      void save(false, true)
    }
  })

  const insertSectionBreak = useCallback(
    (type: SectionInfo['startType']) => {
      if (!editor || !doc) return
      editor.commands.focus()
      const afterBlockIndex = Math.min(
        editor.state.selection.$head.index(0),
        editor.state.doc.childCount - 1,
      )
      const result = insertSectionBreakAfterBlock(
        editor,
        { afterBlockIndex, startType: type },
        (boundary) => resolveSectionBreakSource(editor, boundary, sections, section),
      )
      if (!result.ok) return
      const labels: Record<SectionInfo['startType'], string> = {
        nextPage: t('appBreakNextPage'),
        continuous: t('appBreakContinuous'),
        evenPage: t('appBreakEvenPage'),
        oddPage: t('appBreakOddPage'),
        nextColumn: t('appBreakContinuous'),
      }
      if (doc.filePath) {
        pendingSectionSaveRef.current = true
        setStatus(t('appSectionBreakInserted', { type: labels[type] }))
      } else {
        setStatus(t('appSectionBreakPending'))
      }
    },
    [editor, doc, sections, section],
  )

  // ---- List numbering: restart numbering / new lists reuse document definitions (numbering.xml write-back) ----

  /** Floor of numIds allocated within the same render cycle (prevents double allocation before setState commits) */
  const numIdFloorRef = useRef(0)

  /** Allocate an unused numId (above parsed definitions + pending appends + this cycle's allocations) */
  /** App state bundle for the extracted numbering actions (numbering-actions.ts); refreshed every render. */
  const numberingCtxRef = useRef<NumberingContext>(null as unknown as NumberingContext)
  numberingCtxRef.current = {
    editor,
    doc,
    pendingNumbering,
    setPendingNumbering,
    numIdFloorRef,
    setStatus,
  }

  const createCustomListDef = useCallback(
    (levels: CustomNumberingLevel[]) => createCustomListDefImpl(numberingCtxRef.current, levels),
    [],
  )
  const allocateListNumId = useCallback(
    (kind: 'bullet' | 'ordered') => allocateListNumIdImpl(numberingCtxRef.current, kind),
    [],
  )
  const restartNumbering = useCallback(() => restartNumberingImpl(numberingCtxRef.current), [])
  const restartList = useCallback(
    (input: Parameters<typeof restartNumberingAtImpl>[1]) =>
      restartNumberingAtImpl(numberingCtxRef.current, input),
    [],
  )
  const continueNumbering = useCallback(() => continueNumberingImpl(numberingCtxRef.current), [])
  const continueList = useCallback(
    (input: Parameters<typeof continueNumberingAtImpl>[1]) =>
      continueNumberingAtImpl(numberingCtxRef.current, input),
    [],
  )

  // ---- Inline fields: insertion and F9 update (cached results recomputed locally) ----

  const fieldValue = useCallback(
    (instr: string): string => {
      const kw = instr.trim().split(/\s+/)[0]?.toUpperCase()
      const now = new Date()
      switch (kw) {
        case 'DATE':
        case 'CREATEDATE':
        case 'SAVEDATE':
          return now.toLocaleDateString('zh-CN')
        case 'TIME':
          return now.toLocaleTimeString('zh-CN', { hour: '2-digit', minute: '2-digit' })
        case 'NUMPAGES':
          return String(pageInfo.total)
        case 'PAGE':
          return String(pageInfo.current)
        case 'FILENAME':
          return doc?.fileName ?? ''
        default:
          return ''
      }
    },
    [pageInfo, doc],
  )

  const insertField = useCallback(
    (instr: string) => {
      if (!editor) return
      const value = fieldValue(instr) || ' '
      const { from, to } = editor.state.selection
      const result = insertDocxField(editor, {
        range: { from, to },
        instruction: instr as DocxFieldInstruction,
        displayText: value,
      })
      if (!result.ok) {
        setStatus(result.message)
        return
      }
      editor.commands.focus()
      setStatus(t('appFieldInserted', { instr }))
    },
    [editor, fieldValue],
  )

  /** F9: recompute all inline field caches (PAGE/NUMPAGES/date-time/file name); REF/TOC are recomputed when Word opens the file */
  const updateFields = useCallback(() => {
    if (!editor) return
    const { state } = editor
    const jobs: Array<{ from: number; to: number; text: string; instruction: string }> = []
    state.doc.descendants((node, pos) => {
      if (!node.isText) return
      const mark = node.marks.find((m) => m.type.name === 'instrField')
      if (!mark) return
      const instruction = String(mark.attrs.instr)
      const next = fieldValue(instruction)
      if (next && next !== node.text) {
        jobs.push({ from: pos, to: pos + node.nodeSize, text: next, instruction })
      }
    })
    if (jobs.length === 0) {
      setStatus(t('appNoFieldsToUpdate'))
      return
    }
    const result = updateDocxFields(editor, {
      updates: jobs.map((job) => ({
        range: { from: job.from, to: job.to },
        instruction: job.instruction,
        displayText: job.text,
      })),
    })
    if (!result.ok) {
      setStatus(result.message)
      return
    }
    setStatus(t('appFieldsUpdated', { n: result.changed }))
  }, [editor, fieldValue])

  // editorRef: lets the handlePaste closure (the useEditor config exists before the instance) reach the instance
  useEffect(() => {
    editorRef.current = editor
  }, [editor])

  /** Pasted list items lacking a numId (schema default null; saving would lose list semantics):
   *  reuse the numId of an existing same-kind instance, otherwise fall back to creating a definition */
  useEffect(() => {
    if (!editor) return
    const fill = () => {
      const missing: Array<{ pos: number; attrs: Record<string, unknown> }> = []
      const reuse: Partial<Record<'bullet' | 'ordered', string>> = {}
      editor.state.doc.descendants((node, pos) => {
        if (node.type.name !== 'docListItem') return
        const kind = (node.attrs.kind as 'bullet' | 'ordered') ?? 'bullet'
        if (node.attrs.numId !== null) {
          if (!reuse[kind]) reuse[kind] = String(node.attrs.numId)
          return
        }
        missing.push({ pos, attrs: node.attrs })
      })
      if (missing.length === 0) return
      const idOf: Partial<Record<'bullet' | 'ordered', string | null>> = {}
      let tr = editor.state.tr
      for (const item of missing) {
        const kind = (item.attrs.kind as 'bullet' | 'ordered') ?? 'bullet'
        if (!(kind in idOf)) idOf[kind] = reuse[kind] ?? allocateListNumId(kind)
        const numId = idOf[kind]
        if (numId) tr = tr.setNodeMarkup(item.pos, undefined, { ...item.attrs, numId })
      }
      if (tr.docChanged) editor.view.dispatch(tr)
    }
    editor.on('update', fill)
    return () => {
      editor.off('update', fill)
    }
  }, [editor, allocateListNumId])

  /** Open the page-number-format dialog (initial value = the cursor section's pgNumType) */
  const openPgNumModal = useCallback(() => {
    const sec = sections[Math.min(activeSection, sections.length - 1)]
    setPgNumModal({
      fmt: isDocxPageNumberFormat(sec?.pageNumberFmt) ? sec.pageNumberFmt : 'decimal',
      start: sec?.pageNumberStart !== undefined ? String(sec.pageNumberStart) : '',
    })
  }, [sections, activeSection])

  /** Apply the page-number format to the cursor's section through native history. */
  const applyPgNumFormat = useCallback(() => {
    if (!pgNumModal || !editor) return
    const start =
      pgNumModal.start.trim() === ''
        ? null
        : Math.min(999999, Math.max(0, parseInt(pgNumModal.start, 10) || 0))
    const idx = sections.length > 0 ? Math.min(activeSection, sections.length - 1) : -1
    if (idx >= 0)
      setSectionPageNumbering(
        editor,
        { sectionIndex: idx, format: pgNumModal.fmt, start },
        sections,
      )
    setPgNumModal(null)
    setStatus(t('appPgNumFormatSet'))
  }, [pgNumModal, editor, sections, activeSection])

  const exportPdf = useCallback(
    (outPath?: string) => exportPdfImpl(fileCtxRef.current, outPath),
    [],
  )

  // for real-device verification: trigger export directly via CDP (same as __pageDebug)
  useEffect(() => {
    ;(window as unknown as Record<string, unknown>).__exportPdf = exportPdf
  }, [exportPdf])

  useEffect(() => {
    if (!showPagePreview || pendingMixedExportRef.current === false) return
    const pending = pendingMixedExportRef.current
    pendingMixedExportRef.current = false
    const timer = window.setTimeout(() => {
      void exportPdf(typeof pending === 'string' ? pending : undefined)
    }, 1200)
    return () => window.clearTimeout(timer)
  }, [showPagePreview, exportPdf])

  // ---- References: footnotes / endnotes ----

  const [notePrompt, setNotePrompt] = useState<NotePrompt | null>(null)
  const [protectModal, setProtectModal] = useState<ProtectModalState | null>(null)

  /** App state bundle for the extracted review actions (review-actions.ts); refreshed every render. */
  const reviewCtxRef = useRef<ReviewContext>(null as unknown as ReviewContext)
  reviewCtxRef.current = {
    editor,
    doc,
    dirtyRef,
    setStatus,
    notePrompt,
    setNotePrompt,
    footnotes,
    endnotes,
    setFootnotes,
    setEndnotes,
    setNotesDirty,
    managedNotes: managedNotesRef.current,
    comments,
    setComments,
    setCommentsDirty,
    setCommentComposing,
    setShowComments,
    inkAnnotations,
    setInkAnnotations,
    setInksDirty,
    protection,
    setProtection,
    setProtectionDirty,
    protectModal,
    setProtectModal,
    setCompareResult,
  }

  const insertNote = useCallback((kind: 'footnote' | 'endnote') => {
    setNotePrompt({ kind })
  }, [])

  const editNote = useCallback((kind: 'footnote' | 'endnote', id: string) => {
    setNotePrompt({ kind, id })
  }, [])

  const submitNote = useCallback((text: string) => submitNoteImpl(reviewCtxRef.current, text), [])

  const deleteNote = useCallback(
    (kind: 'footnote' | 'endnote', id: string) => deleteNoteImpl(reviewCtxRef.current, kind, id),
    [],
  )

  // Word: body shading of resolved threads is hidden
  useEffect(() => {
    if (!editor) return
    const done = new Set(comments.filter((c) => c.done).map((c) => c.id))
    editor.view.dispatch(editor.state.tr.setMeta(resolvedCommentsPluginKey, done))
  }, [editor, comments])

  const cancelNewComment = useCallback(() => cancelNewCommentImpl(reviewCtxRef.current), [])
  const startNewComment = useCallback(() => startNewCommentImpl(reviewCtxRef.current), [])
  const submitNewComment = useCallback(
    (text: string) => submitNewCommentImpl(reviewCtxRef.current, text),
    [],
  )
  const replyToComment = useCallback(
    (parentId: string, text: string) => replyToCommentImpl(reviewCtxRef.current, parentId, text),
    [],
  )
  const resolveComment = useCallback(
    (id: string, done: boolean) => resolveCommentImpl(reviewCtxRef.current, id, done),
    [],
  )
  const deleteComment = useCallback((id: string) => deleteCommentImpl(reviewCtxRef.current, id), [])
  const handleRevision = useCallback(
    (action: 'accept' | 'reject', all: boolean) =>
      handleRevisionImpl(reviewCtxRef.current, action, all),
    [],
  )
  const addInk = useCallback(
    (annotation: InkAnnotation) => addInkImpl(reviewCtxRef.current, annotation),
    [],
  )
  const removeInks = useCallback((ids: string[]) => removeInksImpl(reviewCtxRef.current, ids), [])
  const clearInks = useCallback(() => clearInksImpl(reviewCtxRef.current), [])
  const toggleProtection = useCallback(() => toggleProtectionImpl(reviewCtxRef.current), [])
  const submitProtectModal = useCallback(() => submitProtectModalImpl(reviewCtxRef.current), [])
  const readComparisonOriginal = useCallback(async () => {
    window.dispatchEvent(new Event('docs-commit-tables'))
    const ctx = fileCtxRef.current
    const bytes = await buildDocBytes(ctx)
    if (!ctx.doc || !bytes) throw new Error('DOCX comparison requires a mounted document.')
    return { bytes, name: ctx.doc.fileName }
  }, [])
  const readComparisonDocument = useCallback(async () => {
    const { bytes } = await readComparisonOriginal()
    return parseDocx(bytes)
  }, [readComparisonOriginal])
  const exportRedline = useCallback(async (other: ArrayBuffer, options?: DocumentComparisonOptions) => {
    const original = await readComparisonOriginal()
    return exportRedlineCopy(original.bytes, other, original.name, options)
  }, [readComparisonOriginal])
  const compareWithFile = useCallback(async (redline = false, options?: DocumentComparisonOptions) => {
    if (!redline) return compareWithFileImpl(reviewCtxRef.current, readComparisonDocument, options)
    try {
      const other = await window.desktop.pickComparisonDocx()
      if (other) setStatus((await exportRedline(other.data, options)).redlinePath)
    } catch (error) {
      setStatus(t('appCompareFailed', { error: String(error) }))
    }
  }, [exportRedline, readComparisonDocument])

  const revisionCount = editor && doc ? revisionCountOfDoc(editor.state.doc) : 0

  /** Uncapped width-fit ratio (%) from the scroller's measured size */
  const rawFitWidth = useCallback(() => {
    if (!section) return null
    const scroller = document.querySelector('.editor-scroll')
    if (!scroller) return null
    return ((scroller.clientWidth - 48) / twipsToPx(section.pageWidth)) * 100
  }, [section])

  /** Last auto-fit: if current zoom still equals its value → "fit mode", re-fit on size changes */
  const lastFitRef = useRef<{ mode: 'width' | 'page'; value: number } | null>(null)
  const zoomLiveRef = useRef(zoom)
  useEffect(() => {
    zoomLiveRef.current = zoom
  }, [zoom])

  /** Word's page-width / whole-page zoom: compute the actual zoom ratio from the current window size */
  const zoomFit = useCallback(
    (mode: 'width' | 'page') => {
      if (!section) return
      const scroller = document.querySelector('.editor-scroll')
      if (!scroller) return
      const pad = 48
      const wFit = ((scroller.clientWidth - pad) / twipsToPx(section.pageWidth)) * 100
      const hFit = ((scroller.clientHeight - pad) / twipsToPx(section.pageHeight)) * 100
      // whole page = the entire page visible, so it must fit both dimensions;
      // floor, not round: rounding up would push the page past the pane edge
      const next = mode === 'width' ? wFit : Math.min(wFit, hFit)
      const applied = Math.min(200, Math.max(50, Math.floor(next)))
      lastFitRef.current = { mode, value: applied }
      setZoom(applied)
    },
    [section],
  )

  // On scroller size changes (window/nav-pane toggles): follow with a
  // re-fit while in fit mode, and clamp any manual zoom back down to width-fit
  // whenever the page no longer fits horizontally — the canvas must never
  // overflow the pane on a resize (same contract as the slides stage). A manual
  // zoom smaller than fit is left alone.
  useEffect(() => {
    const el = document.querySelector('.editor-scroll')
    if (!doc || !el) return
    const ro = new ResizeObserver(() => {
      const raw = rawFitWidth()
      if (raw == null) return
      const lf = lastFitRef.current
      if (lf != null && Math.abs(zoomLiveRef.current - lf.value) <= 0.5) {
        zoomFit(lf.mode) // fit mode: follow the container in the user's chosen fit
        return
      }
      // The overflow test uses the uncapped ratio: a manual zoom that still
      // fits (or is smaller than fit) is the user's choice and must be kept
      if (zoomLiveRef.current <= raw + 0.5) return
      zoomFit('width')
    })
    ro.observe(el)
    return () => ro.disconnect()
  }, [doc, zoomFit, rawFitWidth])

  // Read Mode opens at 1:1 — the same page size as the Page Preview — and the
  // user's zoom / fit mode is restored on exit (wheel zoom still works inside).
  // Layout effect: it must snapshot/restore before the ResizeObserver reacts to
  // the .read-mode chrome toggling (RO callbacks fire at layout time, after
  // layout effects but before passive effects), or zoomFit would rewrite
  // lastFitRef first; zoomLiveRef is synced here for the same reason.
  const preReadZoomRef = useRef<{
    zoom: number
    fit: { mode: 'width' | 'page'; value: number } | null
  } | null>(null)
  useLayoutEffect(() => {
    if (readMode) {
      preReadZoomRef.current = { zoom: zoomLiveRef.current, fit: lastFitRef.current }
      lastFitRef.current = null
      zoomLiveRef.current = 100
      setZoom(100)
    } else if (preReadZoomRef.current) {
      const prev = preReadZoomRef.current
      preReadZoomRef.current = null
      lastFitRef.current = prev.fit
      zoomLiveRef.current = prev.zoom
      setZoom(prev.zoom)
    }
  }, [readMode])

  // page-bottom height (px) reserved for footnote references inside a block: same estimation model as the parity runner
  const footnoteExtraOf = useCallback(
    (b: Block): number => {
      const runs = blockNoteScanRuns(b)
      if (runs.length === 0 || footnotes.length === 0) return 0
      let extra = 0
      for (const run of runs) {
        if (run.noteRef?.kind !== 'footnote') continue
        const sec =
          sections.find((s) => (b.docxIndex ?? 0) <= s.lastBlockIndex)?.settings ?? section
        if (!sec) continue
        const contentW = twipsToPx(sec.pageWidth - sec.marginLeft - sec.marginRight)
        const fnText = footnotes.find((f) => f.id === run.noteRef!.id)?.text ?? ''
        extra += estimateFootnoteHeight(fnText, contentW, sec.docGrid)
      }
      return extra > 0 ? extra + FOOTNOTE_SEPARATOR_H : 0
    },
    [footnotes, sections, section],
  )

  // typed w:docGrid line pitch (pt) when every section shares one; null = no snapping
  const gridPitchPt = useMemo(() => docGridPitchPt(sections), [sections])
  const mixedGridPitchPt = useMemo(() => {
    if (gridPitchPt != null) return null
    for (const sectionInfo of sections) {
      const pitch = sectionGridPitchPt(sectionInfo)
      if (pitch != null) return pitch
    }
    return null
  }, [sections, gridPitchPt])
  const charSpacePt = useMemo(() => docCharSpacePt(sections), [sections])

  // single-section header/footer push-down: body top = max(marginTop, headerDist + header height)
  const singleHfPx = useMemo(() => {
    if (!section) return { headerPx: 0, footerPx: 0 }
    const contentW = twipsToPx(section.pageWidth - section.marginLeft - section.marginRight)
    return {
      headerPx: estimateHfHeight(
        headerFooterValueAt(0, 'header', 'default'),
        contentW,
        storyImagesAt(0, 'header', 'default'),
      ),
      footerPx: estimateHfHeight(
        headerFooterValueAt(0, 'footer', 'default'),
        contentW,
        storyImagesAt(0, 'footer', 'default'),
      ),
    }
  }, [section, headerFooterValueAt, storyImagesAt])
  const effTopSingle = section ? effectiveTopPx(section, singleHfPx.headerPx) : 0
  const effBottomSingle = section ? effectiveBottomPx(section, singleHfPx.footerPx) : 0

  // multi-section: estimated heights of each section's default-variant header/footer (capacity per section, variant differences ignored)
  const hfHeightsOf = useCallback(
    (secs: SectionInfo[]): SectionHfHeights[] => {
      const refs = effectiveHfRefs(secs)
      return secs.map((s, i) => {
        const set = s.settings
        const contentW = twipsToPx(set.pageWidth - set.marginLeft - set.marginRight)
        const pick = (kind: 'header' | 'footer'): HeaderFooter | null =>
          headerFooterValueAt(sectionIndices.get(s.lastBlockIndex) ?? i, kind, 'default', refs[i])
        const imagesOf = (kind: 'header' | 'footer') =>
          storyImagesAt(sectionIndices.get(s.lastBlockIndex) ?? i, kind, 'default')
        return {
          headerPx: estimateHfHeight(pick('header'), contentW, imagesOf('header')),
          footerPx: estimateHfHeight(pick('footer'), contentW, imagesOf('footer')),
        }
      })
    },
    [storyImagesAt, headerFooterValueAt, sectionIndices],
  )

  // pagination-constraint injection: docxIndex → parse-layer semantics (keepNext/keepLines/widow/table-row flags).
  // DOM measurement only has geometry; these constraints decide page cut points (no orphan headings / unbreakable lines / repeated table headers).
  const blockMetaOf = useCallback(
    (docxIndex: number): BlockMeta | undefined => {
      const b = doc?.parsed.blocks.find((bl) => bl.docxIndex === docxIndex)
      if (!b) return undefined
      if (b.type === 'table') {
        if (!b.originalXml || !/tblHeader|cantSplit/.test(b.originalXml)) return undefined
        return { tableRowFlags: tableRowFlags(b.originalXml) }
      }
      const styleDisplay = b.styleId ? doc?.parsed.styles.get(b.styleId)?.display : undefined
      const keepNext = b.format?.keepNext ?? styleDisplay?.keepNext
      const keepLines = b.format?.keepLines ?? styleDisplay?.keepLines
      const widowOff = b.format?.widowControl === false
      const fnExtra = footnoteExtraOf(b)
      if (!keepNext && !keepLines && !widowOff && fnExtra === 0) return undefined
      return {
        ...(keepNext ? { keepNext: true } : {}),
        ...(keepLines ? { keepLines: true } : {}),
        ...(widowOff ? { widowControl: false as const } : {}),
        ...(fnExtra > 0 ? { footnoteExtraPx: fnExtra } : {}),
      }
    },
    [doc, footnoteExtraOf],
  )

  // per-page footnote collection: the page of the referencing block → that page's footnote entries (number/text/estimated height)
  const pageFootnotesOf = useCallback(
    (blocks: BlockBox[], slices: PageSlice[]): PageNoteItem[][] => {
      const out: PageNoteItem[][] = slices.map(() => [])
      if (!doc || footnotes.length === 0 || !section) return out
      const noOf = new Map(footnotes.map((f, i) => [f.id, i + 1]))
      for (const b of blocks) {
        if (b.docxIndex === undefined) continue
        const pb = doc.parsed.blocks.find((bl) => bl.docxIndex === b.docxIndex)
        if (!pb) continue
        const ids = blockNoteScanRuns(pb)
          .filter((r) => r.noteRef?.kind === 'footnote')
          .map((r) => r.noteRef!.id)
        if (ids.length === 0) continue
        const page = pageAt(slices, b.top + 0.5) - 1
        const sec = sections.find((s) => b.docxIndex! <= s.lastBlockIndex)?.settings ?? section
        const contentW = twipsToPx(sec.pageWidth - sec.marginLeft - sec.marginRight)
        for (const id of ids) {
          const fn = footnotes.find((f) => f.id === id)
          if (!fn) continue
          out[page]?.push({
            no: noOf.get(id) ?? 0,
            id,
            text: fn.text,
            ...(fn.richParas ? { richParas: fn.richParas } : {}),
            height: estimateFootnoteHeight(fn.text, contentW, sec.docGrid),
          })
        }
      }
      return out
    },
    [doc, footnotes, sections, section],
  )

  // endnote-area entries (placed together at the document end, shared by pagination preview and page slicing): height estimated with the final section's content width
  const endnoteItems = useMemo<PageNoteItem[]>(() => {
    if (!section || endnotes.length === 0) return []
    const sec = sections[sections.length - 1]?.settings ?? section
    const contentW = twipsToPx(sec.pageWidth - sec.marginLeft - sec.marginRight)
    return endnotes.map((n, i) => ({
      no: i + 1,
      id: n.id,
      text: n.text,
      ...(n.richParas ? { richParas: n.richParas } : {}),
      height: estimateFootnoteHeight(n.text, contentW, sec.docGrid),
    }))
  }, [endnotes, sections, section])

  const colMode = useMemo<'none' | 'uniform' | 'mixed'>(() => {
    if (sections.length === 0 || !sections.some((entry) => sectionColumns(entry) > 1)) {
      return 'none'
    }
    const first = sectionColGeom(sections[0])
    const uniform =
      !sections.some(sectionBidi) &&
      !sections.some((entry, index) => index > 0 && entry.startType === 'nextColumn') &&
      sections.every((entry) => {
        const geometry = sectionColGeom(entry)
        return (
          geometry.cols === first.cols &&
          geometry.cols > 1 &&
          geometry.equalWidth &&
          Math.abs(geometry.colWidthPx - first.colWidthPx) < 0.5 &&
          Math.abs(geometry.gapPx - first.gapPx) < 0.5
        )
      })
    return uniform ? 'uniform' : 'mixed'
  }, [sections])

  const colFlow = useMemo(
    () => (colMode === 'uniform' ? sectionColGeom(sections[0]) : null),
    [colMode, sections],
  )

  const hasVAlign = useMemo(
    () => sections.some((entry) => entry.settings.vAlign === 'center' || entry.settings.vAlign === 'bottom'),
    [sections],
  )

  // single-flow measuring state for the columned canvas: temporarily drop CSS columns and
  // set the width to the column width so DOM measurement yields 1-D coordinates matching
  // the engine's column flow (synchronous layout round-trip, no visible flicker)
  const measureSingleFlow = useCallback(
    function run<T>(pm: HTMLElement, fn: () => T): T {
      if ((colMode === 'none' && !hasVAlign) || viewMode !== 'print') return fn()
      pm.classList.add('measuring-columns')
      try {
        return fn()
      } finally {
        pm.classList.remove('measuring-columns')
      }
    },
    [colMode, hasVAlign, viewMode],
  )

  // column-flow geometry gate: when the canvas column CSS is inactive, measure as full-width single flow; the geometry must drop cols to match
  const colGeomsFor = useCallback(
    (geoms: SectionGeom[]): SectionGeom[] => {
      if (colMode !== 'none' && viewMode === 'print') return geoms
      for (const g of geoms) if (g.cols) g.cols = undefined
      return geoms
    },
    [colMode, viewMode],
  )

  // real TOC page-number backfill: compute each heading's (docHeading) page from the current real page slicing.
  // Returns page numbers matching docHeadings in document order 1:1; returns null when not computable (page numbers left blank).
  const headingPages = useCallback((): number[] | null => {
    if (!editor || !section) return null
    const pm = document.querySelector('.editor-scroll .ProseMirror') as HTMLElement | null
    if (!pm) return null
    const factor = zoom / 100
    const { mBlocks, slices, secs } = measureSingleFlow(pm, () => {
      const origin = pm.getBoundingClientRect().top + effTopSingle * factor
      const { blocks, totalHeight, sectBreaks } = measureBlocks(pm, origin, factor)
      const live = liveSections(sections, blocks, sectBreaks, delSectBreaks)
      let s: PageSlice[]
      if (live.length > 0) {
        assignSections(blocks, live)
        s = sliceWithLineSplit(
          blocks,
          colGeomsFor(sectionGeoms(live, hfHeightsOf(live))),
          totalHeight,
          factor,
          blockMetaOf,
        )
      } else {
        const contentH = twipsToPx(section.pageHeight) - effTopSingle - effBottomSingle
        s = sliceWithLineSplit(
          blocks,
          [{ contentHeight: contentH, forceBreak: false }],
          totalHeight,
          factor,
          blockMetaOf,
        )
      }
      return { mBlocks: blocks, slices: s, secs: live }
    })
    // same page-number algorithm as the footer path (w:pgNumType start offsets apply to single-section docs too)
    const nums = secs.length > 0 ? pageNumbers(slices, secs) : slices.map((_, i) => i + 1)
    const byEl = new Map(mBlocks.filter((b) => b.el).map((b) => [b.el as HTMLElement, b.top]))
    const pages: number[] = []
    for (const h of collectHeadings(editor.state.doc)) {
      const dom = editor.view.nodeDOM(h.pos) as HTMLElement | null
      const top = dom ? byEl.get(dom) : undefined
      const idx = top === undefined ? 1 : pageAt(slices, top + 1)
      pages.push(nums[Math.min(Math.max(idx, 1), nums.length) - 1] ?? idx)
    }
    return pages
  }, [
    editor,
    section,
    sections,
    zoom,
    blockMetaOf,
    effTopSingle,
    effBottomSingle,
    hfHeightsOf,
    measureSingleFlow,
    colGeomsFor,
    delSectBreaks,
  ])

  // status-bar page number: real page slicing (same algorithm as the pagination preview). Edits remeasure with debounce; scrolling only relocates
  useEffect(() => {
    if (!doc || !section) {
      setPageInfo({ current: 1, total: 1 })
      setLastPageNo(null)
      return
    }
    const scroller = document.querySelector('.editor-scroll')
    if (!scroller) return
    const factor = zoom / 100
    const mTopPx = effTopSingle
    const contentH = twipsToPx(section.pageHeight) - effTopSingle - effBottomSingle
    let slices: PageSlice[] = []
    let timer: number | null = null
    let secWidthSig = ''
    let charSpaceSig = ''
    const pmEl = () => document.querySelector('.editor-scroll .ProseMirror') as HTMLElement | null
    const locate = () => {
      const pm = pmEl()
      if (!pm || slices.length === 0) return
      const pmRect = pm.getBoundingClientRect()
      const scrollRect = scroller.getBoundingClientRect()
      const origin = pmRect.top + mTopPx * factor
      const midScreen = Math.min(scrollRect.top + scrollRect.height / 2, pmRect.bottom)
      // slices use gapless virtual coordinates; subtract the page-gap height above the midpoint
      // (including mid-paragraph inline gaps and repeated-header clone rows, which carry
      // page-repeat-header but not page-gap)
      let gapAbove = 0
      for (const gap of pm.querySelectorAll('.page-gap, .page-repeat-header')) {
        const r = gap.getBoundingClientRect()
        if (r.top < midScreen) gapAbove += Math.min(r.height, midScreen - r.top)
      }
      const midY = (midScreen - origin - gapAbove) / factor
      // visible-page numbering so the status bar and F9 NUMPAGES agree with the gap widgets
      const current = visiblePageCount(slices, pageAt(slices, midY))
      const total = visiblePageCount(slices)
      setPageInfo((prev) =>
        prev.current === current && prev.total === total ? prev : { current, total },
      )
    }
    const remeasure = () => {
      const pm = pmEl()
      if (!pm) return
      const tStart = performance.now()
      let tMeasure = 0
      let tSlice = 0
      syncAnchorBands(pm, factor)
      // a columned canvas measures + slices in the single-flow measuring state (fillLineBoxes
      // also reads the DOM for line sampling, so it must share the state); display-state DOM
      // reads like gap positioning happen outside the measuring state
      const measured = measureSingleFlow(pm, () => {
        const t0 = performance.now()
        const origin = pm.getBoundingClientRect().top + mTopPx * factor
        const { blocks, totalHeight, floats, sectBreaks } = measureBlocks(pm, origin, factor)
        tMeasure = performance.now() - t0
        // multi-section: assign blocks to sections by docxIndex; each section has its own content height / forced breaks.
        // liveSections: when a section-break block is deleted, that section merges into the next in real time (effective before saving)
        const secList =
          sections.length > 0
            ? liveSections(sections, blocks, sectBreaks, delSectBreaks)
            : null
        if (secList) assignSections(blocks, secList)
        // the endnote area takes part in page slicing (placed together at the document end; overflows continue on later pages)
        const withEndnotes = appendEndnotesBlock(
          blocks,
          totalHeight,
          endnoteItems,
          FOOTNOTE_SEPARATOR_H,
        )
        const lastSection = secList?.[secList.length - 1]?.settings ?? section
        const withFloatSpill = appendFloatSpillBlock(
          blocks,
          withEndnotes?.totalHeight ?? totalHeight,
          floats,
          lastSection ? twipsToPx(lastSection.marginBottom) : 0,
        )
        const flowH = withFloatSpill ?? withEndnotes?.totalHeight ?? totalHeight
        const hfHs = secList ? hfHeightsOf(secList) : null
        const t1 = performance.now()
        const sliceOutputs: SliceOutputs = { rowFills: [], floatVShifts: [], oversizeClips: [] }
        const s = secList
          ? sliceWithLineSplit(
              blocks,
              colGeomsFor(sectionGeoms(secList, hfHs!)),
              flowH,
              factor,
              blockMetaOf,
              sliceOutputs,
            )
          : sliceWithLineSplit(
              blocks,
              [{ contentHeight: contentH, forceBreak: false }],
              flowH,
              factor,
              blockMetaOf,
              sliceOutputs,
            )
        tSlice = performance.now() - t1
        return {
          blocks,
          secList,
          hfHs,
          s,
          floats,
          rowFills: sliceOutputs.rowFills ?? [],
          floatVShifts: sliceOutputs.floatVShifts ?? [],
          oversizeClips: sliceOutputs.oversizeClips ?? [],
        }
      })
      const { blocks, secList, hfHs, floats, rowFills, floatVShifts, oversizeClips } = measured
      slices = measured.s
      // document-end footer shows the last page's displayed number, not the physical count
      if (slices.length > 0) {
        const lastIdx = slices.length - 1
        const num = secList ? pageNumbers(slices, secList)[lastIdx] : slices.length
        setLastPageNo({
          num,
          text: secList
            ? formatPageNumber(
                num,
                secList[Math.min(slices[lastIdx].section, secList.length - 1)]?.pageNumberFmt,
              )
            : String(num),
        })
      }
      // Auto-refresh TOC page numbers from the fresh slicing, like Word's field
      // update. Gated on dirtyRef — our pagination approximates Word's, so a
      // pristine open keeps the file's numbers. History-exempt: a field result
      // change is not an edit to undo.
      if (editor && dirtyRef.current && slices.length > 0) {
        const nums = secList ? pageNumbers(slices, secList) : slices.map((_, n) => n + 1)
        const byEl = new Map(blocks.filter((b) => b.el).map((b) => [b.el as HTMLElement, b.top]))
        const headings = collectHeadings(editor.state.doc)
        // formatted with the owning section's pgNumType, like the header/footer numbers
        const displays = headings.map((h) => {
          const dom = editor.view.nodeDOM(h.pos) as HTMLElement | null
          const top = dom ? byEl.get(dom) : undefined
          if (top === undefined) return undefined
          const idx = Math.min(Math.max(pageAt(slices, top + 1), 1), nums.length)
          const fmt =
            secList?.[Math.min(slices[idx - 1].section, secList.length - 1)]?.pageNumberFmt
          return formatPageNumber(nums[idx - 1] ?? idx, fmt)
        })
        const tr = editor.state.tr
        if (applyTocPageDisplays(editor.state.doc, tr, headings, displays)) {
          tr.setMeta('addToHistory', false)
          editor.view.dispatch(tr)
        }
      }
      // M4 always-on pagination in the canvas: render page gaps before page-leading blocks
      // (print view only; gaps don't count as content — measureBlocks subtracts them, so
      // slice results are gap-independent and refresh is idempotent)
      let tGapsBuild: number | undefined
      let tSetGaps: number | undefined
      const tGaps0 = performance.now()
      if (editor) {
        const gaps: PageGapSpec[] = []
        const gapIds = new Set<string>()
        let firstPageFloats: { els: HTMLElement[]; key: string } | undefined
        if (viewMode === 'print' && !readMode) {
          const pmRect = pm.getBoundingClientRect()
          const pageNotes = pageFootnotesOf(blocks, slices)
          // per-page header/footer for the gaps (previous page's footer + next page's
          // header), variant-selected like the pagination preview (first page / odd-even /
          // per-section references), with real page numbers for the '#' marker
          const nums = secList ? pageNumbers(slices, secList) : slices.map((_, n) => n + 1)
          const firsts = sectionFirstPages(slices)
          const refs = secList ? effectiveHfRefs(secList) : effRefsAll
          const pageHfOf = (
            pageIdx: number,
            kind: 'header' | 'footer',
          ): { value: HeaderFooter | null; images?: HfImage[]; floats: HfImage[] } => {
            const pageNo = nums[pageIdx]
            const splitImages = (images?: HfImage[] | null) => ({
              images: images?.filter((image) => !image.floating),
              floats: images?.filter((image) => image.floating) ?? [],
            })
            const si = secList?.length ? Math.min(slices[pageIdx].section, secList.length - 1) : 0
            const single = !secList || secList.length <= 1
            const variant = (
              single ? titlePg && pageIdx === 0 : secList[si].titlePg && firsts[pageIdx]
            )
              ? 'first'
              : evenOddHf && pageNo % 2 === 0
                ? 'even'
                : 'default'
            const sectionIndex = secList ? (sectionIndices.get(secList[si].lastBlockIndex) ?? si) : si
            const images = storyImagesAt(sectionIndex, kind, variant, refs[si])
            return {
              value: headerFooterValueAt(sectionIndex, kind, variant, refs[si]),
              ...splitImages(images),
            }
          }
          const floatBoxOf = (pageIdx: number): HfFloatBox => {
            const settings = secList?.[slices[pageIdx].section]?.settings ?? section
            const heights = hfHs?.[slices[pageIdx].section] ?? singleHfPx
            return {
              pageW: twipsToPx(settings.pageWidth),
              pageH: twipsToPx(settings.pageHeight),
              marginLeft: twipsToPx(settings.marginLeft),
              marginRight: twipsToPx(settings.marginRight),
              marginTop: effectiveTopPx(settings, heights.headerPx),
              marginBottom: effectiveBottomPx(settings, heights.footerPx),
              headerDist: twipsToPx(settings.headerDist ?? 720),
              sectMarginTop: twipsToPx(settings.marginTop),
            }
          }
          const pageNoTextOf = (pageIdx: number) =>
            formatPageNumber(
              nums[pageIdx],
              secList?.[Math.min(slices[pageIdx].section, secList.length - 1)]?.pageNumberFmt,
            )
          const hfSig = (v: HeaderFooter | null | undefined) =>
            v ? `${v.text}·${v.pageNumber ? 1 : 0}·${v.paras?.length ?? 0}` : ''
          const floatSig = (images: HfImage[]) =>
            images
              .map(
                (image) =>
                  `${image.dataUrl.length}:${hashStr(image.dataUrl.slice(0, 1024) + image.dataUrl.slice(-1024))}:${image.posXPx ?? image.posH ?? ''}:${image.posYPx ?? image.posV ?? ''}:${image.posHRel ?? ''}${image.posVRel ?? ''}:${image.widthPx ?? ''}x${image.heightPx ?? ''}${image.washout ? ':w' : ''}`,
              )
              .join('|')
          const visiblePages = visiblePageCount(slices)
          // stopgap until per-section canvas geometry: a landscape section's header/footer
          // strip must not overflow the (portrait) canvas paper it is drawn on
          const canvasPaperW = pmRect.width / factor
          slices.slice(1).forEach((slice, k) => {
            // an even/odd section's zero-height blank page shares its start with the following page: draw only one gap band on the canvas
            if (slice.start === slices[k].start) return
            // gap = previous page's (its section's) bottom margin + inter-page band + this page's (its section's) top margin
            const prevSec = secList?.[slices[k].section]?.settings ?? section
            const nextSec = secList?.[slice.section]?.settings ?? section
            // effective margins after header/footer push-down (an over-tall header pushes the body down)
            const nextHf = hfHs?.[slice.section] ?? singleHfPx
            const prevHf = hfHs?.[slices[k].section] ?? singleHfPx
            const metrics = {
              marginTop: effectiveTopPx(nextSec, nextHf.headerPx),
              marginBottom: effectiveBottomPx(prevSec, prevHf.footerPx),
              marginLeft: twipsToPx(nextSec.marginLeft),
              marginRight: twipsToPx(nextSec.marginRight),
            }
            // previous page's footer (bottom-margin band) + next page's header (top-margin
            // band), so the canvas shows headers/footers on every page like Word
            const gapFooter = pageHfOf(k, 'footer')
            const gapHeader = pageHfOf(k + 1, 'header')
            const hfEls: HTMLElement[] = []
            if (hfHasVisibleContent(gapFooter.value, gapFooter.images)) {
              const box = sectionPageBox(prevSec)
              const el = makeGapHfEl({
                kind: 'footer',
                value: gapFooter.value ?? { text: '' },
                images: gapFooter.images,
                pageNo: pageNoTextOf(k),
                pageTotal: visiblePages,
              })
              el.style.top = 'auto'
              el.style.bottom = `${GAP_BAND + metrics.marginTop + box.footerDist}px`
              el.style.width = `${Math.min(box.width, canvasPaperW) - 120}px`
              hfEls.push(el)
            }
            if (hfHasVisibleContent(gapHeader.value, gapHeader.images)) {
              const box = sectionPageBox(nextSec)
              const el = makeGapHfEl({
                kind: 'header',
                value: gapHeader.value ?? { text: '' },
                images: gapHeader.images,
                pageNo: pageNoTextOf(k + 1),
                pageTotal: visiblePages,
              })
              el.style.bottom = 'auto'
              el.style.top = `calc(100% - ${Math.max(0, metrics.marginTop - box.headerDist)}px)`
              el.style.width = `${Math.min(box.width, canvasPaperW) - 120}px`
              hfEls.push(el)
            }
            for (const image of gapHeader.floats) {
              hfEls.push(makeHfFloatImgEl(image, floatBoxOf(k + 1), 'gap'))
            }
            const hfProps =
              hfEls.length > 0
                ? {
                    hfEls,
                    // key must cover everything baked into the widgets (both pages'
                    // formatted numbers + total count), or stale PAGE/NUMPAGES survive reuse
                    hfKey: `${pageNoTextOf(k)}·${pageNoTextOf(k + 1)}·${visiblePages}·${hfSig(gapFooter.value)}·${hfSig(gapHeader.value)}·${floatSig(gapFooter.images ?? [])}·${floatSig(gapHeader.images ?? [])}·f${floatSig(gapHeader.floats)}`,
                  }
                : {}
            // previous page's footnotes: rendered into the top of the gap (page-bottom area), with the gap enlarged by the reserved height.
            // in-table gaps carry no footnote area (absolute positioning inside a table-row is unreliable); footnotes stay in the end-of-document list
            const items = pageNotes[k] ?? []
            let notes: HTMLElement | undefined
            let notesKey: string | undefined
            let notesMetrics = metrics
            if (items.length > 0) {
              const fnH = items.reduce((s, n) => s + n.height, 0) + FOOTNOTE_SEPARATOR_H
              const contentW = twipsToPx(
                prevSec.pageWidth - prevSec.marginLeft - prevSec.marginRight,
              )
              notes = makeGapNotesEl(items, twipsToPx(prevSec.marginLeft), contentW, fnH, (id) =>
                editNote('footnote', id),
              )
              notesKey = `${Math.round(fnH)}:${items.map((n) => `${n.no}${n.text}`).join('|')}`
              notesMetrics = { ...metrics, marginBottom: metrics.marginBottom + fnH }
            }
            const markShown = () => items.forEach((n) => gapIds.add(n.id))
            const i = blocks.findIndex((b) => Math.abs(b.top - slice.start) < 0.5)
            if (i >= 0 && blocks[i].el) {
              gaps.push({
                el: blocks[i].el!,
                metrics: notesMetrics,
                ...(notes ? { notes, notesKey } : {}),
                ...hfProps,
              })
              markShown()
              return
            }
            // mid-paragraph page break (line-level cut point): insert an inline gap at the broken line. In-table cut points are not decorated yet
            const b = blocks.find(
              (bb) => bb.el && bb.top < slice.start && slice.start < bb.top + bb.height - 0.5,
            )
            if (!b?.el) return
            if (b.el.querySelector('tr')) {
              // in-table cut point: insert an in-table gap row (display:table-row widget)
              // before the broken row (next page's first row). Positioning must subtract the
              // gap's own height: a tr's DOM offset includes in-table gaps above it, so
              // subtract them before comparing with the slice's gapless virtual coordinates
              const gapRects = Array.from(b.el.querySelectorAll('.page-gap-inline')).map((g) =>
                g.getBoundingClientRect(),
              )
              const elTop = b.el.getBoundingClientRect().top
              let matched = false
              let cutRow: Element | null = null
              for (const tr of Array.from(b.el.querySelectorAll('tr')).filter(
                (r) =>
                  !r.closest('.doc-nested-table') && !r.classList.contains('page-repeat-header'),
              )) {
                const trTop = tr.getBoundingClientRect().top
                const gapsAbove = gapRects.reduce((s, g) => (g.top <= trTop ? s + g.height : s), 0)
                const off = (trTop - elTop - gapsAbove) / factor
                // last real row starting at/above the cut = the row the cut falls inside
                if (!tr.classList.contains('page-gap') && off <= slice.start - b.top + 0.5)
                  cutRow = tr
                if (Math.abs(off - (slice.start - b.top)) < 1.5) {
                  matched = true
                  try {
                    const $pos = editor.view.state.doc.resolve(editor.view.posAtDOM(tr, 0))
                    // w:tblHeader repetition: the engine reserved slice.repeatHeader.height
                    // at the top of this page's column, so cloning the source header rows
                    // below the gap fills exactly that space. Clones are decorations —
                    // page-gap-inline keeps them out of the virtual coordinates.
                    let repeatHeaderEls: HTMLElement[] | undefined
                    if (slice.repeatHeader) {
                      const tableEl = tr.closest('table')
                      const srcRows = tableEl
                        ? (Array.from(tableEl.querySelectorAll(':scope > tbody > tr')).filter(
                            (r) =>
                              !r.classList.contains('page-gap') &&
                              !r.classList.contains('page-repeat-header'),
                          ) as HTMLElement[])
                        : []
                      const els: HTMLElement[] = []
                      let acc = 0
                      for (const row of srcRows) {
                        if (acc >= slice.repeatHeader.height - 1.5) break
                        const clone = row.cloneNode(true) as HTMLElement
                        clone.classList.add('page-gap-inline', 'page-repeat-header')
                        clone.setAttribute('contenteditable', 'false')
                        els.push(clone)
                        acc += row.getBoundingClientRect().height / factor
                      }
                      if (els.length > 0) repeatHeaderEls = els
                    }
                    for (let d = $pos.depth; d > 0; d--) {
                      if ($pos.node(d).type.name === 'docTableRow') {
                        gaps.push({
                          pos: $pos.before(d),
                          kind: 'table',
                          metrics,
                          ...hfProps,
                          ...(repeatHeaderEls
                            ? {
                                repeatHeaderEls,
                                // content signature: header edits with unchanged height
                                // must still rebuild the widgets (same rule as hfKey)
                                repeatHeaderKey: `${repeatHeaderEls.length}-${Math.round(slice.repeatHeader!.height)}-${hashStr(repeatHeaderEls.map((e) => e.innerHTML).join('§'))}`,
                              }
                            : {}),
                        })
                        break
                      }
                    }
                  } catch {
                    /* if posAtDOM fails, skip decorating this round */
                  }
                  break
                }
              }
              if (!matched) {
                // in-row cut point (page break between a cell's lines): anchor at the first line after it
                const anchor = nextLineAnchor(b.el, slice.start - b.top, factor)
                const pos = anchor ? posFromAnchor(editor.view, anchor) : undefined
                if (anchor == null || pos == null) return
                const cutCell = singleCutCell(cutRow)
                if (cutCell) {
                  // single-column row: insert a real inline gap band; bleed to the paper
                  // edges from the anchor's block (the widget's containing block)
                  const r = (
                    anchor.node.parentElement?.closest('td > *, th > *') ?? cutCell
                  ).getBoundingClientRect()
                  gaps.push({
                    pos,
                    kind: 'cell',
                    metrics: {
                      ...metrics,
                      marginLeft: metrics.marginLeft + (r.left - pmRect.left) / factor,
                      marginRight: metrics.marginRight + (pmRect.right - r.right) / factor,
                    },
                    ...hfProps,
                  })
                } else {
                  // multi-cell row: keep the zero-height dashed marker (no hfProps — it can't host header/footer strips)
                  gaps.push({ pos, kind: 'cut', metrics })
                }
              }
              return
            }
            const anchor = lineStartAnchor(b.el, slice.start - b.top, factor)
            const pos = anchor ? posFromAnchor(editor.view, anchor) : undefined
            if (pos == null) return
            // fold the block's horizontal indent relative to the content area into negative margins so the gap spans the full paper width
            const elRect = b.el.getBoundingClientRect()
            gaps.push({
              pos,
              metrics: {
                ...notesMetrics,
                marginLeft: metrics.marginLeft + (elRect.left - pmRect.left) / factor,
                marginRight: metrics.marginRight + (pmRect.right - elRect.right) / factor,
              },
              ...(notes ? { notes, notesKey } : {}),
              ...hfProps,
            })
            markShown()
          })
          if (slices.length > 0) {
            const floatingImages = pageHfOf(0, 'header').floats
            if (floatingImages.length > 0) {
              const box = floatBoxOf(0)
              firstPageFloats = {
                els: floatingImages.map((image) => makeHfFloatImgEl(image, box, 'lead')),
                key: `${floatSig(floatingImages)}·${Math.round(box.pageW)}x${Math.round(box.pageH)}·${Math.round(box.marginTop)}·${Math.round(box.sectMarginTop)}`,
              }
            }
          }
          // TOC page numbers: the file's cached PAGEREF results are stale (generators
          // write them against a layout that never matches; Word silently refreshes on
          // open, we never write back). Backfill the display from the live layout —
          // DOM-only, inside contenteditable=false subtrees the save path never reads.
          const tocLines = pm.querySelectorAll<HTMLElement>('.doc-toc-line[data-toc-anchor]')
          if (tocLines.length > 0) {
            const anchorIdx = new Map<string, number>()
            for (const b of doc.parsed.blocks) {
              if (b.docxIndex == null) continue
              for (const a of b.hiddenBookmarks ?? []) anchorIdx.set(a, b.docxIndex)
            }
            const topByIdx = new Map<number, number>()
            for (const b of blocks) {
              if (b.docxIndex != null) topByIdx.set(b.docxIndex, b.top)
            }
            for (const el of tocLines) {
              const idx = anchorIdx.get(el.getAttribute('data-toc-anchor') ?? '')
              const top = idx === undefined ? undefined : topByIdx.get(idx)
              if (top === undefined) continue
              const pageEl = el.querySelector('.doc-toc-page')
              // pageAt is 1-based; pageNoTextOf indexes nums/slices 0-based
              const pageIdx = Math.max(0, Math.min(pageAt(slices, top + 1) - 1, slices.length - 1))
              if (pageEl && slices.length > 0) pageEl.textContent = pageNoTextOf(pageIdx)
            }
          }
        }
        tGapsBuild = performance.now() - tGaps0
        const tSet0 = performance.now()
        const rowFillElements: Array<{ el: Element; targetPx: number }> = []
        for (const fill of rowFills) {
          const block = blocks.find(
            (candidate) => candidate.tableRows && Math.abs(candidate.top - fill.blockTop) < 0.5,
          )
          if (!block?.el) continue
          const rows = Array.from(block.el.querySelectorAll('tr')).filter(
            (row) =>
              !row.closest('.doc-nested-table') &&
              !row.classList.contains('page-gap') &&
              !row.classList.contains('page-repeat-header'),
          )
          const row = rows[fill.row]
          if (row) rowFillElements.push({ el: row, targetPx: fill.targetPx })
        }
        setRowFills(editor.view, rowFillElements)
        const oversizeElements: Array<{ el: HTMLElement; clipPx: number }> = []
        for (const clip of oversizeClips) {
          const block = blocks.find(
            (candidate) =>
              candidate.oversizeLineH !== undefined &&
              Math.abs(candidate.top - clip.blockTop) < 0.5,
          )
          if (block?.el) oversizeElements.push({ el: block.el, clipPx: clip.clipPx })
        }
        setOversizeClips(editor.view, oversizeElements)
        const floatVElements: Array<{ el: Element; dyPx: number }> = []
        for (const shift of floatVShifts) {
          const block = blocks.find(
            (candidate) =>
              candidate.pageRelVyPx !== undefined &&
              Math.abs(candidate.top - shift.blockTop) < 0.5,
          )
          if (block?.el) floatVElements.push({ el: block.el, dyPx: shift.dyPx })
        }
        setFloatVShifts(editor.view, floatVElements)
        setPageGaps(editor.view, gaps, firstPageFloats)
        const colSpecs =
          viewMode === 'print' && !readMode && colMode === 'mixed' && secList
            ? columnLayoutSpecs(blocks, slices, secList)
            : []
        const vaSpecs =
          viewMode === 'print' && !readMode && secList && hfHs
            ? vAlignShiftSpecs(blocks, slices, secList, sectionGeoms(secList, hfHs))
            : []
        const secWSpecs =
          viewMode === 'print' && !readMode && secList && hfHs
            ? sectionWidthSpecs(blocks, secList, sectionGeoms(secList, hfHs))
            : []
        const gridSpecs =
          viewMode === 'print' && !readMode && secList ? sectionGridPitchSpecs(blocks, secList) : []
        const charSpecs =
          viewMode === 'print' && !readMode && secList ? sectionCharSpaceSpecs(blocks, secList) : []
        const specLists = [gridSpecs, charSpecs, secWSpecs, colSpecs, vaSpecs].filter(
          (list) => list.length > 0,
        )
        let layoutSpecs = specLists.flat()
        if (specLists.length > 1) {
          const mergedSpecs = new Map<HTMLElement, ColumnBlockPlacement>()
          for (const spec of layoutSpecs) {
            const previous = mergedSpecs.get(spec.el)
            mergedSpecs.set(
              spec.el,
              previous
                ? {
                    ...previous,
                    ...spec,
                    dx: previous.dx + spec.dx,
                    dy: previous.dy + spec.dy,
                  }
                : spec,
            )
          }
          layoutSpecs = [...mergedSpecs.values()]
        }
        setColumnLayout(editor.view, layoutSpecs)
        alignTableGapFills(pm, factor)
        if (secWSpecs.length > 0) {
          const canvasSettings = secList?.[0]?.settings ?? section
          alignGapHfStrips(pm, twipsToPx(canvasSettings.marginLeft), factor)
        }
        syncFloatShifts(pm, floats, pm.getBoundingClientRect().top + mTopPx * factor, factor)
        clampCellBoxTops(pm, pm.getBoundingClientRect().top, factor)
        const pageWrap = (pm.closest('.page-wrap') as HTMLElement) ?? pm
        const borderSettings = secList?.[0]?.settings ?? section
        syncPageBorders(pageWrap, pageBorderStyleOf(borderSettings), factor)
        syncMarginAnnotations(pageWrap, pm, comments, factor, doc.parsed.blocks, editor.view)
        tSetGaps = performance.now() - tSet0
        const widthSignature = secWSpecs
          .map((spec) => `${Math.round(spec.widthPx ?? -1)}:${Math.round(spec.contentWPx ?? -1)}`)
          .join(',')
        if (widthSignature !== secWidthSig) {
          secWidthSig = widthSignature
          onUpdate()
        }
        const charSpaceSignature =
          charSpecs.length === 0
            ? ''
            : `${charSpecs.length}:${[...new Set(charSpecs.map((spec) => spec.charSpacePt))].join(',')}`
        if (charSpaceSignature !== charSpaceSig) {
          charSpaceSig = charSpaceSignature
          onUpdate()
        }
        // the last page paints as a full sheet like the ones above it:
        // extend the canvas to that page's paper bottom, measured from the last gap
        const gapEls = pm.querySelectorAll('.page-gap')
        const lastGapEl = gapEls[gapEls.length - 1]
        if (lastGapEl && slices.length > 1) {
          const last = slices[slices.length - 1]
          const lastSec = secList?.[last.section]?.settings ?? section
          const lastHf = hfHs?.[last.section] ?? singleHfPx
          const paperTop =
            (lastGapEl.getBoundingClientRect().bottom - pm.getBoundingClientRect().top) / factor -
            effectiveTopPx(lastSec, lastHf.headerPx)
          pm.style.minHeight = `${Math.round(paperTop + twipsToPx(lastSec.pageHeight))}px`
        } else {
          pm.style.removeProperty('min-height')
        }
        setEndnotesAreaTop(
          endnoteItems.length > 0
            ? endnotesAnchorY(
                pm,
                (pm.closest('.page-wrap') ?? pm).getBoundingClientRect().top,
                factor,
              )
            : null,
        )
        // for real-device verification/troubleshooting: current slices and block geometry (read-only snapshot, no functional dependency)
        ;(window as unknown as Record<string, unknown>).__pageDebug = {
          slices,
          blocks: blocks.map((b) => ({ top: b.top, height: b.height, docxIndex: b.docxIndex })),
          remeasureMs: performance.now() - tStart,
          measureMs: tMeasure,
          sliceMs: tSlice,
          gapsBuildMs: tGapsBuild,
          setGapsMs: tSetGaps,
        }
        requestAnimationFrame(() => {
          const tf = performance.now()
          requestAnimationFrame(() => {
            const dbg = (window as unknown as Record<string, Record<string, unknown>>).__pageDebug
            if (dbg) dbg.frameMs = performance.now() - tf
          })
        })
        setGapNoteIds((prev) => {
          if (prev.size === gapIds.size && [...gapIds].every((id) => prev.has(id))) return prev
          return gapIds
        })
      }
      locate()
    }
    const onUpdate = () => {
      if (timer) window.clearTimeout(timer)
      timer = window.setTimeout(remeasure, 300)
    }
    remeasure()
    // async @font-face loading triggers a full reflow (line-break points change); pagination must be remeasured
    document.fonts.ready.then(onUpdate).catch(() => {})
    document.fonts.addEventListener('loadingdone', onUpdate)
    scroller.addEventListener('scroll', locate, { passive: true })
    editor?.on('update', onUpdate)
    return () => {
      if (timer) window.clearTimeout(timer)
      document.fonts.removeEventListener('loadingdone', onUpdate)
      scroller.removeEventListener('scroll', locate)
      editor?.off('update', onUpdate)
    }
  }, [
    doc,
    section,
    sections,
    zoom,
    editor,
    viewMode,
    readMode,
    colMode,
    blockMetaOf,
    pageFootnotesOf,
    endnoteItems,
    editNote,
    effTopSingle,
    effBottomSingle,
    singleHfPx,
    hfHeightsOf,
    measureSingleFlow,
    colGeomsFor,
    header,
    footer,
    hfVariants,
    titlePg,
    evenOddHf,
    headerFooterValueAt, effRefsAll, shownHfParts, sectionIndices, storyImagesAt,
    delSectBreaks,
  ])

  // section at the cursor: the target the Layout tab acts on
  useEffect(() => {
    if (!editor || sections.length === 0) {
      setActiveSection(0)
      return
    }
    const locateSection = () => {
      const { $head } = editor.state.selection
      const pmDoc = editor.state.doc
      const topIndex = $head.depth > 0 ? $head.index(0) : 0
      let docxIndex: number | null = null
      for (let i = Math.min(topIndex, pmDoc.childCount - 1); i >= 0; i--) {
        const di = pmDoc.child(i).attrs?.docxIndex as number | null | undefined
        if (di !== null && di !== undefined) {
          docxIndex = di
          break
        }
      }
      const s =
        docxIndex === null ? 0 : sections.findIndex((sec) => docxIndex! <= sec.lastBlockIndex)
      setActiveSection(s >= 0 ? s : sections.length - 1)
    }
    locateSection()
    editor.on('selectionUpdate', locateSection)
    return () => {
      editor.off('selectionUpdate', locateSection)
    }
  }, [editor, sections])

  /** Word word-count dialog: pages/lines estimated from the current layout */
  const openStats = useCallback(() => {
    if (!editor) return
    const text = documentTextForWordCount(editor.state.doc, '')
    const wordText = documentTextForWordCount(editor.state.doc)
    const pm = document.querySelector('.ProseMirror')
    const zoomFactor = zoom / 100
    let lines = 0
    if (pm) {
      for (const el of Array.from(pm.children) as HTMLElement[]) {
        const cs = getComputedStyle(el)
        let lh = parseFloat(cs.lineHeight)
        if (!Number.isFinite(lh) || lh <= 0) lh = (parseFloat(cs.fontSize) || 15) * 1.2
        lines += Math.max(1, Math.round(el.getBoundingClientRect().height / zoomFactor / lh))
      }
    }
    // Word's paragraph figure counts non-empty paragraphs, including those
    // inside table cells (descendants, not just top-level children)
    let paragraphs = 0
    editor.state.doc.descendants((node) => {
      if (node.isTextblock && node.textContent.trim() !== '') paragraphs++
      return true
    })
    setStats({
      pages: pageInfo.total,
      words: countWords(wordText),
      asianChars: asianCharCount(text),
      nonAsianWords: nonAsianWordCount(wordText),
      charsNoSpace: text.replace(/\s/g, '').length,
      charsWithSpace: text.replace(/\n/g, '').length,
      paragraphs,
      lines,
    })
  }, [editor, zoom, pageInfo.total])

  // "has unsaved changes" check shared by the close guard and autosave; refreshed on every
  // render (all edit paths forceRender), so the guard's query reads the latest value
  const anyDirtyRef = useRef(false)
  const hasUnsavedChanges = isDocDirty(fileCtxRef.current)
  anyDirtyRef.current = hasUnsavedChanges
  const mcpRecoveryState: readonly unknown[] = [
    editor?.state.doc,
    sectionDirty,
    section,
    sectionsDirty,
    sections,
    trailingStartType,
    pageColorDirty,
    pageColor,
    numberingDirty,
    pendingNumbering,
    styleUpserts,
    titlePgDirty,
    titlePg,
    evenOddHfDirty,
    evenOddHf,
    header,
    footer,
    hfVariants,
    watermarkDirty,
    watermark,
    inksDirty,
    inkAnnotations,
    notesDirty,
    footnotes,
    endnotes,
    sourcesDirty,
    sources,
    themeFontsDirty,
    themeFonts,
    themeColorsDirty,
    themeColors,
    commentsDirty,
    comments,
    protectionDirty,
    protection,
  ]
  useLayoutEffect(() => {
    const previous = mcpRecoveryStateRef.current
    const changed =
      previous === null ||
      previous.length !== mcpRecoveryState.length ||
      mcpRecoveryState.some((value, index) => !Object.is(value, previous[index]))
    if (hasUnsavedChanges && changed) mcpRecoveryVersionRef.current += 1
    mcpRecoveryStateRef.current = mcpRecoveryState
  })

  // close guard: the main process queries dirty state before closing a tab/window; choosing "Save" runs a full save and reports back
  useEffect(() => {
    const offCheck = window.desktop.onCloseCheck?.(() => {
      window.desktop.reportCloseCheck({
        dirty: !!doc && (anyDirtyRef.current || dirtyRef.current),
        autoSave: autoSave && !!doc?.filePath,
        filePath: doc?.filePath ?? null,
      })
    })
    const offSave = window.desktop.onCloseSaveRequest?.(() => {
      // Closing must not report success while edits are still unpersisted, so a
      // save that raced with typing is retried until the file catches up.
      // save(false) never prompts — a pathless first save lands silently in the
      // default folder — so retrying is always safe; reporting "persisted" just
      // because the snapshot had no path yet would close over mid-save edits.
      void saveUntilPersisted({
        save: () => save(false),
        wasIncomplete: () => saveIncompleteRef.current,
        hasPath: () => true,
      }).then(
        (ok) => window.desktop.reportCloseSaveResult(ok === true),
        () => window.desktop.reportCloseSaveResult(false),
      )
    })
    return () => {
      offCheck?.()
      offSave?.()
    }
  }, [doc, save, autoSave])

  // autosave: every 30s and on window blur, silently persist pending changes
  useEffect(() => {
    if (tornDown || !autoSave || !doc || !doc.filePath) return
    const tick = () => {
      if (!isDocDirty(fileCtxRef.current)) return
      if (editor?.view.composing) return // don't interrupt IME input
      const active = document.activeElement as HTMLElement | null
      if (active?.closest('td[contenteditable], .doc-textbox')) return // mid in-place edit
      void save(false, true)
    }
    const id = window.setInterval(tick, 30_000)
    window.addEventListener('blur', tick)
    return () => {
      window.clearInterval(id)
      window.removeEventListener('blur', tick)
    }
  }, [tornDown, autoSave, doc, editor, save])

  useEffect(() => {
    // editing shortcuts only fire when focus is in an editor surface (main
    // ProseMirror, textbox sub-editor, in-place table cell) or nowhere at all —
    // never while typing in the find box or other form fields
    const focusInEditor = () => {
      const el = document.activeElement
      if (!el || el === document.body) return true
      return !!(el as HTMLElement).closest('.ProseMirror, td[contenteditable]')
    }
    const handler = (e: KeyboardEvent) => {
      const canEdit = !!editor?.isEditable && focusInEditor()
      if ((e.metaKey || e.ctrlKey) && e.key === 's') {
        e.preventDefault()
        void save(e.shiftKey)
      }
      if ((e.metaKey || e.ctrlKey) && e.key === 'o') {
        e.preventDefault()
        void openFile()
      }
      if ((e.metaKey || e.ctrlKey) && e.key === 'f') {
        e.preventDefault()
        if (doc) setShowFind(true)
      }
      if ((e.metaKey || e.ctrlKey) && !e.shiftKey && !e.altKey && e.key === 'h') {
        e.preventDefault()
        if (doc) {
          setShowFind(true)
          setFindFocusReplace((nonce) => nonce + 1)
        }
      }
      if (
        (e.metaKey || e.ctrlKey) &&
        !e.shiftKey &&
        !e.altKey &&
        e.code === 'Slash' &&
        doc
      ) {
        e.preventDefault()
        setShowShortcuts(true)
      }
      // Word dialog shortcuts: Font ⌘D / Paragraph ⌥⌘M / Hyperlink ⌘K
      if ((e.metaKey || e.ctrlKey) && !e.shiftKey && !e.altKey && e.key === 'd' && doc && canEdit) {
        e.preventDefault()
        setShowFontDialog(true)
      }
      if ((e.metaKey || e.ctrlKey) && e.altKey && e.code === 'KeyM' && doc && canEdit) {
        e.preventDefault()
        setShowParaDialog(true)
      }
      if ((e.metaKey || e.ctrlKey) && !e.shiftKey && !e.altKey && e.key === 'k' && doc && canEdit) {
        e.preventDefault()
        setShowLinkModal(true)
      }
      if (e.key === 'F9' && doc && editor?.isEditable) {
        e.preventDefault()
        updateFields()
      }
      // Word alignment shortcuts
      const ALIGN_KEYS: Record<string, 'left' | 'center' | 'right' | 'justify'> = {
        l: 'left',
        e: 'center',
        r: 'right',
        j: 'justify',
      }
      if (
        (e.metaKey || e.ctrlKey) &&
        !e.shiftKey &&
        !e.altKey &&
        e.key in ALIGN_KEYS &&
        editor &&
        canEdit
      ) {
        e.preventDefault()
        // route into a focused textbox sub-editor, like the ribbon does
        const target = getActiveSubEditor() ?? editor
        setSelectionAlign(target, ALIGN_KEYS[e.key])
      }
      const spacingKeys: Record<string, number> = { Digit1: 1, Digit2: 2, Digit5: 1.5 }
      if (
        (e.metaKey || e.ctrlKey) &&
        !e.shiftKey &&
        !e.altKey &&
        e.code in spacingKeys &&
        editor &&
        canEdit
      ) {
        e.preventDefault()
        const attrs = { lineSpacing: spacingKeys[e.code], lineRule: null, lineRawTwips: null }
        const subEditor = getActiveSubEditor()
        if (subEditor) subEditor.chain().focus().updateAttributes('docParagraph', attrs).run()
        else setParaAttrs(editor, attrs)
      }
      const styleKeys: Record<string, 'p' | 'h1' | 'h2' | 'h3'> = {
        Digit0: 'p',
        Digit1: 'h1',
        Digit2: 'h2',
        Digit3: 'h3',
      }
      if (
        (e.metaKey || e.ctrlKey) &&
        e.altKey &&
        !e.shiftKey &&
        e.code in styleKeys &&
        editor &&
        canEdit
      ) {
        e.preventDefault()
        if (!getActiveSubEditor()) applyParagraphStyle(editor, styleKeys[e.code])
      }
      if (
        (e.metaKey || e.ctrlKey) &&
        e.shiftKey &&
        !e.altKey &&
        (e.code === 'Period' || e.code === 'Comma') &&
        editor &&
        canEdit
      ) {
        e.preventDefault()
        ribbonActionsRef.current.stepFontSize?.(e.code === 'Period' ? 1 : -1)
      }
      if (
        (e.metaKey || e.ctrlKey) &&
        !e.shiftKey &&
        !e.altKey &&
        (e.code === 'BracketRight' || e.code === 'BracketLeft') &&
        editor &&
        canEdit
      ) {
        e.preventDefault()
        ribbonActionsRef.current.nudgeFontSize?.(e.code === 'BracketRight' ? 1 : -1)
      }
      const verticalAlign = e.shiftKey
        ? e.code === 'Equal'
          ? 'superscript'
          : null
        : e.code === 'Period'
          ? 'superscript'
          : e.code === 'Comma'
            ? 'subscript'
            : null
      if ((e.metaKey || e.ctrlKey) && !e.altKey && verticalAlign && editor && canEdit) {
        e.preventDefault()
        const target = getActiveSubEditor() ?? editor
        const current = target.getAttributes('docTextStyle').vertAlign
        target
          .chain()
          .focus()
          .setMark('docTextStyle', { vertAlign: current === verticalAlign ? null : verticalAlign })
          .run()
      }
      if (e.shiftKey && e.key === 'F3' && editor && canEdit) {
        e.preventDefault()
        const target = getActiveSubEditor() ?? editor
        applyCase(target, nextCaseMode(selectionText(target)))
      }
      if (e.ctrlKey && !e.metaKey && !e.shiftKey && !e.altKey && e.code === 'Space' && canEdit) {
        e.preventDefault()
        ;(getActiveSubEditor() ?? editor)?.chain().focus().unsetAllMarks().run()
      }
      if (e.ctrlKey && !e.metaKey && !e.altKey && e.code === 'KeyM' && editor && canEdit) {
        e.preventDefault()
        if (!getActiveSubEditor()) stepParagraphIndent(editor, e.shiftKey ? -1 : 1)
      }
      if ((e.metaKey || e.ctrlKey) && !e.altKey && e.code === 'KeyT' && editor && canEdit) {
        e.preventDefault()
        if (!getActiveSubEditor()) stepHangingIndent(editor, e.shiftKey ? -1 : 1)
      }
      if (e.ctrlKey && !e.metaKey && !e.shiftKey && !e.altKey && e.code === 'KeyQ' && canEdit) {
        e.preventDefault()
        if (editor && !getActiveSubEditor()) clearParagraphFormatting(editor)
      }
      if ((e.metaKey || e.ctrlKey) && !e.altKey && e.code === 'Digit8' && doc) {
        e.preventDefault()
        setShowMarks((visible) => !visible)
      }
      if (
        (e.metaKey || e.ctrlKey) &&
        e.shiftKey &&
        !e.altKey &&
        e.code === 'KeyE' &&
        doc &&
        canEdit
      ) {
        e.preventDefault()
        setTrackChanges((enabled) => !enabled)
      }
      if ((e.metaKey || e.ctrlKey) && e.shiftKey && !e.altKey && e.code === 'KeyG' && doc) {
        e.preventDefault()
        openStats()
      }
      if ((e.metaKey || e.ctrlKey) && e.altKey && e.code === 'KeyA' && doc && canEdit) {
        e.preventDefault()
        setShowComments(true)
        startNewComment()
      }
      if ((e.metaKey || e.ctrlKey) && e.altKey && doc && canEdit) {
        const endnoteCode = IS_MAC ? 'KeyE' : 'KeyD'
        const kind = e.code === 'KeyF' ? 'footnote' : e.code === endnoteCode ? 'endnote' : null
        if (kind) {
          e.preventDefault()
          insertNote(kind)
        }
      }
      if (e.altKey && e.shiftKey && !e.metaKey && !e.ctrlKey && doc && canEdit) {
        const instruction = e.code === 'KeyD' ? 'DATE' : e.code === 'KeyT' ? 'TIME' : null
        if (instruction) {
          e.preventDefault()
          insertField(instruction)
        }
      }
    }
    window.addEventListener('keydown', handler)
    return () => window.removeEventListener('keydown', handler)
  }, [
    save,
    openFile,
    editor,
    doc,
    updateFields,
    openStats,
    startNewComment,
    insertNote,
    insertField,
  ])

  // double-click an inline equation / click an equation block's edit button (ones with LaTeX source) → reopen the equation dialog for editing
  useEffect(() => {
    const handler = (e: Event) => {
      const detail = (e as CustomEvent<{ pos: number; latex: string; kind?: 'inline' | 'block' }>)
        .detail
      if (editor && doc && detail) setEqEditTarget({ kind: 'inline', ...detail })
    }
    window.addEventListener('docs-edit-inline-math', handler)
    return () => window.removeEventListener('docs-edit-inline-math', handler)
  }, [editor, doc])

  // native application menu → renderer commands
  useEffect(() => {
    return window.desktop.onMenuCommand((command, payload) => {
      const align = (value: 'left' | 'center' | 'right' | 'justify') =>
        editor && setSelectionAlign(editor, value)
      switch (command) {
        case 'new':
          void newFile()
          break
        case 'open':
          void openFile()
          break
        case 'open-path':
          if (payload) void openRecent(payload)
          break
        case 'save':
          void save(false)
          break
        case 'save-as':
          void save(true)
          break
        case 'undo':
          editor?.chain().focus().undo().run()
          break
        case 'redo':
          editor?.chain().focus().redo().run()
          break
        case 'zoom-in':
          setZoom((z) => Math.min(200, Math.round(z) + 10))
          break
        case 'zoom-out':
          setZoom((z) => Math.max(50, Math.round(z) - 10))
          break
        case 'zoom-100':
          setZoom(100)
          break
        case 'zoom-page-width':
          zoomFit('width')
          break
        case 'zoom-whole-page':
          zoomFit('page')
          break
        case 'toggle-dark':
          setDarkCanvas((v) => !v)
          break
        case 'insert-table':
          if (editor && doc) insertTableAt(editor, 3, 3)
          break
        case 'insert-image':
          if (editor && doc) void insertImageViaDialog(editor)
          break
        case 'insert-page-break':
          if (editor && doc) insertPageBreakAt(editor)
          break
        case 'insert-link':
          if (editor && doc) setShowLinkModal(true)
          break
        case 'insert-equation':
          if (editor && doc) setShowEquationModal(true)
          break
        // Menu parity with the shortcuts and the right-click menu
        case 'insert-comment':
          if (editor && doc) {
            setShowComments(true)
            startNewComment()
          }
          break
        case 'font-dialog':
          if (doc) setShowFontDialog(true)
          break
        case 'paragraph-dialog':
          if (doc) setShowParaDialog(true)
          break
        case 'word-count':
          if (doc) openStats()
          break
        case 'bold':
          editor?.chain().focus().toggleMark('bold').run()
          break
        case 'italic':
          editor?.chain().focus().toggleMark('italic').run()
          break
        case 'underline':
          editor?.chain().focus().toggleMark('underline').run()
          break
        case 'align-left':
          align('left')
          break
        case 'align-center':
          align('center')
          break
        case 'align-right':
          align('right')
          break
        case 'align-justify':
          align('justify')
          break
        case 'page-setup':
          setRibbonTabRequest({ tab: 'layout', nonce: Date.now() })
          break
        case 'find':
          if (doc) setShowFind(true)
          break
        case 'export-pdf':
          void exportPdf()
          break
      }
    })
  }, [
    editor,
    doc,
    newFile,
    openFile,
    openRecent,
    save,
    exportPdf,
    zoomFit,
    openStats,
    startNewComment,
  ])

  // Word: TOC entries jump on ⌘/Ctrl+click only; a plain click just places the
  // caret. Resolve the bookmark anchor against the original block XML, fall
  // back to matching the heading text.
  const onDocClick = useCallback(
    (e: ReactMouseEvent) => {
      const commentSpan = (e.target as HTMLElement).closest('.doc-comment') as HTMLElement | null
      if (commentSpan) {
        const ids = (commentSpan.dataset.commentIds ?? '').split(' ')
        if (comments.some((c) => !c.done && ids.includes(c.id))) setShowComments(true)
      }
      if (!e.metaKey && !e.ctrlKey) return
      const line = (e.target as HTMLElement).closest('.doc-toc-line') as HTMLElement | null
      if (!line) return
      let target: Element | null = null
      const anchor = line.dataset.tocAnchor
      if (anchor && doc) {
        const block = doc.parsed.blocks.find((b) => b.originalXml?.includes(`w:name="${anchor}"`))
        if (block && block.docxIndex !== null) {
          target = document.querySelector(`.ProseMirror [data-idx="${block.docxIndex}"]`)
        }
      }
      if (!target) {
        const title = (line.dataset.tocTitle ?? '').replace(/\s+/g, '')
        if (title) {
          target =
            [
              ...document.querySelectorAll(
                '.ProseMirror h1, .ProseMirror h2, .ProseMirror h3, .ProseMirror h4, .ProseMirror h5, .ProseMirror h6',
              ),
            ].find((h) => (h.textContent ?? '').replace(/\s+/g, '') === title) ?? null
        }
      }
      target?.scrollIntoView({ behavior: 'smooth', block: 'start' })
    },
    [doc, comments],
  )

  /** Editor right-click menu, only inside the document body */
  const onDocContextMenu = useCallback(
    (e: ReactMouseEvent) => {
      if (readMode || isProtected) return
      if (!(e.target as HTMLElement).closest('.doc-page')) return
      e.preventDefault()
      // Word behavior: right-clicking outside the selection moves the cursor there first (menu items act on the clicked block)
      if (editor) {
        let protectedElement = (e.target as HTMLElement).closest(
          ".doc-protected[data-doc-protected='image'], .doc-protected.doc-img-float",
        ) as HTMLElement | null
        if (!protectedElement) {
          const under = findFloatImageAt(e.clientX, e.clientY)
          if (under) protectedElement = under.closest('.doc-protected') as HTMLElement | null
        }
        let selectedNode = false
        if (protectedElement) {
          const nodeDOM = editor.view.nodeDOM.bind(editor.view)
          let nodePosition = -1
          editor.state.doc.descendants((node, position) => {
            if (nodePosition !== -1) return false
            if (node.type.name === 'docProtected' && nodeDOM(position) === protectedElement) {
              nodePosition = position
            }
            return nodePosition === -1
          })
          if (nodePosition !== -1) {
            editor.view.dispatch(
              editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, nodePosition)),
            )
            selectedNode = true
          }
        }
        if (!selectedNode) {
          const hit = editor.view.posAtCoords({ left: e.clientX, top: e.clientY })
          if (hit) {
            const { from, to } = editor.state.selection
            if (hit.pos < from || hit.pos > to) editor.commands.setTextSelection(hit.pos)
          }
        }
      }
      setCtxMenu({ x: e.clientX, y: e.clientY })
    },
    [readMode, isProtected, editor],
  )

  // Stable renderer hook for browser tests and local host adapters.
  useEffect(() => {
    window.__genofficeLite = {
      editor,
      openPath: (path: string) => openRecent(path),
      save: () => save(false),
      getStatus: () => status,
      exportPdfTo: (path: string) => exportPdf(path),
    }
  }, [editor, openRecent, save, status, exportPdf])

  // Start polling after the initial file or blank has become the mounted document.
  const hasDocument = doc !== null
  useEffect(() => {
    if (!editor || !hasDocument) return
    const recovery = async () => {
      return createDocxRecoverySnapshot(fileCtxRef.current.doc?.fileName ?? 'document.docx', () =>
        buildDocBytes(fileCtxRef.current),
      )
    }
    return attachMcpLiveSession({
      execute: async (command) => {
        const registered = await executeDocxOperation(editor, command, {
          allocateListNumId,
          continueList,
          createListDef: createCustomListDef,
          restartList,
          hasCharacterStyle: (styleId) =>
            fileCtxRef.current.doc?.parsed.styles.get(styleId)?.type === 'character',
          hasTableStyle: (styleId) =>
            fileCtxRef.current.doc?.parsed.styles.get(styleId)?.type === 'table',
          resolveSectionBreakSource: (afterBlockIndex) =>
            resolveSectionBreakSource(
              editor,
              afterBlockIndex,
              fileCtxRef.current.sections,
              fileCtxRef.current.section,
            ),
          getSectionLayoutState: () => fileCtxRef.current.sections,
          getDifferentOddEvenPages: () => fileCtxRef.current.evenOddHf,
          getSourceBlocks: () => fileCtxRef.current.doc?.parsed.blocks ?? [],
          getNotes: (kind) =>
            kind === 'footnote' ? fileCtxRef.current.footnotes : fileCtxRef.current.endnotes,
          commitInsertedNote: (kind, id) => {
            managedNotesRef.current.set(`${kind}:${id}`, {
              original: null,
              deleteWhenUnreferenced: true,
            })
            const state = fileCtxRef.current
            const next = collectDocxNotes(
              editor,
              state.footnotes,
              state.endnotes,
              managedNotesRef.current,
            )
            noteStateRef.current = next
            state.setFootnotes(next.footnotes)
            state.setEndnotes(next.endnotes)
            state.setNotesDirty(true)
          },
          commitUpdatedNote: (kind, id, original) => {
            const key: ManagedDocxNoteKey = `${kind}:${id}`
            if (!managedNotesRef.current.has(key)) {
              managedNotesRef.current.set(key, {
                original,
                deleteWhenUnreferenced: false,
              })
            }
            const state = fileCtxRef.current
            const next = collectDocxNotes(
              editor,
              state.footnotes,
              state.endnotes,
              managedNotesRef.current,
            )
            noteStateRef.current = next
            state.setFootnotes(next.footnotes)
            state.setEndnotes(next.endnotes)
            state.setNotesDirty(true)
          },
          commitDeletedNote: (kind, id, original) => {
            const key: ManagedDocxNoteKey = `${kind}:${id}`
            const baseline = managedNotesRef.current.get(key)?.original ?? original
            managedNotesRef.current.set(key, {
              original: baseline,
              deleteWhenUnreferenced: true,
            })
            const state = fileCtxRef.current
            const next = collectDocxNotes(
              editor,
              state.footnotes,
              state.endnotes,
              managedNotesRef.current,
            )
            noteStateRef.current = next
            state.setFootnotes(next.footnotes)
            state.setEndnotes(next.endnotes)
            state.setNotesDirty(true)
          },
          getSources: () => fileCtxRef.current.sources,
          commitSources: (nextSources) => {
            const value = [...nextSources]
            sourceStateRef.current = value
            fileCtxRef.current.setSources(value)
            fileCtxRef.current.setSourcesDirty(true)
          },
          getComments: () => fileCtxRef.current.comments,
          commitComments: (nextComments) => {
            const value = [...nextComments]
            commentStateRef.current = value
            fileCtxRef.current.setComments(value)
            fileCtxRef.current.setCommentsDirty(true)
          },
          commitRevisionTracking: (enabled) => {
            setTrackChanges(enabled)
          },
          getProtection: () => fileCtxRef.current.protection,
          commitProtection: (nextProtection) => {
            const state = fileCtxRef.current
            state.setProtection(nextProtection)
            state.setProtectionDirty(true)
            state.dirtyRef.current = true
          },
          getInkAnnotations: () => fileCtxRef.current.inkAnnotations,
          commitInkAnnotations: (nextAnnotations) => {
            const state = fileCtxRef.current
            state.setInkAnnotations([...nextAnnotations])
            state.setInksDirty(true)
            state.dirtyRef.current = true
          },
          exportRedline,
          readComparisonDocument,
          commitCompareResult: (result) => {
            fileCtxRef.current.setCompareResult({
              otherName: result.otherName,
              entries: [...result.entries],
            })
          },
          getDocumentDesign: () => {
            const state = fileCtxRef.current
            return {
              pageColor: state.pageColor,
              watermark: state.watermark,
              themeFonts: state.themeFonts,
              themeColors: state.themeColors,
            }
          },
          commitDocumentDesign: (nextDesign, fields) => {
            commitDocumentDesignState(fileCtxRef.current, nextDesign, fields)
          },
          getHeaderFooterValue: ({ sectionIndex, kind, variant }) => {
            const parsed = fileCtxRef.current.doc?.parsed
            if (!parsed) return null
            const review = editor.state.doc.attrs.headerFooterReview
            const reviewed = reviewedHeaderFooterSections(readSections(parsed), parsed.hfParts, review)
            const edits = sectionHeaderFooterEdits(collectSectionSettingsOverrides(editor))
            const current = headerFooterEditAt(edits, reviewed, sectionIndex, kind, variant)
            if (current) return current
            const rId = effectiveHfRefs(reviewed)[sectionIndex]?.[kind]?.[variant]
            return rId ? hfFromPart(reviewedHeaderFooterParts(parsed.hfParts, review, parsed)[rId]) : null
          },
          loadStaged: (input) => loadStagedDocx(input, loadFile),
          save: async () => {
            if (!(await save(false))) throw new Error('The document was not saved.')
            return { fileName: fileCtxRef.current.doc?.fileName ?? 'document.docx' }
          },
        })
        if (registered.handled) {
          if (!registered.ok) {
            return {
              ok: false,
              error: registered.error,
              message: registered.message,
            }
          }
          const output = registered.output ? { output: { ...registered.output } } : {}
          if (registered.checkpointRecovery === false) return { ok: true, ...output }
          const snapshot = await recovery()
          return { ok: true, ...output, ...(snapshot ? { recovery: snapshot } : {}) }
        }
        return {
          ok: false,
          error: 'unsupported_operation',
          message: `Unsupported operation: ${command.operation}`,
        }
      },
      recoverySnapshot: async (force) => {
        if (!force && !isDocDirty(fileCtxRef.current)) return null
        return (await recovery()) ?? null
      },
      recoveryVersion: () => mcpRecoveryVersionRef.current,
      snapshot: (revision) => ({
        revision,
        fileName: fileCtxRef.current.doc?.fileName ?? null,
        dirty: fileCtxRef.current.dirtyRef.current,
        selection: { ...buildDocxSelectionContext(editor) },
      }),
    })
  }, [editor, hasDocument, loadFile, save, allocateListNumId, continueList, createCustomListDef, restartList])

  // shallow-stable snapshot of every editor read the ribbon displays: caret moves
  // that change none of it keep the reference, so the memoized Ribbon skips
  const formatState = useShallowStable(
    computeFormatState(editor, doc?.parsed.styles, doc?.parsed.docDefaults),
  )

  const ribbonStyles = useMemo(() => (doc ? new Map(doc.parsed.styles) : undefined), [doc])

  /** every function prop of the memoized Ribbon, with stable identities (dispatches into the latest render's closures) */
  const ribbonActions = useStableCallbacks({
    allocateNumId: (kind: 'bullet' | 'ordered') => allocateListNumId(kind),
    createListDef: (levels: CustomNumberingLevel[]) => createCustomListDef(levels),
    onParagraphDialog: () => setShowParaDialog(true),
    onOpen: () => void openFile(),
    onSave: () => void save(false),
    onSaveAs: () => void save(true),
    onSection: (next: SectionSettings) => {
      if (!editor) return
      const result = setSectionLayoutOverride(editor, activeSection, next, sections)
      if (!result.ok) return
      setSections((prev) =>
        prev.map((s, i) => (i === activeSection ? { ...s, settings: next } : s)),
      )
      if (sections.length <= 1 || activeSection === sections.length - 1) {
        setSection(next)
      } else {
        setStatus(t('appSectionSettingsApplied', { n: activeSection + 1 }))
      }
    },
    onInsertSectionBreak: (type: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage') =>
      insertSectionBreak(type),
    onPageColor: (next: string | null) => {
      const result = applyDocxDocumentDesign(
        { pageColor, watermark, themeFonts, themeColors },
        { fields: ['pageColor'], pageColor: next },
      )
      if (result.ok && result.changed) {
        commitDocumentDesignState(fileCtxRef.current, result.state, result.changedFields)
      }
    },
    onWatermark: (next: string | null) => {
      const result = applyDocxDocumentDesign(
        { pageColor, watermark, themeFonts, themeColors },
        { fields: ['watermark'], watermark: next },
      )
      if (result.ok && result.changed) {
        commitDocumentDesignState(fileCtxRef.current, result.state, result.changedFields)
      }
      setStatus(next ? t('appWatermarkSet', { text: next }) : t('appWatermarkRemoved'))
    },
    onThemeFonts: (fonts: ThemeFonts) => {
      const result = applyDocxDocumentDesign(
        { pageColor, watermark, themeFonts, themeColors },
        { fields: ['themeFonts'], themeFonts: fonts },
      )
      if (result.ok && result.changed) {
        commitDocumentDesignState(fileCtxRef.current, result.state, result.changedFields)
      }
      setStatus(t('appThemeFontsChanged'))
    },
    onThemeColors: (colors: ThemeColors) => {
      const result = applyDocxDocumentDesign(
        { pageColor, watermark, themeFonts, themeColors },
        { fields: ['themeColors'], themeColors: colors },
      )
      if (result.ok && result.changed) {
        commitDocumentDesignState(fileCtxRef.current, result.state, result.changedFields)
      }
      setStatus(t('appThemeColorsApplied', { name: colors.name ?? '' }))
    },
    onInkTool: setInkTool,
    onInkPen: setInkPen,
    onInkHighlighter: setInkHighlighter,
    onInkClearAll: clearInks,
    onInsertNote: insertNote,
    onAddSource: (source: SourceInfo) => {
      if (!editor) return
      const result = upsertDocxSource(editor, sources, { source })
      if (!result.ok) {
        setStatus(result.message)
        return
      }
      if (result.changed) {
        const value = [...result.sources]
        sourceStateRef.current = value
        setSources(value)
        setSourcesDirty(true)
      }
      setStatus(t('appSourceAdded', { title: source.title }))
    },
    headingPages,
    onZoom: setZoom,
    onZoomFit: zoomFit,
    onDarkCanvas: setDarkCanvas,
    onHeader: (next: HeaderFooter) => commitHfVariant('header', 'default', next, activeSection),
    onHeaderFooterPicture: (kind: 'header' | 'footer') => insertHfPicture(activeSection, kind, 'default'),
    onPageNumFormat: openPgNumModal,
    onInsertField: insertField,
    onFooter: (next: HeaderFooter) => commitHfVariant('footer', 'default', next, activeSection),
    onPageNumber: (kind: 'header' | 'footer', alignment: 'left' | 'center' | 'right' | null) => {
      if (!editor || sections.length === 0) return
      setHeaderFooterPageNumber(
        editor,
        {
          sectionIndex: hfSectionClamped,
          kind,
          variant: 'default',
          enabled: alignment !== null,
          alignment: alignment ?? 'center',
        },
        sections,
        headerFooterValueAt(hfSectionClamped, kind, 'default'),
      )
    },
    onTitlePg: toggleTitlePg,
    onEvenOddHf: (on: boolean) => {
      if (!editor) return
      const result = setDocumentDifferentOddEvenPages(editor, { enabled: on }, sections, evenOddHf)
      if (!result.ok) return
      setEvenOddHf(on)
      setHfView(on ? 'even' : 'default')
      setStatus(on ? t('appEvenOddOn') : t('appEvenOddOff'))
    },
    onShowMarks: setShowMarks,
    onShowRuler: setShowRuler,
    onShowNav: setShowNav,
    onShowComments: () => setShowComments(true),
    onNewComment: startNewComment,
    onTrackChanges: (enabled: boolean) => {
      if (!editor) return
      const result = setDocxRevisionTracking(editor, { enabled })
      if (result.ok) setTrackChanges(result.enabled)
    },
    onRevisionDisplay: setRevisionDisplay,
    onAcceptRevision: (all: boolean) => handleRevision('accept', all),
    onRejectRevision: (all: boolean) => handleRevision('reject', all),
    onGotoRevision: (dir: 1 | -1) => {
      if (editor) gotoRevision(editor, dir)
    },
    onToggleProtection: toggleProtection,
    onCompare: compareWithFile,
    onViewMode: setViewMode,
    onReadMode: setReadMode,
    onShowGrid: setShowGrid,
    onSplitView: setSplitView,
    onPagePreview: () => setShowPagePreview(true),
  })

  const closeCommentsPanel = useCallback(() => {
    setShowComments(false)
    cancelNewComment()
  }, [cancelNewComment])

  const hasDoc = !!doc
  // Undo/redo availability: refreshed on every transaction so the QAT buttons grey out when empty
  const [histState, setHistState] = useState({ canUndo: false, canRedo: false })
  useEffect(() => {
    if (!editor) return
    const refresh = () =>
      setHistState({ canUndo: editor.can().undo(), canRedo: editor.can().redo() })
    refresh()
    editor.on('transaction', refresh)
    return () => {
      editor.off('transaction', refresh)
    }
  }, [editor])
  const quickActions = useMemo(
    () => (
      <>
        <button
          className="qa-btn"
          title={t('appSaveShortcutTip')}
          aria-label={t('appSaveShortcutTip')}
          disabled={!hasDoc || !hasUnsavedChanges}
          onClick={() => void save(false)}
        >
          <EditorSaveIcon />
        </button>
        <button
          className="qa-btn"
          title={t('appUndo')}
          disabled={!hasDoc || !histState.canUndo}
          onClick={() => editor?.chain().focus().undo().run()}
        >
          <IconUndo size={16} />
        </button>
        <button
          className="qa-btn"
          title={t('appRedo')}
          disabled={!hasDoc || !histState.canRedo}
          onClick={() => editor?.chain().focus().redo().run()}
        >
          <IconRedo size={16} />
        </button>
        <label className={`autosave-toggle ${autoSave ? 'on' : ''}`} title={t('appAutoSaveTip')}>
          <span className="autosave-knob" />
          <span className="autosave-text">{t('appAutoSave')}</span>
          <input
            type="checkbox"
            checked={autoSave}
            onChange={(e) => setAutoSave(e.target.checked)}
          />
        </label>
        <span className="qa-sep" aria-hidden="true" />
      </>
    ),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [hasDoc, hasUnsavedChanges, autoSave, editor, save, lang, histState],
  )
  const mcpDisplayAction = useMemo(
    () => (
      <>
        <McpFullscreenButton />
        <EditorLanguageMenu />
      </>
    ),
    [],
  )

  if (!editor) return null

  const wordCount = wordCountOfDoc(editor.state.doc)

  const canvasSection = sections[0]?.settings ?? section
  const canvasBox = canvasSection ? sectionPageBox(canvasSection) : null
  const canvasTop = canvasSection ? effectiveTopPx(canvasSection, singleHfPx.headerPx) : 0
  const canvasBottom = canvasSection ? effectiveBottomPx(canvasSection, singleHfPx.footerPx) : 0
  const paperWidth = canvasBox
    ? Math.max(canvasBox.width, ...sections.map((entry) => twipsToPx(entry.settings.pageWidth)))
    : 0
  const lastSection = sections[sections.length - 1]?.settings ?? section
  const lastBox = lastSection ? sectionPageBox(lastSection) : null
  const edgeFooterStyle =
    lastBox &&
    canvasBox &&
    (paperWidth - lastBox.width > 0.5 ||
      Math.abs(lastBox.contentWidth - canvasBox.contentWidth) > 0.5)
      ? {
          width: `${lastBox.contentWidth}px`,
          left: `${twipsToPx(lastSection!.marginLeft)}px`,
          transform: 'none',
          bottom: `${lastBox.footerDist}px`,
        }
      : undefined
  const edgeHeaderStyle =
    canvasBox && canvasSection && paperWidth - canvasBox.width > 0.5
      ? {
          width: `${canvasBox.contentWidth}px`,
          left: `${twipsToPx(canvasSection.marginLeft)}px`,
          transform: 'none',
        }
      : undefined
  const docZoomStyle = {
    zoom: zoom / 100,
    '--page-w': canvasBox ? `${paperWidth}px` : undefined,
    '--page-h': canvasBox ? `${canvasBox.height}px` : undefined,
    '--section-content-w': canvasBox ? `${canvasBox.contentWidth}px` : undefined,
    '--page-pad': canvasSection
      ? `${canvasTop}px ${twipsToPx(canvasSection.marginRight)}px ${canvasBottom}px ${twipsToPx(canvasSection.marginLeft)}px`
      : undefined,
    '--header-dist': canvasBox ? `${canvasBox.headerDist}px` : undefined,
    '--footer-dist': canvasBox ? `${canvasBox.footerDist}px` : undefined,
    '--page-bg': pageColor ? `#${pageColor}` : undefined,
    '--page-cols': colFlow && viewMode === 'print' ? colFlow.cols : undefined,
  } as CSSProperties

  const docZoomClass = [
    'doc-zoom',
    showMarks ? 'show-marks' : '',
    `view-${viewMode}`,
    showGrid ? 'show-grid' : '',
  ].join(' ')

  return (
    <div
      className={`app ${readMode ? 'read-mode' : ''}${revisionDisplay !== 'all' ? ` rev-display-${revisionDisplay}` : ''}`}
    >
      <ToastHost />
      {docCss && <style>{docCss}</style>}
      {doc && liveDocCjk != null && (
        <style>{`.doc-page { --doc-line-factor:${docLineFactor(doc.parsed, liveDocCjk)} }`}</style>
      )}
      {doc && (gridPitchPt ?? mixedGridPitchPt) != null && (
        // typed w:docGrid: line-height round(up) expressions snap to this pitch
        <style>{`.doc-page { --doc-grid-pitch:${gridPitchPt ?? mixedGridPitchPt}pt }`}</style>
      )}
      {doc && charSpacePt != null && (
        // w:docGrid charSpace: every character advances natural width + this delta
        <style>{`.doc-page { --doc-char-space:${Math.round(charSpacePt * 10000) / 10000}pt }`}</style>
      )}
      {doc && section && (
        // over-wide tables may spill into the margins (Word/LO), capped at the paper edge
        <style>{`.doc-page { --doc-margin-left:${twipsToPx(section.marginLeft)}px; --doc-margin-right:${twipsToPx(section.marginRight)}px }`}</style>
      )}
      {/* Theme CSS comes from live state, so a Design ▸ Themes/Fonts/Colors pick shows
          on the page immediately instead of only in the saved file */}
      {doc && <style>{docThemeCss(themeFonts, themeColors, !!docBodyFont(doc.parsed))}</style>}
      {colFlow && viewMode === 'print' && (
        // columns (sectPr w:cols): column gap follows the document's w:space; measuring-columns
        // is the single-flow measuring state (columns removed, content-box width = column width,
        // toggled instantaneously for measurement, invisible).
        // .doc-page is border-box, so the measured width must add back the left/right margin padding
        <style>{`.editor-scroll .doc-page { column-count: ${colFlow.cols}; column-gap: ${colFlow.gapPx}px; column-fill: balance; }
.editor-scroll .doc-page.measuring-columns { column-count: auto; width: ${colFlow.colWidthPx + twipsToPx(canvasSection?.marginLeft ?? section?.marginLeft ?? 0) + twipsToPx(canvasSection?.marginRight ?? section?.marginRight ?? 0)}px; }`}</style>
      )}
      <Ribbon
        actionsRef={ribbonActionsRef}
        quickActions={quickActions}
        postFileActions={mcpDisplayAction}
        editor={editor}
        formatState={formatState}
        hasDoc={!!doc}
        blocks={doc?.parsed.blocks ?? EMPTY_BLOCKS}
        styles={ribbonStyles}
        docDefaults={doc?.parsed.docDefaults}
        section={sections[activeSection]?.settings ?? section}
        activeSection={sections.length > 1 ? activeSection : null}
        pageColor={pageColor}
        watermark={watermark}
        themeFonts={themeFonts}
        themeColors={themeColors}
        inkTool={inkTool}
        inkPen={inkPen}
        inkHighlighter={inkHighlighter}
        inkCount={inkAnnotations.length}
        sources={sources}
        zoom={Math.round(zoom)}
        darkCanvas={darkCanvas}
        tabRequest={ribbonTabRequest}
        header={headerFooterValueAt(activeSection, 'header', 'default')}
        footer={headerFooterValueAt(activeSection, 'footer', 'default')}
        titlePg={titlePg}
        evenOddHf={evenOddHf}
        showMarks={showMarks}
        showRuler={showRuler}
        showNav={showNav}
        commentCount={comments.length}
        canComment={!editor.state.selection.empty}
        trackChanges={trackChanges}
        revisionDisplay={revisionDisplay}
        revisionCount={revisionCount}
        isProtected={isProtected}
        filePath={doc?.filePath ?? null}
        viewMode={viewMode}
        readMode={readMode}
        showGrid={showGrid}
        splitView={splitView}
        {...ribbonActions}
      />

      <div className="app-main">
        <div className="app-content">
          <div className={`workspace ${darkCanvas ? 'workspace-dark' : ''}`}>
            {doc && showFind && (
              <FindPanel
                editor={editor}
                focusReplaceNonce={findFocusReplace}
                onClose={() => setShowFind(false)}
              />
            )}
            {doc && showNav && <NavPane editor={editor} doc={editor.state.doc} />}
            <div className="editor-area">
              {editorActive ? (
                <>
                  <main className="editor-scroll">
                    {doc ? (
                      <div
                        className={docZoomClass}
                        onClick={onDocClick}
                        onContextMenu={onDocContextMenu}
                        style={docZoomStyle}
                      >
                        {showRuler && section && (
                          <Ruler
                            section={section}
                            editor={editor}
                            onTabStopsChange={(stops) => {
                              if (!editor) return
                              editor
                                .chain()
                                .focus()
                                .updateAttributes('docParagraph', {
                                  tabStops: serializeParagraphTabStops(stops),
                                })
                                .updateAttributes('docHeading', {
                                  tabStops: serializeParagraphTabStops(stops),
                                })
                                .updateAttributes('docListItem', {
                                  tabStops: serializeParagraphTabStops(stops),
                                })
                                .run()
                            }}
                          />
                        )}
                        <div className={`page-wrap ${section?.pageBorder ? 'page-bordered' : ''}`}>
                          {watermark && (
                            <div className="page-watermark" aria-hidden="true">
                              {watermark}
                            </div>
                          )}
                          {!readMode && (
                            <div
                              className={`hf-variant-chips${titlePg || evenOddHf ? '' : ' hf-chips-idle'}`}
                            >
                              {/* Always-available entry point: the ribbon checkbox alone was
                          undiscoverable while editing the header, so the toggle also lives here
                          (revealed on header hover until enabled) */}
                              <button
                                className={`hf-first-toggle${titlePg ? ' on' : ''}`}
                                title={t('ribbonDiffFirstPageTip')}
                                onClick={() => toggleTitlePg(!titlePg)}
                              >
                                {titlePg ? '✓ ' : ''}
                                {t('ribbonDiffFirstPage')}
                              </button>
                              {titlePg && (
                                <button
                                  className={headerAreaView === 'first' ? 'on' : ''}
                                  onClick={() => setHfView('first')}
                                >
                                  {t('appFirstPage')}
                                </button>
                              )}
                              {(titlePg || evenOddHf) && (
                                <button
                                  className={headerAreaView === 'default' ? 'on' : ''}
                                  onClick={() => setHfView('default')}
                                >
                                  {evenOddHf ? t('appOddPage') : t('appDefaultPage')}
                                </button>
                              )}
                              {evenOddHf && (
                                <button
                                  className={headerAreaView === 'even' ? 'on' : ''}
                                  onClick={() => setHfView('even')}
                                >
                                  {t('appEvenPage')}
                                </button>
                              )}
                            </div>
                          )}
                          {(multiHf ||
                            (hfViewTouched && effHfView !== 'default') ||
                            shownHeader?.text ||
                            shownHeader?.paras?.length ||
                            hfImagesOf('header')?.length) && (
                            <HeaderFooterArea
                              kind="header"
                              value={shownHeader ?? { text: '' }}
                              images={hfImagesOf('header')}
                              readOnly={isProtected || readMode}
                              onCommit={(next) => commitHf('header', next)}
                              onInsertPicture={() => insertHfPicture(hfSectionClamped, 'header', headerAreaView)}
                              pageTotal={pageInfo.total}
                              style={edgeHeaderStyle}
                            />
                          )}
                          <EditorContent editor={editor} />
                          <PageFootnotes
                            notes={footnotes}
                            skipIds={gapNoteIds}
                            onEdit={(id) => editNote('footnote', id)}
                            onDelete={(id) => deleteNote('footnote', id)}
                          />
                          <PageEndnotes
                            notes={endnotes}
                            top={endnotesAreaTop}
                            onEdit={(id) => editNote('endnote', id)}
                            onDelete={(id) => deleteNote('endnote', id)}
                          />
                          {(multiHf ||
                            (hfViewTouched && effHfView !== 'default') ||
                            shownFooter?.text ||
                            shownFooter?.pageNumber ||
                            shownFooter?.paras?.length ||
                            hfImagesOf('footer')?.length) && (
                            <HeaderFooterArea
                              kind="footer"
                              value={shownFooter ?? { text: '' }}
                              images={hfImagesOf('footer')}
                              readOnly={isProtected || readMode}
                              onCommit={(next) => commitHf('footer', next)}
                              onInsertPicture={() => insertHfPicture(hfSectionClamped, 'footer', footerAreaView)}
                              pageNo={lastPageNo?.text ?? pageInfo.total}
                              pageTotal={pageInfo.total}
                              style={edgeFooterStyle}
                            />
                          )}
                          {(inkAnnotations.length > 0 || inkTool !== 'select') && !readMode && (
                            <InkOverlay
                              tool={isProtected ? 'select' : inkTool}
                              color={
                                inkTool === 'highlighter' ? inkHighlighter.color : inkPen.color
                              }
                              width={
                                inkTool === 'highlighter' ? inkHighlighter.width : inkPen.width
                              }
                              zoom={zoom}
                              annotations={inkAnnotations}
                              onAdd={addInk}
                              onRemove={removeInks}
                            />
                          )}
                        </div>
                      </div>
                    ) : (
                      <div className="start-screen start-booting">{t('appStartOpening')}</div>
                    )}
                  </main>
                  {doc && splitView && (
                    <div className="split-pane">
                      <div className="split-pane-bar">
                        <span>{t('appSplitPaneLabel')}</span>
                        <button
                          className="split-pane-close"
                          title={t('appRemoveSplit')}
                          onClick={() => setSplitView(false)}
                        >
                          ×
                        </button>
                      </div>
                      <div className="split-pane-scroll">
                        <div className={docZoomClass} style={docZoomStyle}>
                          <div className="page-wrap">
                            <div
                              className="doc-page ProseMirror split-doc"
                              dangerouslySetInnerHTML={{ __html: splitHtml }}
                            />
                          </div>
                        </div>
                      </div>
                    </div>
                  )}
                </>
              ) : (
                <main className="editor-workspace-suspended" aria-hidden="true" />
              )}
            </div>
            {readMode && (
              <button className="read-exit" onClick={() => setReadMode(false)}>
                {t('appExitReadMode')}
              </button>
            )}
            {doc && showComments && (
              <CommentsPanel
                comments={comments}
                docNode={editor.state.doc}
                composing={commentComposing}
                onSubmitNew={submitNewComment}
                onReply={replyToComment}
                onResolve={resolveComment}
                onCancelNew={cancelNewComment}
                onDelete={deleteComment}
                onClose={closeCommentsPanel}
              />
            )}
            {doc && compareResult && (
              <ComparePanel
                otherName={compareResult.otherName}
                entries={compareResult.entries}
                onClose={() => setCompareResult(null)}
              />
            )}
          </div>

          <footer className="status-bar">
            <div className="status-left">
              {doc && (
                <>
                  <span className="status-item">
                    {t('appPageOf', { current: pageInfo.current, total: pageInfo.total })}
                  </span>
                  <button
                    className="status-item status-wordcount"
                    title={t('appWordCountTitle')}
                    onClick={openStats}
                  >
                    {t('appWordCountN', { n: wordCount })}
                  </button>
                </>
              )}
              {!doc && t('appReady')}
              {status && <span className="status-msg"> — {status}</span>}
            </div>
            <div className="status-right">
              <button
                className="zoom-btn"
                onClick={() => setZoom((z) => Math.max(50, Math.round(z) - 10))}
              >
                −
              </button>
              <input
                className="zoom-slider"
                type="range"
                min={50}
                max={200}
                step={10}
                value={Math.round(zoom)}
                onChange={(e) => setZoom(Number(e.target.value))}
              />
              <button
                className="zoom-btn"
                onClick={() => setZoom((z) => Math.min(200, Math.round(z) + 10))}
              >
                +
              </button>
              <span className="zoom-value">{Math.round(zoom)}%</span>
            </div>
          </footer>
        </div>
      </div>

      {showLinkModal && <LinkInsertModal editor={editor} onClose={() => setShowLinkModal(false)} />}
      {showEquationModal && editor && (
        <EquationModal editor={editor} onClose={() => setShowEquationModal(false)} />
      )}
      {eqEditTarget && editor && (
        <EquationModal
          editor={editor}
          editTarget={eqEditTarget}
          onClose={() => setEqEditTarget(null)}
        />
      )}

      {doc && ctxMenu && (
        <EditorContextMenu
          editor={editor}
          menu={ctxMenu}
          onClose={() => setCtxMenu(null)}
          onFontDialog={() => setShowFontDialog(true)}
          onParagraphDialog={() => setShowParaDialog(true)}
          onLink={() => setShowLinkModal(true)}
          onNewComment={startNewComment}
          onRestartNumbering={restartNumbering}
          onContinueNumbering={continueNumbering}
          onUpdateFields={updateFields}
        />
      )}
      {doc && showFontDialog && (
        <FontDialog editor={editor} onClose={() => setShowFontDialog(false)} />
      )}
      {doc && showParaDialog && (
        <ParagraphDialog editor={editor} onClose={() => setShowParaDialog(false)} />
      )}

      {doc && notePrompt && (
        <PromptModal
          title={
            notePrompt.id !== undefined
              ? notePrompt.kind === 'footnote'
                ? t('appEditFootnote')
                : t('appEditEndnote')
              : notePrompt.kind === 'footnote'
                ? t('appInsertFootnote')
                : t('appInsertEndnote')
          }
          placeholder={
            notePrompt.kind === 'footnote'
              ? t('appFootnotePlaceholder')
              : t('appEndnotePlaceholder')
          }
          initial={
            notePrompt.id !== undefined
              ? ((notePrompt.kind === 'footnote' ? footnotes : endnotes).find(
                  (n) => n.id === notePrompt.id,
                )?.text ?? '')
              : ''
          }
          multiline
          onSubmit={submitNote}
          onClose={() => setNotePrompt(null)}
        />
      )}

      {doc && showPagePreview && section && (
        <PaginationPreview
          section={section}
          sections={sections}
          sectionStory={(section, kind, variant, refs) => {
            const index = sectionIndices.get(section.lastBlockIndex) ?? 0
            return { value: headerFooterValueAt(index, kind, variant, refs), images: storyImagesAt(index, kind, variant, refs) }
          }}
          delSectBreaks={delSectBreaks}
          colFlow={viewMode === 'print' ? colFlow : null}
          colMode={viewMode === 'print' ? colMode : 'none'}
          hf={{
            header: headerFooterValueAt(sections.length - 1, 'header', 'default'),
            footer: headerFooterValueAt(sections.length - 1, 'footer', 'default'),
            headerFirst: headerFooterValueAt(sections.length - 1, 'header', 'first'),
            footerFirst: headerFooterValueAt(sections.length - 1, 'footer', 'first'),
            headerEven: headerFooterValueAt(sections.length - 1, 'header', 'even'),
            footerEven: headerFooterValueAt(sections.length - 1, 'footer', 'even'),
            titlePg,
            evenOddHf,
            images: {
              header: storyImagesAt(sections.length - 1, 'header', 'default'),
              footer: storyImagesAt(sections.length - 1, 'footer', 'default'),
              headerFirst: storyImagesAt(sections.length - 1, 'header', 'first'),
              footerFirst: storyImagesAt(sections.length - 1, 'footer', 'first'),
              headerEven: storyImagesAt(sections.length - 1, 'header', 'even'),
              footerEven: storyImagesAt(sections.length - 1, 'footer', 'even'),
            },
          }}
          watermark={watermark}
          blockMetaOf={blockMetaOf}
          pageFootnotesOf={pageFootnotesOf}
          endnoteItems={endnoteItems}
          comments={comments}
          anchorBlocks={doc.parsed.blocks}
          clearPageGaps={() => {
            if (editor) setPageGaps(editor.view, [])
          }}
          onExportPdf={() => void exportPdf()}
          onClose={() => setShowPagePreview(false)}
        />
      )}

      {showShortcuts && <ShortcutsDialog onClose={() => setShowShortcuts(false)} />}
      {stats && <WordCountDialog stats={stats} onClose={() => setStats(null)} />}

      {protectModal && (
        <div
          className="modal-backdrop"
          onMouseDown={(e) => e.target === e.currentTarget && setProtectModal(null)}
        >
          <div className="modal">
            <h2>
              {protectModal.mode === 'set' ? t('appRestrictEditing') : t('appUnrestrictEditing')}
            </h2>
            <label className="pgnum-row">
              {protectModal.mode === 'set' ? t('appProtectPwdOptional') : t('appProtectPwdEnter')}
              <input
                type="password"
                autoFocus
                value={protectModal.value}
                onChange={(e) =>
                  setProtectModal({ ...protectModal, value: e.target.value, error: undefined })
                }
                onKeyDown={(e) => {
                  if (e.key === 'Enter') void submitProtectModal()
                }}
              />
            </label>
            {protectModal.error && (
              <p className="pgnum-hint" style={{ color: '#c62828' }}>
                {protectModal.error}
              </p>
            )}
            {protectModal.mode === 'set' && <p className="pgnum-hint">{t('appProtectPwdHint')}</p>}
            <div className="modal-actions">
              <button onClick={() => setProtectModal(null)}>{t('appCancel')}</button>
              <button className="btn-primary" onClick={() => void submitProtectModal()}>
                {t('appOk')}
              </button>
            </div>
          </div>
        </div>
      )}
      {pgNumModal && (
        <div
          className="modal-backdrop"
          onMouseDown={(e) => e.target === e.currentTarget && setPgNumModal(null)}
        >
          <div className="modal">
            <h2>{t('appPageNumFormatTitle')}</h2>
            <label className="pgnum-row">
              {t('appNumberFormat')}
              <select
                value={pgNumModal.fmt}
                onChange={(e) =>
                  isDocxPageNumberFormat(e.target.value) &&
                  setPgNumModal({ ...pgNumModal, fmt: e.target.value })
                }
              >
                <option value="decimal">1, 2, 3, …</option>
                <option value="numberInDash">- 1 -, - 2 -, - 3 -, …</option>
                <option value="lowerLetter">a, b, c, …</option>
                <option value="upperLetter">A, B, C, …</option>
                <option value="lowerRoman">i, ii, iii, …</option>
                <option value="upperRoman">I, II, III, …</option>
                <option value="chineseCounting">一, 二, 三, …</option>
              </select>
            </label>
            <label className="pgnum-row">
              {t('appStartAt')}
              <input
                type="number"
                min={0}
                max={999999}
                placeholder={t('appContinueFromPrev')}
                value={pgNumModal.start}
                onChange={(e) => setPgNumModal({ ...pgNumModal, start: e.target.value })}
              />
            </label>
            <p className="pgnum-hint">
              {t('appPgNumHintBlank')}
              {sections.length > 1
                ? t('appPgNumAppliesTo', { n: Math.min(activeSection, sections.length - 1) + 1 })
                : ''}
            </p>
            <div className="modal-actions">
              <button onClick={() => setPgNumModal(null)}>{t('appCancel')}</button>
              <button className="btn-primary" onClick={applyPgNumFormat}>
                {t('appOk')}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  )
}
