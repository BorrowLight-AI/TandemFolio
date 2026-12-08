// Modified by TandemFolio contributors: map Markdown footnotes through the native Word note writer.
import type { JSONContent } from '@tiptap/core'
import {
  BLANK_BULLET_NUM_ID,
  TABLE_HEADER_FILL,
  buildBlankDocx,
  latexToOmml,
  mathParagraphXml,
  parseDocx,
  saveDocx,
} from '@genoffice/docx-engine'
import type {
  GeneratedBlock,
  NewImage,
  NoteInfo,
  ParaFormat,
  Run,
  SaveBlock,
  SaveNote,
  SaveOptions,
  TableCell,
  TableModel,
  TableParagraph,
} from '@genoffice/docx-engine'

/** Resolve an authored image src to embeddable bytes; null → fall back to alt text */
export type ImageLoader = (src: string) => Promise<NewImage | null>

/** widest image that fits the A4 text column */
export const DOCX_MAX_IMAGE_PX = 620
export const DOCX_MAX_IMAGE_BYTES = 20_971_520

export interface DocxMapping {
  blocks: SaveBlock[]
  options: SaveOptions
}

type DocxImageMime = NewImage['mime']

function bytesToBase64(bytes: Uint8Array): string {
  let binary = ''
  for (let offset = 0; offset < bytes.length; offset += 0x8000) {
    binary += String.fromCharCode(...bytes.subarray(offset, offset + 0x8000))
  }
  return btoa(binary)
}

function base64ToBytes(base64: string): Uint8Array | null {
  try {
    const binary = atob(base64)
    if (binary.length > DOCX_MAX_IMAGE_BYTES) return null
    return Uint8Array.from(binary, (character) => character.charCodeAt(0))
  } catch {
    return null
  }
}

function matchesImageMime(bytes: Uint8Array, mime: DocxImageMime): boolean {
  if (mime === 'image/png') {
    return (
      bytes.length >= 24 &&
      bytes[0] === 0x89 &&
      bytes[1] === 0x50 &&
      bytes[2] === 0x4e &&
      bytes[3] === 0x47 &&
      bytes[4] === 0x0d &&
      bytes[5] === 0x0a &&
      bytes[6] === 0x1a &&
      bytes[7] === 0x0a
    )
  }
  if (mime === 'image/gif') {
    const signature = String.fromCharCode(...bytes.subarray(0, 6))
    return bytes.length >= 10 && (signature === 'GIF87a' || signature === 'GIF89a')
  }
  return bytes.length >= 4 && bytes[0] === 0xff && bytes[1] === 0xd8
}

function imageDimensions(
  bytes: Uint8Array,
  mime: DocxImageMime,
): { width: number; height: number } | null {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  if (mime === 'image/png') {
    return { width: view.getUint32(16), height: view.getUint32(20) }
  }
  if (mime === 'image/gif') {
    return { width: view.getUint16(6, true), height: view.getUint16(8, true) }
  }
  let offset = 2
  const startOfFrame = new Set([
    0xc0, 0xc1, 0xc2, 0xc3, 0xc5, 0xc6, 0xc7, 0xc9, 0xca, 0xcb, 0xcd, 0xce, 0xcf,
  ])
  while (offset + 8 < bytes.length) {
    while (offset < bytes.length && bytes[offset] !== 0xff) offset += 1
    while (offset < bytes.length && bytes[offset] === 0xff) offset += 1
    if (offset >= bytes.length) break
    const marker = bytes[offset++]!
    if (marker === 0xd8 || marker === 0xd9) continue
    if (offset + 2 > bytes.length) break
    const length = view.getUint16(offset)
    if (length < 2 || offset + length > bytes.length) break
    if (startOfFrame.has(marker) && length >= 7) {
      return { width: view.getUint16(offset + 5), height: view.getUint16(offset + 3) }
    }
    offset += length
  }
  return null
}

async function boundedResponseBytes(response: Response): Promise<Uint8Array | null> {
  if (!response.ok) return null
  const declaredLength = Number(response.headers.get('content-length') ?? '0')
  if (declaredLength > DOCX_MAX_IMAGE_BYTES) return null
  const bytes = new Uint8Array(await response.arrayBuffer())
  return bytes.length <= DOCX_MAX_IMAGE_BYTES ? bytes : null
}

/** Resolve browser-safe Markdown image URLs into bounded DOCX image payloads. */
export async function loadMarkdownImageForDocx(src: string): Promise<NewImage | null> {
  let mime: DocxImageMime
  let bytes: Uint8Array | null
  const data = /^data:(image\/(?:png|jpeg|gif));base64,([a-z0-9+/=\s]+)$/i.exec(src)
  if (data) {
    mime = data[1]!.toLowerCase() as DocxImageMime
    bytes = base64ToBytes(data[2]!.replace(/\s/g, ''))
  } else {
    if (/^md-asset:/i.test(src) || src.length > 4096) return null
    const response = await fetch(src)
    const contentType = response.headers.get('content-type')?.split(';', 1)[0]?.toLowerCase()
    if (!contentType || !['image/png', 'image/jpeg', 'image/gif'].includes(contentType)) return null
    mime = contentType as DocxImageMime
    bytes = await boundedResponseBytes(response)
  }
  if (!bytes || !matchesImageMime(bytes, mime)) return null
  const natural = imageDimensions(bytes, mime)
  if (!natural || natural.width < 1 || natural.height < 1) return null
  const scale = Math.min(1, DOCX_MAX_IMAGE_PX / natural.width)
  return {
    base64: bytesToBase64(bytes),
    mime,
    widthPx: Math.max(1, Math.round(natural.width * scale)),
    heightPx: Math.max(1, Math.round(natural.height * scale)),
  }
}

const MAX_LIST_LEVEL = 4
const INDENT_STEP = 360
/** decimal abstractNum of the blank template (numbering.xml: 0 = bullet, 1 = decimal) */
const DECIMAL_ABSTRACT_NUM_ID = '1'
const CODE_FONT = 'Consolas'
const CODE_FILL = 'F2F3F5'

// ── inline content → Run[] ──

function runsFromInline(content: JSONContent[] | undefined, ctx?: WalkContext): Run[] {
  const runs: Run[] = []
  for (const child of content ?? []) {
    if (child.type === 'hardBreak') {
      runs.push({ text: '\n' })
      continue
    }
    if (child.type === 'inlineMath') {
      const latex = String(child.attrs?.latex ?? '')
      if (latex) {
        const text = `$${latex}$`
        try {
          runs.push({ text, math: { omml: '<m:oMath>' + latexToOmml(latex) + '</m:oMath>' } })
        } catch {
          runs.push({ text, font: CODE_FONT })
        }
      }
      continue
    }
    if (child.type === 'footnoteReference') {
      const label = String(child.attrs?.label ?? '')
      const note = ctx?.noteBodies.get(label)
      if (note?.id) {
        runs.push({
          text: note.id,
          instrField: `NOTEREF _RefTFNote${note.id} \\h`,
          vertAlign: 'superscript',
        })
      } else if (ctx && note) {
        const id = String(ctx.footnotes.length + 1)
        note.id = id
        ctx.footnotes.push({ ...note.body, id })
        const bookmark = note.repeated ? { id, name: `_RefTFNote${id}` } : undefined
        runs.push({ text: id, noteRef: { kind: 'footnote', id, bookmark } })
      } else {
        runs.push({ text: `[^${label}]` })
      }
      continue
    }
    if (child.type === 'image') {
      runs.push(altTextRun(child))
      continue
    }
    if (child.type !== 'text' || !child.text) continue
    const run: Run = { text: child.text }
    for (const mark of child.marks ?? []) {
      if (mark.type === 'bold') run.bold = true
      else if (mark.type === 'italic') run.italic = true
      else if (mark.type === 'strike') run.strike = true
      else if (mark.type === 'highlight') run.highlight = 'yellow'
      else if (mark.type === 'code') {
        run.font = CODE_FONT
        run.fontAscii = CODE_FONT
      } else if (mark.type === 'link' && typeof mark.attrs?.href === 'string') {
        run.link = { href: mark.attrs.href }
      }
    }
    runs.push(run)
  }
  return runs
}

function plainText(node: JSONContent): string {
  if (node.type === 'text') return node.text ?? ''
  return (node.content ?? []).map(plainText).join('')
}

// ── mapping walker ──

interface WalkContext {
  blocks: NonNullable<SaveNote['blocks']>
  footnotes: SaveNote[]
  noteBodies: Map<string, { body: Omit<NoteInfo, 'id'>; children?: JSONContent[]; repeated?: boolean; id?: string }>
  numbering: Required<NonNullable<SaveOptions['numbering']>>
  loadImage: ImageLoader
  pendingImages: Array<{ index: number; src: string; alt: string }>
}

function mergeFormat(base: ParaFormat | undefined, extra: ParaFormat): ParaFormat {
  return { ...base, ...extra, indentLeft: (base?.indentLeft ?? 0) + (extra.indentLeft ?? 0) }
}

function pushParagraph(ctx: WalkContext, block: GeneratedBlock): void {
  ctx.blocks.push({ kind: 'generated', block })
}

function altTextRun(image: JSONContent): Run {
  const alt = String(image.attrs?.alt ?? '') || String(image.attrs?.src ?? '')
  return { text: `[${alt}]`, italic: true, color: '888888' }
}

/**
 * Runs cannot carry pictures: each inline image becomes a picture block of its
 * own (a placeholder until the async load), the text around it its own block.
 */
function pushTextblock(
  ctx: WalkContext,
  content: JSONContent[] | undefined,
  block: (runs: Run[]) => GeneratedBlock,
): void {
  if (!content?.some((child) => child.type === 'image')) {
    pushParagraph(ctx, block(runsFromInline(content, ctx)))
    return
  }
  let segment: JSONContent[] = []
  const flush = () => {
    if (segment.some((child) => child.type !== 'text' || child.text?.trim())) {
      pushParagraph(ctx, block(runsFromInline(segment, ctx)))
    }
    segment = []
  }
  for (const child of content) {
    if (child.type !== 'image') {
      segment.push(child)
      continue
    }
    flush()
    ctx.pendingImages.push({
      index: ctx.blocks.length,
      src: String(child.attrs?.src ?? ''),
      alt: String(child.attrs?.alt ?? ''),
    })
    ctx.blocks.push({ kind: 'generated', block: { type: 'paragraph', runs: [] } })
  }
  flush()
}

function walkList(
  ctx: WalkContext,
  node: JSONContent,
  kind: 'bullet' | 'ordered',
  ilvl: number,
  numId: string,
  base?: ParaFormat,
): void {
  for (const item of node.content ?? []) {
    if (item.type !== 'listItem' && item.type !== 'taskItem') continue
    let firstPara = true
    for (const child of item.content ?? []) {
      if (child.type === 'paragraph') {
        const runs = runsFromInline(child.content, ctx)
        if (item.type === 'taskItem') {
          runs.unshift({ text: item.attrs?.checked ? '☑ ' : '☐ ' })
        }
        if (firstPara && item.type !== 'taskItem') {
          pushParagraph(ctx, {
            type: 'listItem',
            list: { kind, numId, ilvl: Math.min(ilvl, MAX_LIST_LEVEL) },
            runs,
            format: base,
          })
        } else {
          // task items and continuation paragraphs indent under the marker
          pushParagraph(ctx, {
            type: 'paragraph',
            runs,
            format: mergeFormat(base, { indentLeft: INDENT_STEP * (ilvl + 1) }),
          })
        }
        firstPara = false
      } else if (child.type === 'bulletList' || child.type === 'taskList') {
        walkList(ctx, child, 'bullet', ilvl + 1, BLANK_BULLET_NUM_ID, base)
      } else if (child.type === 'orderedList') {
        walkList(ctx, child, 'ordered', ilvl + 1, allocOrderedNumId(ctx, child, ilvl + 1), base)
      } else {
        walkBlock(ctx, child, mergeFormat(base, { indentLeft: INDENT_STEP * (ilvl + 1) }))
      }
    }
  }
}

function allocOrderedNumId(ctx: WalkContext, node: JSONContent, level: number): string {
  const numId = String(100 + ctx.numbering.newDefs.length + ctx.numbering.restartNums.length)
  const start = Number(node.attrs?.start ?? 1)
  if (Number.isSafeInteger(start) && start >= 0 && start !== 1) {
    // Writer reads the abstract level's start in note stories. Keep the start there for both readers.
    const levels = Array.from({ length: MAX_LIST_LEVEL + 1 }, (_, i) => ({
      numFmt: 'decimal',
      lvlText: '%' + (i + 1) + '.',
      indentLeft: 720 * (i + 1),
      start: i === Math.min(level, MAX_LIST_LEVEL) ? start : 1,
    }))
    ctx.numbering.newDefs.push({ numId, kind: 'ordered', levels })
  } else {
    ctx.numbering.restartNums.push({
      numId,
      abstractNumId: DECIMAL_ABSTRACT_NUM_ID,
      startOverrides: { 0: 1, 1: 1, 2: 1, 3: 1, 4: 1 },
    })
  }
  return numId
}

function tableParagraphs(cell: JSONContent, ctx: WalkContext): TableParagraph[] {
  const paras: TableParagraph[] = []
  for (const child of cell.content ?? []) {
    if (child.type === 'paragraph') paras.push({ runs: runsFromInline(child.content, ctx) })
  }
  return paras.length > 0 ? paras : [{ runs: [] }]
}

function mapTable(node: JSONContent, ctx: WalkContext): TableModel {
  const rows: TableCell[][] = []
  for (const row of node.content ?? []) {
    if (row.type !== 'tableRow') continue
    const cells: TableCell[] = []
    for (const cell of row.content ?? []) {
      if (cell.type !== 'tableCell' && cell.type !== 'tableHeader') continue
      const isHeader = cell.type === 'tableHeader'
      const rich = tableParagraphs(cell, ctx)
      cells.push({
        paras: rich.map((p) => p.runs.map((r) => r.text).join('')),
        richParas: rich,
        ...(Number(cell.attrs?.colspan) > 1 ? { colSpan: Number(cell.attrs?.colspan) } : {}),
        ...(isHeader ? { bold: true, fill: TABLE_HEADER_FILL } : {}),
      })
    }
    if (cells.length > 0) rows.push(cells)
  }
  return { rows }
}

function walkBlock(ctx: WalkContext, node: JSONContent, base?: ParaFormat): void {
  switch (node.type) {
    case 'footnoteDefinition': {
      const label = String(node.attrs?.label ?? '')
      if (ctx.noteBodies.has(label)) break
      const children = node.content ?? []
      const indent = mergeFormat(base, { indentLeft: INDENT_STEP })
      const prefix = { type: 'text', text: `[^${label}]: ` }
      if (children[0]?.type === 'paragraph') {
        walkBlock(
          ctx,
          { ...children[0], content: [prefix, ...(children[0].content ?? [])] },
          indent,
        )
        for (const child of children.slice(1)) walkBlock(ctx, child, indent)
      } else {
        pushParagraph(ctx, { type: 'paragraph', runs: [{ text: prefix.text }], format: indent })
        for (const child of children) walkBlock(ctx, child, indent)
      }
      break
    }
    case 'paragraph':
      pushTextblock(ctx, node.content, (runs) => ({ type: 'paragraph', runs, format: base }))
      break
    case 'heading': {
      const level = Math.min(Math.max(Number(node.attrs?.level) || 1, 1), 6) as number
      pushTextblock(ctx, node.content, (runs) => ({ type: 'heading', level, runs, format: base }))
      break
    }
    case 'bulletList':
      walkList(ctx, node, 'bullet', 0, BLANK_BULLET_NUM_ID, base)
      break
    case 'orderedList':
      walkList(ctx, node, 'ordered', 0, allocOrderedNumId(ctx, node, 0), base)
      break
    case 'taskList':
      walkList(ctx, node, 'bullet', 0, BLANK_BULLET_NUM_ID, base)
      break
    case 'blockquote':
      for (const child of node.content ?? []) {
        walkBlock(ctx, child, mergeFormat(base, { indentLeft: INDENT_STEP, borders: 'l' }))
      }
      break
    case 'codeBlock':
      pushParagraph(ctx, {
        type: 'paragraph',
        runs: [{ text: plainText(node), font: CODE_FONT, sizeHalfPoints: 19 }],
        format: mergeFormat(base, { shadingFill: CODE_FILL }),
      })
      break
    case 'horizontalRule':
      pushParagraph(ctx, {
        type: 'paragraph',
        runs: [],
        format: mergeFormat(base, { borders: 'b' }),
      })
      break
    case 'image': {
      const src = String(node.attrs?.src ?? '')
      const alt = String(node.attrs?.alt ?? '')
      // placeholder now, replaced by the loaded image (or alt text) after the async pass
      ctx.pendingImages.push({ index: ctx.blocks.length, src, alt })
      ctx.blocks.push({ kind: 'generated', block: { type: 'paragraph', runs: [] } })
      break
    }
    case 'table':
      ctx.blocks.push({ kind: 'table', table: mapTable(node, ctx) })
      break
    case 'blockMath': {
      const latex = String(node.attrs?.latex ?? '')
      try {
        ctx.blocks.push({ kind: 'xml', xml: mathParagraphXml(latexToOmml(latex)) })
      } catch {
        pushParagraph(ctx, {
          type: 'paragraph',
          runs: [{ text: `$$${latex}$$`, font: CODE_FONT }],
          format: base,
        })
      }
      break
    }
    default: {
      // unknown block: keep its text so nothing silently disappears
      const text = plainText(node)
      if (text.trim()) pushParagraph(ctx, { type: 'paragraph', runs: [{ text }], format: base })
    }
  }
}

/** Resolve forward references without changing labels or the Markdown document. */
function collectNoteBodies(doc: JSONContent): WalkContext['noteBodies'] {
  const bodies: WalkContext['noteBodies'] = new Map()
  const definitions = new Set<string>()
  const referenceCounts = new Map<string, number>()
  function visit(node: JSONContent): void {
    const label = String(node.attrs?.label ?? '')
    if (node.type === 'footnoteReference')
      referenceCounts.set(label, (referenceCounts.get(label) ?? 0) + 1)
    if (node.type === 'footnoteDefinition') {
      const paragraphs = node.content ?? []
      if (definitions.has(label)) bodies.delete(label)
      else if (
        paragraphs.every(
          (p) =>
            p.type === 'paragraph' &&
            (p.content ?? []).every(
              (inline) =>
                inline.type === 'text' &&
                (inline.marks ?? []).every((mark) =>
                  ['bold', 'italic', 'strike', 'code'].includes(mark.type) ||
                  (mark.type === 'link' && typeof mark.attrs?.href === 'string' && !!mark.attrs.href),
                ),
            ),
        )
      ) {
        const richParas = paragraphs.map((p) => runsFromInline(p.content))
        const text = richParas.map((runs) => runs.map((r) => r.text).join('')).join('\n')
        bodies.set(label, { body: { text, richParas } })
      } else {
        bodies.set(label, { body: { text: paragraphs.map(plainText).join('\n') }, children: paragraphs })
      }
      definitions.add(label)
      return
    }
    node.content?.forEach(visit)
  }
  visit(doc)
  for (const [label, note] of bodies) {
    const count = referenceCounts.get(label) ?? 0
    if (count === 0) bodies.delete(label)
    else note.repeated = count > 1
  }
  return bodies
}

async function resolveImages(ctx: WalkContext): Promise<void> {
  for (const pending of ctx.pendingImages) {
    const image = await ctx.loadImage(pending.src).catch(() => null)
    if (image) {
      ctx.blocks[pending.index] = { kind: 'image', image }
    } else {
      ctx.blocks[pending.index] = {
        kind: 'generated',
        block: {
          type: 'paragraph',
          runs: [{ text: `[${pending.alt || pending.src}]`, italic: true, color: '888888' }],
        },
      }
    }
  }
}

/** Map a ProseMirror document to docx-engine SaveBlocks (pure except image loading) */
export async function mapDocToSaveBlocks(doc: JSONContent, loadImage: ImageLoader): Promise<DocxMapping> {
  const ctx: WalkContext = {
    blocks: [], footnotes: [], noteBodies: collectNoteBodies(doc),
    numbering: { newDefs: [], restartNums: [] }, loadImage, pendingImages: [],
  }
  for (const node of doc.content ?? []) walkBlock(ctx, node)
  await resolveImages(ctx)
  for (const note of ctx.noteBodies.values()) {
    if (!note.id || !note.children) continue
    // A nested Markdown reference stays literal. Word notes cannot own another note.
    const story: WalkContext = { ...ctx, blocks: [], pendingImages: [], noteBodies: new Map() }
    for (const child of note.children) walkBlock(story, child)
    await resolveImages(story)
    ctx.footnotes[Number(note.id) - 1]!.blocks = story.blocks
  }

  const options: SaveOptions = {}
  if (ctx.numbering.newDefs.length || ctx.numbering.restartNums.length) options.numbering = ctx.numbering
  if (ctx.footnotes.length) options.footnotes = ctx.footnotes
  return { blocks: ctx.blocks, options }
}

/** md document (PM JSON) → brand-new .docx bytes, fully local */
export async function exportDocxBytes(
  doc: JSONContent,
  loadImage: ImageLoader,
): Promise<Uint8Array> {
  const mapping = await mapDocToSaveBlocks(doc, loadImage)
  const parsed = await parseDocx(await buildBlankDocx())
  return saveDocx(parsed, mapping.blocks, mapping.options)
}
