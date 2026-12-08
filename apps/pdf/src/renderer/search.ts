// Modified by TandemFolio contributors for mounted PDF search options.
import type { PDFDocumentProxy } from 'pdfjs-dist'

/** One hit: original page + PDF user-space rects (multiple when spanning several text items) */
export interface SearchMatch {
  pageIndex: number
  rects: [number, number, number, number][]
}

interface IndexedItem {
  start: number
  end: number
  x: number
  y: number
  w: number
  h: number
  /** Rotated run (tilted baseline) — excluded from block grouping */
  rot?: boolean
  /** pdf.js font id (e.g. 'g_d0_f7'); resolves to the run's font for edit previews */
  font?: string
}

export interface PageEntry {
  /** Original text and its cached case-insensitive search representation. */
  text: string
  lower: string
  items: IndexedItem[]
}

export type SearchIndex = PageEntry[]

const MAX_MATCHES = 1000

interface RawTextItem {
  str?: string
  transform?: number[]
  width?: number
  height?: number
  hasEOL?: boolean
  fontName?: string
}

/** Concatenate text per page + record each item's char range and PDF-space box (built once, cached per doc by caller) */
export async function buildSearchIndex(doc: PDFDocumentProxy): Promise<SearchIndex> {
  const entries: PageEntry[] = []
  for (let n = 1; n <= doc.numPages; n++) {
    let rawItems: RawTextItem[]
    try {
      const page = await doc.getPage(n)
      rawItems = (await page.getTextContent()).items as RawTextItem[]
    } catch {
      // Keep the original index so later search hits still select the correct page.
      entries.push({ text: '', lower: '', items: [] })
      continue
    }
    let text = ''
    const items: IndexedItem[] = []
    for (const it of rawItems) {
      if (typeof it.str !== 'string') continue
      if (it.str.length > 0) {
        // Geometry is optional; without a transform the item still contributes its
        // characters, or it is unfindable while its hasEOL newline still lands.
        if (it.transform) {
          const h = it.height || Math.hypot(it.transform[2] ?? 0, it.transform[3] ?? 0)
          // Rotation tilts the baseline (b ≠ 0). A non-zero c alone is horizontal
          // shear — synthetic italics — which stays horizontally set and must keep
          // participating in block grouping.
          const rot = Math.abs(it.transform[1] ?? 0) > h * 1e-3
          items.push({
            start: text.length,
            end: text.length + it.str.length,
            x: it.transform[4] ?? 0,
            y: it.transform[5] ?? 0,
            w: it.width ?? 0,
            h,
            ...(rot ? { rot: true } : {}),
            ...(typeof it.fontName === 'string' ? { font: it.fontName } : {}),
          })
        }
        text += it.str
      }
      if (it.hasEOL) text += '\n'
    }
    entries.push({ text, lower: text.toLowerCase(), items })
  }
  return entries
}

interface SearchOptions {
  matchCase?: boolean
  wholeWord?: boolean
}

/** Lowercasing can expand one source character, e.g. İ becomes i plus a combining dot. */
function lowercaseSourceRanges(text: string): [number, number][] {
  const ranges: [number, number][] = []
  let offset = 0
  for (const character of text) {
    const end = offset + character.length
    for (let unit = 0; unit < character.toLowerCase().length; unit++) ranges.push([offset, end])
    offset = end
  }
  return ranges
}

/** Literal full-text search; interpolate glyph boxes from PDF text item ranges. */
export function searchInIndex(
  index: SearchIndex,
  query: string,
  options: SearchOptions = {},
): SearchMatch[] {
  const q = options.matchCase ? query : query.toLowerCase()
  if (!q) return []
  const literal = q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  // Include combining marks and supplementary-plane letters in word boundaries.
  const word = '[\\p{L}\\p{M}\\p{N}_]'
  const pattern = new RegExp(
    options.wholeWord ? `(?<!${word})${literal}(?!${word})` : literal,
    'gu',
  )
  const matches: SearchMatch[] = []
  for (let pageIndex = 0; pageIndex < index.length; pageIndex++) {
    const { text, lower, items } = index[pageIndex]!
    const haystack = options.matchCase ? text : lower
    const ranges = haystack.length === text.length ? undefined : lowercaseSourceRanges(text)
    for (const occurrence of haystack.matchAll(pattern)) {
      const start = occurrence.index!
      const end = start + q.length
      const s = ranges?.[start]?.[0] ?? start
      const e = ranges?.[end - 1]?.[1] ?? end
      const rects: [number, number, number, number][] = []
      for (const it of items) {
        if (it.end <= s || it.start >= e) continue
        const len = it.end - it.start
        const lo = (Math.max(s, it.start) - it.start) / len
        const hi = (Math.min(e, it.end) - it.start) / len
        const x1 = it.x + it.w * lo
        const x2 = it.x + it.w * hi
        if (x2 - x1 < 0.01) continue
        rects.push([x1, it.y, x2, it.y + it.h])
      }
      if (rects.length > 0) matches.push({ pageIndex, rects })
      if (matches.length >= MAX_MATCHES) return matches
    }
  }
  return matches
}
