/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
/**
 * Review → Compare: paragraph-level diff of two documents (pure, unit-testable).
 * Word builds a merged revision document; this lightweight version reports
 * per-paragraph additions / removals / edits for a side panel.
 */
import {
  compareDocuments,
  comparisonBlockText,
  comparisonNotes,
  comparisonParagraphPairs,
  comparisonTextMoves,
  PAGE_MARK,
  TOTAL_PAGES_MARK,
  sectionStoryPairs,
  parseDocx,
  readSections,
  type Block,
  type CompareOptions,
  type HeaderFooterSlot,
  type HfPartInfo,
  type ParsedDocFull,
  type Run,
} from '@genoffice/docx-engine'

export type DocumentComparisonOptions = Pick<CompareOptions, 'granularity' | 'ignore' | 'compareNotes' | 'compareComments' | 'compareTextBoxes' | 'compareFields' | 'detectMoves'>

export interface CompareEntry {
  story?: Omit<HeaderFooterSlot, 'part'>
  reference?: 'ins' | 'del'
  pictures?: { left?: string; right?: string }
  note?: { kind: 'footnote' | 'endnote'; number: number }
  move?: { from: number; to: number }
  kind: 'same' | 'removed' | 'added' | 'changed' | 'moved'
  /** paragraph text in the current document */
  left?: string
  /** paragraph text in the compared document */
  right?: string
}

/** Read all of each visible table so the comparison panel agrees with the redline. */
export function blockTexts(blocks: readonly Block[], numbers?: ReadonlyMap<string, number>, options?: DocumentComparisonOptions): string[] {
  return blocks.filter((block) => !block.hidden).map(block => comparisonBlockText(block, numbers, options))
}

/** LCS-based paragraph diff; a removal directly followed by an addition merges into 'changed' */
export function compareParagraphs(left: string[], right: string[], options: DocumentComparisonOptions = {},
  moves: ReturnType<typeof comparisonTextMoves> = []): CompareEntry[] {
  const sources = new Set(moves.filter(m => m.entire).map(m => m.from))
  const targets = new Map(moves.filter(m => m.entire).map(m => [m.to, m]))
  const raw: CompareEntry[] = []
  let i = 0, j = 0
  for (const [l, r] of [...comparisonParagraphPairs(left, right, options), [left.length, right.length] as const]) {
    while (i < l || j < r) {
      if (i < l && sources.has(i)) { i++; continue }
      const move = j < r ? targets.get(j) : undefined
      if (move) { raw.push({ kind: 'moved', right: move.text, move }); j++ }
      else if (i < l && j < r) raw.push({ kind: 'changed', left: left[i++], right: right[j++] })
      else if (i < l) raw.push({ kind: 'removed', left: left[i++] })
      else raw.push({ kind: 'added', right: right[j++] })
    }
    if (i < left.length) raw.push({ kind: 'same', left: left[i++], right: right[j++] })
  }
  for (const move of moves) {
    if (!move.entire) raw.push({ kind: 'moved', right: move.text, move })
  }
  return raw
}

export interface CompareSummary {
  added: number
  removed: number
  changed: number
}

export type CompareDocxBytesResult =
  | {
      readonly ok: true
      readonly otherName: string
      readonly entries: CompareEntry[]
      readonly added: number
      readonly removed: number
      readonly changed: number
      readonly moved: number
      readonly identical: boolean
    }
  | {
      readonly ok: false
      readonly error: 'invalid_arguments' | 'execution_failed'
      readonly message: string
    }

/** Parse one bounded staged DOCX and derive deterministic renderer panel state. */
export async function compareDocxBytes(
  current: ParsedDocFull | readonly Block[],
  input: { readonly name: string; readonly data: ArrayBuffer },
  options: DocumentComparisonOptions = {},
): Promise<CompareDocxBytesResult> {
  if (
    typeof input?.name !== 'string' ||
    Array.from(input.name).length < 1 ||
    Array.from(input.name).length > 255 ||
    !input.name.toLowerCase().endsWith('.docx') ||
    !(input.data instanceof ArrayBuffer) ||
    input.data.byteLength < 1 ||
    input.data.byteLength > 100 * 1024 * 1024
  ) {
    return {
      ok: false,
      error: 'invalid_arguments',
      message: 'DOCX comparison requires one bounded staged .docx file.',
    }
  }
  try {
    const parsed = await parseDocx(new Uint8Array(input.data))
    const aNotes = 'blocks' in current ? comparisonNotes(current) : undefined
    const bNotes = comparisonNotes(parsed)
    const leftBlocks = ('blocks' in current ? current.blocks : current).filter(b => !b.hidden)
    const rightBlocks = parsed.blocks.filter(b => !b.hidden)
    const leftText = blockTexts(leftBlocks, aNotes?.numbers, options), rightText = blockTexts(rightBlocks, bNotes.numbers, options)
    const objects = (blocks: Block[]) => new Set(blocks.flatMap((b, i) =>
      !b.runs || b.runs.some(r => r.image || r.math || r.noteRef || r.ruby) ? [i] : []))
    const moves = options.detectMoves === false || (leftText.length === rightText.length && leftText.every((s,i) => s === rightText[i]))
      ? [] : comparisonTextMoves(leftText, rightText, options, objects(leftBlocks), objects(rightBlocks))
    const entries = compareParagraphs(leftText, rightText, options, moves)
    if ('blocks' in current) {
      if (options.compareComments !== false) {
        const comments = (doc: ParsedDocFull) => doc.comments.map(c => c.author ? c.author + ' — ' + c.text : c.text)
        entries.push(...compareParagraphs(comments(current), comments(parsed), options).filter(entry => entry.kind !== 'same'))
      }
      const pairs = sectionStoryPairs(readSections(current), current.hfParts, readSections(parsed), parsed.hfParts)
      const seen = new Set<string>()
      const runText = (runs: Run[]) => runs.map(run => run.text).join('')
      const texts = (part?: HfPartInfo) =>
        part?.paras.map((p) =>
          (p.cells ? p.cells.map(cell => cell.paras.map(runText).join('\n')).join('\t') : runText(p.runs))
            .replaceAll(PAGE_MARK, '{ PAGE }')
            .replaceAll(TOTAL_PAGES_MARK, '{ NUMPAGES }'),
        ) ?? []
      for (const { before, after, beforeId, afterId, sectionIndex, kind, variant } of pairs) {
        const story = { sectionIndex, kind, variant }
        if (Boolean(beforeId) !== Boolean(afterId))
          entries.push({ kind: 'changed', reference: afterId ? 'ins' : 'del', story })
        const pair = JSON.stringify([before?.source?.path, after?.source?.path])
        if (seen.has(pair)) continue
        seen.add(pair)
        for (const entry of compareParagraphs(texts(before), texts(after), options)) {
          entries.push({ ...entry, story })
        }
        const oldImages = before?.images ?? [],
          newImages = after?.images ?? []
        for (let i = 0; i < Math.max(oldImages.length, newImages.length); i++) {
          const old = oldImages[i],
            next = newImages[i]
          if (
            old?.dataUrl === next?.dataUrl &&
            old?.widthPx === next?.widthPx &&
            old?.heightPx === next?.heightPx &&
            JSON.stringify(old?.crop) === JSON.stringify(next?.crop)
          )
            continue
          entries.push({
            kind: old && next ? 'changed' : old ? 'removed' : 'added',
            pictures: { left: old?.dataUrl, right: next?.dataUrl },
            story,
          })
        }
      }
      if (options.compareNotes !== false && aNotes) {
        for (const kind of ['footnote', 'endnote'] as const) {
          const before = aNotes[kind], after = bNotes[kind]
          for (let i = 0; i < Math.max(before.length, after.length); i++) {
            for (const entry of compareParagraphs(before[i]?.text.split('\n') ?? [], after[i]?.text.split('\n') ?? [], options)) {
              entries.push({ ...entry, note: { kind, number: i + 1 } })
            }
          }
        }
      }
    }
    const counts = summarize(entries)
    return {
      ok: true,
      otherName: input.name,
      entries,
      ...counts,
      moved: moves.length,
      identical: counts.added + counts.removed + counts.changed + moves.length === 0,
    }
  } catch (error) {
    return {
      ok: false,
      error: 'execution_failed',
      message: `The staged DOCX comparison failed: ${
        error instanceof Error ? error.message : String(error)
      }`,
    }
  }
}

export function summarize(entries: CompareEntry[]): CompareSummary {
  return {
    added: entries.filter((e) => e.kind === 'added').length,
    removed: entries.filter((e) => e.kind === 'removed').length,
    changed: entries.filter((e) => e.kind === 'changed').length,
  }
}

export interface RedlineExportResult {
  redlinePath: string
  summary: Awaited<ReturnType<typeof compareDocuments>>['summary']
}

export async function exportRedlineCopy(original: Uint8Array, revised: ArrayBuffer, originalName: string, options?: DocumentComparisonOptions): Promise<RedlineExportResult> {
  if (revised.byteLength > 100 * 1024 * 1024) throw new Error('Comparison input exceeds 100 MiB.')
  const result = await compareDocuments(await parseDocx(original), await parseDocx(new Uint8Array(revised)), options)
  const name = originalName.replace(/\.docx$/i, '').slice(0, 100) + '-redline.docx'
  const saved = await window.desktop.exportDocxCopy(name, result.bytes.slice().buffer as ArrayBuffer)
  if (!saved.ok || !saved.path) throw new Error(saved.error ?? 'Comparison copy was not saved.')
  return { redlinePath: saved.path, summary: result.summary }
}
