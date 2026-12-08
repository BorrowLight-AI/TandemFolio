// Modified by TandemFolio contributors for the mounted DOCX comparison export.
/**
 * Compare two documents the way Word's Review > Compare does: the revised
 * document's content with the differences marked as tracked insertions and
 * deletions, so the result can be accepted or rejected like any other redline.
 *
 * The revision marks are the ones the rest of the suite already writes. A run
 * carries `ins` / `del` (see Run in types.ts) and the generator wraps
 * consecutive runs of the same revision in w:ins / w:del (see generate.ts);
 * a whole paragraph also carries a revision on its paragraph mark, so Word
 * can accept or reject the paragraph boundary along with its content.
 *
 * New formatting changes use run replacements. A run whose
 * formatting changed is reported as a deletion of the old run plus an
 * insertion of the new one, which is honest but more verbose than Word.
 */
import { inlineRunsXml, splitXmlChildren, xmlChildSlices, xmlSegments } from './generate'
import { hfContentFromXml, imagePartMime } from './parse'
import { resolveTargetPath } from './resource-cleanup'
import { decodeEntities } from './parse-xml-text'
import { parseRels, resolveMainDocumentPath } from './parse-package'
import { loadDocxZip } from './zip-load'
import { escapeXmlAttr, storyRevisionText } from './xml-utils'
import { sectionStoryPairs, storyBlocks, storyRunGroups, type HeaderFooterSlot } from './header-footer-review'
import { comparisonNotes, mapNoteEntries, mapNoteReferences, noteEntriesOf, NOTE_PART_PATH, type NoteKind } from './notes'
import { readSections } from './section'
import { currentSection, markSectionStory, withoutSectionReferences } from './section-reference-review'
import { saveDocx, markParagraphRevision, type ParsedDocFull, type SaveBlock, type SaveOptions } from './patch'
import type { Block, GeneratedBlock, HfPartInfo, NewImage, RevisionInfo, Run, TableModel } from './types'

/** at what granularity a changed paragraph is diffed */
export type CompareGranularity = 'word' | 'char'

/** what the comparison leaves out */
export type CompareIgnore = 'formatting' | 'case' | 'whitespace'

export interface CompareOptions {
  /** author recorded on every revision; default "TandemFolio" */
  author?: string
  /** ISO timestamp recorded on every revision; default: now */
  date?: string
  /** default "word" */
  granularity?: CompareGranularity
  /** default: nothing is ignored */
  ignore?: readonly CompareIgnore[]
  /** Compare the contents of footnotes and endnotes (default true). */
  compareNotes?: boolean
  /** Retain the revised document's comments and their ranges in the independent copy. */
  compareComments?: boolean
  /** Track changes to field codes and their cached results. */
  compareFields?: boolean
  /** Compare text within matching Word drawing and VML text boxes. */
  compareTextBoxes?: boolean
  /** Recognize matching moved text (default true). */
  detectMoves?: boolean
}

export interface CompareSummary {
  moves: number
  /** paragraphs the revised document adds */
  insertedParagraphs: number
  /** paragraphs the revised document drops */
  deletedParagraphs: number
  /** paragraphs both have, with a different content */
  changedParagraphs: number
  /** Explicit section header/footer references created or removed. */
  sectionReferences?: number
  /** paragraphs both have, identical */
  unchangedParagraphs: number
  /** inserted text regions (w:ins) */
  insertions: number
  /** deleted text regions (w:del) */
  deletions: number
}

export interface CompareResult {
  /** the redline document */
  bytes: Uint8Array
  summary: CompareSummary
}

interface Rules {
  ignoreCase: boolean
  ignoreWhitespace: boolean
  ignoreFormatting: boolean
  ignoreFields: boolean
}

const comparisonRules = (options: CompareOptions): Rules => ({
  ignoreCase: options.ignore?.includes('case') ?? false,
  ignoreWhitespace: options.ignore?.includes('whitespace') ?? false,
  ignoreFormatting: options.ignore?.includes('formatting') ?? false,
  ignoreFields: options.compareFields === false,
})

/** one comparable unit of a document: a text paragraph, or a table / picture block */
interface Unit {
  /** index into parsed.blocks */
  index: number
  block: Block
  /** the comparable text: the paragraph text, or a table's cell texts */
  text: string
  /** a text paragraph, diffed word by word */
  textual: boolean
  objectKey?: string
  tableShape?: string
  tableRows?: number
}

type Aligned<T = Unit> =
  { kind: 'pair'; left: T; right: T } | { kind: 'removed'; left: T } | { kind: 'added'; right: T }

/** a piece of the compared paragraph: text kept, deleted or inserted */
interface Chunk {
  kind: 'keep' | 'del' | 'ins'
  /** char range in the original text */
  left?: [number, number]
  /** char range in the revised text */
  right?: [number, number]
}

interface Token {
  text: string
  /** char offset in the paragraph text */
  start: number
  end: number
}

/** below this share of common words two paragraphs are unrelated, not an edit */
const PAIR_THRESHOLD = 0.6

/** the author recorded when the caller names none */
export const DEFAULT_COMPARE_AUTHOR = 'TandemFolio'

/**
 * Build the redline: the revised document with the differences marked as
 * tracked insertions and deletions.
 */
export async function compareDocuments(
  original: ParsedDocFull,
  revised: ParsedDocFull,
  options: CompareOptions = {},
): Promise<CompareResult> {
  const { stories, targets, changes, extraParts } = await comparisonStories(original, revised)
  const notes: Array<{ kind: NoteKind; oldXml: string; newXml: string }> = []
  if (options.compareNotes !== false && [original, revised].some(d => d.footnotes.length || d.endnotes.length)) {
    const zips = await Promise.all([original, revised].map(doc => loadDocxZip(doc.internal.originalBytes)))
    for (const kind of ['footnote', 'endnote'] as const) {
      const [oldXml, newXml] = await Promise.all(zips.map(z => z.file(NOTE_PART_PATH[kind])?.async('string')))
      if (oldXml || newXml) notes.push({ kind, oldXml: oldXml ?? '', newXml: newXml ?? '' })
    }
  }
  const { images, paragraphStyles } = await matchStoryResources(original, revised, stories, targets, notes.some(n => n.oldXml.includes('<w:pStyle')), extraParts)
  const plan = compareBlocks(original, revised, options, stories, targets, changes, paragraphStyles, notes)
  // A display preview may be a converted TIFF or metafile. Only re-embed
  // when the parser supplied the exact bytes of the original image part.
  const imports = plan.blocks.flatMap((block) =>
    block.kind === 'xml' && block.replaceImage
      ? [{ xml: block.xml, base64: block.replaceImage.base64 }]
      : [],
  )
  if (imports.length) {
    const zip = await loadDocxZip(original.internal.originalBytes)
    const main = await resolveMainDocumentPath(zip)
    if (!main) unsupported()
    const relationships = await parseRels(zip, main.replace(/([^/]+)$/, '_rels/$1.rels'))
    for (const block of imports) {
      const id = block.xml.match(/<a:blip\b[^>]*\br:embed="([^"]+)"/)?.[1]
      const rel = id && relationships.get(id)
      if (!rel || !rel.type.endsWith('/image') || rel.targetMode === 'External') unsupported()
      const path = new URL(rel.target, 'https://package.invalid/' + main).pathname.slice(1)
      if ((await zip.file(decodeURI(path))?.async('base64')) !== block.base64) unsupported()
    }
  }
  const bytes = await saveDocx(revised, plan.blocks, {
    partXml: plan.partXml,
    headerFooterImages: images,
    comparisonStories: extraParts,
    ...(options.compareComments === false && revised.comments.length ? { comments: [] } : {}),
  })
  return { bytes, summary: plan.summary }
}

type ReferenceChanges = Map<string, { kind: 'ins' | 'del'; target?: string }>

async function comparisonStories(original: ParsedDocFull, revised: ParsedDocFull) {
  const originalSections = readSections(original), sections = readSections(revised)
  const pairs = sectionStoryPairs(originalSections, original.hfParts, sections, revised.hfParts)
  const stories = new Map<string, HeaderFooterSlot>(), targets = new Map<string, HeaderFooterSlot>()
  const changes: ReferenceChanges = new Map()
  const extraParts: NonNullable<SaveOptions['comparisonStories']> = []
  const refs = new Map<string, number>()
  for (const p of pairs) if (p.afterId && p.after?.source) {
    const path = p.after.source.path
    refs.set(path, (refs.get(path) ?? 0) + 1)
  }
  let allocation: { zip: Awaited<ReturnType<typeof loadDocxZip>>; main: string; ids: Set<string> } | undefined
  let seq = 0
  for (const pair of pairs) {
    const { key, kind, variant, sectionIndex, beforeId, afterId } = pair
    if (!sections[sectionIndex] || !originalSections[sectionIndex]) unsupported()
    if ((beforeId && !original.hfParts?.[beforeId]?.source) || (afterId && !revised.hfParts?.[afterId]?.source)) unsupported()
    const slot = { kind, variant, sectionIndex }
    let right = pair.after, target: string | undefined
    const changed = Boolean(beforeId) !== Boolean(afterId)
    if (changed && (!afterId || (right?.source && (refs.get(right.source.path) ?? 0) > 1))) {
      if (!allocation) {
        const zip = await loadDocxZip(revised.internal.originalBytes)
        const main = await resolveMainDocumentPath(zip)
        if (!main) unsupported()
        const rels = await parseRels(zip, main.replace(/([^/]+)$/, '_rels/$1.rels'))
        allocation = { zip, main, ids: new Set(rels.keys()) }
      }
      const base = right?.source
      const directory = (base?.path ?? allocation.main).replace(/[^/]+$/, '')
      let path: string, id: string
      do {
        seq++
        path = `${directory}compare-${kind}-${seq}.xml`
        id = 'rIdComparisonStory' + seq
      } while (allocation.zip.file(path) || allocation.ids.has(id))
      const content = right ?? emptyComparisonStory(kind)
      right = { ...content, source: { ...content.source!, path } }
      target = afterId
      extraParts.push({ ...slot, lastBlockIndex: sections[sectionIndex]!.lastBlockIndex,
        path, id, sourcePath: base?.path, previousId: afterId })
    }
    if (!right) unsupported()
    stories.set(key, { ...slot, part: pair.before ?? emptyComparisonStory(kind) })
    targets.set(key, { ...slot, part: right })
    if (changed) changes.set(key, { kind: beforeId ? 'del' : 'ins', target })
  }
  return { stories, targets, changes, extraParts }
}

/** Relationship identifiers are local to a story. Match imported resources before comparing its runs. */
async function matchStoryResources(original: ParsedDocFull, revised: ParsedDocFull,
  stories: Map<string, HeaderFooterSlot>, targets: Map<string, HeaderFooterSlot>, noteStyles: boolean,
  extraParts: NonNullable<SaveOptions['comparisonStories']>) {
  const additions: NonNullable<SaveOptions['headerFooterImages']> = {}
  const paragraphStyles = new Set<string>()
  const result = {images: additions, paragraphStyles}
  const sources = [...stories.values()].map(s => s.part.source?.xml ?? '')
  const usesStyles = noteStyles || sources.some(xml => xml.includes('<w:pStyle'))
  if (!usesStyles && !sources.some(xml => xml.includes('<a:blip'))) return result
  const [oldZip, newZip] = await Promise.all([original, revised].map(doc => loadDocxZip(doc.internal.originalBytes)))
  if (usesStyles) {
    const sameParts = await Promise.all(['word/styles.xml', 'word/numbering.xml', 'word/theme/theme1.xml'].map(async path => {
      const [a, b] = await Promise.all([oldZip, newZip].map(zip => zip.file(path)?.async('string')))
      return a === b
    }))
    if (sameParts.every(Boolean)) {
      for (const [name, style] of revised.styles) if (style.type === 'paragraph') paragraphStyles.add(name)
    }
  }
  const pattern = /(<a:blip\b[^>]*?\sr:embed\s*=\s*)(["'])([^"']+)\2/g
  async function pictures(zip: typeof oldZip, source: {path: string; xml: string}) {
    const rels = await parseRels(zip, source.path.replace(/([^/]+)$/, '_rels/$1.rels'))
    const images = new Map<string, {mime: string; base64: string}>()
    for (const match of source.xml.matchAll(pattern)) {
      const id = match[3]!
      if (images.has(id)) continue
      const rel = rels.get(id)
      const path = rel && rel.type.endsWith('/image') && rel.targetMode !== 'External' && resolveTargetPath(source.path, rel.target)
      const entry = path && zip.file(path)
      if (!path || !entry) unsupported()
      images.set(id, {mime: (await imagePartMime(zip, path)) ?? '', base64: await entry.async('base64')})
    }
    return {rels, images}
  }
  const destinations = new Map<string, Awaited<ReturnType<typeof pictures>>>()
  const originals = new Map<string, Awaited<ReturnType<typeof pictures>>>()
  for (const [key, slot] of stories) {
    const source = slot.part.source, dest = targets.get(key)?.part.source
    if (!source || !dest || !source.xml.includes('<a:blip')) continue
    const left = originals.get(source.path) ?? await pictures(oldZip, source)
    const sourcePath = extraParts.find(p => p.path === dest.path)?.sourcePath ?? dest.path
    const right = destinations.get(dest.path) ?? await pictures(newZip, { ...dest, path: sourcePath })
    originals.set(source.path, left)
    destinations.set(dest.path, right)
    const mapped = new Map<string, string>()
    for (const [id, image] of left.images) {
      const same = (v?: typeof image) => v?.mime === image.mime && v.base64 === image.base64
      let target = same(right.images.get(id)) ? id : [...right.images].find(([,v]) => same(v))?.[0]
      if (!target) {
        const {mime, base64} = image
        if (mime !== 'image/png' && mime !== 'image/jpeg' && mime !== 'image/gif') unsupported()
        let seq = right.images.size + 1
        do { target = 'rIdCompare' + seq++ } while (right.rels.has(target) || right.images.has(target))
        const pending = additions[dest.path] ??= []
        pending.push({id: target, mime, base64})
        right.images.set(target, image)
      }
      mapped.set(id, target)
    }
    const xml = source.xml.replace(pattern, (tag, attr, quote, id) => mapped.has(id) ? attr + quote + mapped.get(id) + quote : tag)
    stories.set(key, {...slot, part: {...slot.part, source: {...source, xml}}})
  }
  return result
}

/** the save plan of a comparison, for a caller that writes the file itself */
function compareBlocks(
  original: ParsedDocFull,
  revised: ParsedDocFull,
  options: CompareOptions,
  previousStories: Map<string, HeaderFooterSlot>,
  nextStories: Map<string, HeaderFooterSlot>,
  referenceChanges: ReferenceChanges,
  paragraphStyles: ReadonlySet<string>,
  notes: Array<{ kind: NoteKind; oldXml: string; newXml: string }>,
) {
  const rules = comparisonRules(options)
  const author = options.author?.trim() || DEFAULT_COMPARE_AUTHOR
  const date = options.date || new Date().toISOString()
  const granularity = options.granularity === 'char' ? 'char' : 'word'
  const ids = new RevisionIds([
    revised.internal.documentXml,
    ...Object.values(revised.hfParts ?? {}).map((p) => p.source?.xml ?? ''),
    ...notes.map(n => n.newXml),
  ])

  const oldNotes = comparisonNotes(original), newNotes = comparisonNotes(revised)
  const left = unitsOf(original, oldNotes.numbers)
  const right = unitsOf(revised, newNotes.numbers)
  const aligned = alignUnits(left, right, rules, granularity)

  const blocks: SaveBlock[] = []
  const summary: CompareSummary = {
    moves: 0,
    insertedParagraphs: 0,
    deletedParagraphs: 0,
    changedParagraphs: 0,
    unchangedParagraphs: 0,
    insertions: 0,
    deletions: 0,
  }

  for (const entry of aligned) {
    if (entry.kind === 'pair') {
      const leftBlock = entry.left.block
      const rightBlock = entry.right.block
      const leftRuns = leftBlock.table ? tableResourceRuns(leftBlock.table) : leftBlock.runs ?? []
      const rightRuns = rightBlock.table ? tableResourceRuns(rightBlock.table) : rightBlock.runs ?? []
      const samePictures = leftBlock.imageDataUrl === rightBlock.imageDataUrl && sameInlinePictures(leftRuns, rightRuns)
      const sameLinks = linkDestinations(leftRuns) === linkDestinations(rightRuns)
      // A Word relationship ID belongs to its package. Equal cell XML may
      // still link to a different destination or show a different picture.
      if (leftBlock.table && rightBlock.table && (!sameLinks || !samePictures)) unsupported()
      if (
        samePictures &&
        sameLinks &&
        leftBlock.originalXml != null &&
        (leftBlock.originalXml === rightBlock.originalXml && !leftBlock.originalXml.includes('noteReference') ||
          noteNumberedXml(withoutSectionReferences(leftBlock.originalXml), oldNotes.numbers) ===
            noteNumberedXml(withoutSectionReferences(rightBlock.originalXml ?? ''), newNotes.numbers))
      ) {
        blocks.push(originalPassthrough(rightBlock))
        summary.unchangedParagraphs++
        continue
      }
      if (leftBlock.table && rightBlock.table) {
        const old = leftBlock.originalXml ?? '', revised = rightBlock.originalXml ?? ''
        if (leftBlock.table.rows.some(row => row.some(cell => cell.nestedTables?.length)) ||
          rightBlock.table.rows.some(row => row.some(cell => cell.nestedTables?.length))) {
          if (/<w:(?:pict|object|footnoteReference|endnoteReference)\b|<c:chart\b|\br:(?:link|txbx)\s*=/.test(old + revised)) unsupported()
          blocks.push({ kind: 'xml', xml: compareStoryXml(old, revised, granularity, rules, author, date, ids, summary, paragraphStyles) })
          continue
        }
        blocks.push({
          kind: 'xml',
          xml: compareSimpleTable(
            leftBlock,
            rightBlock,
            granularity,
            rules,
            author,
            date,
            ids,
            summary,
          ),
        })
        continue
      }
      const oldXml = leftBlock.originalXml ?? '', newXml = rightBlock.originalXml ?? ''
      if (oldXml.includes('<w:txbxContent') && newXml.includes('<w:txbxContent')) {
        const before = xmlSegments(oldXml, 'w:txbxContent', 0, oldXml.length)
        const after = xmlSegments(newXml, 'w:txbxContent', 0, newXml.length)
        const variants = xmlSegments(newXml, 'mc:AlternateContent', 0, newXml.length)
        if (options.compareTextBoxes !== false && before.length !== after.length) unsupported()
        const compared = (a: string,b: string) => compareStoryXml(a,b,granularity,rules,author,date,ids,summary,paragraphStyles)
        let cursor = 0, output = ''
        const twins = new Map<number,{before:string;after:string;xml:string}[]>()
        for (const [index, box] of after.entries()) {
          const next = newXml.slice(box.start,box.end)
          let content = next
          if (options.compareTextBoxes !== false) {
            const old = before[index]!, prior = oldXml.slice(old.start,old.end)
            const group = variants.find(v => box.start > v.start && box.end <= v.end)
            const fallback = group && newXml.slice(group.start,box.start).includes('<mc:Fallback')
            const matches = group && twins.get(group.start)
            const at = fallback && matches ? matches.findIndex(t => t.before === prior && t.after === next) : -1
            content = at >= 0 ? matches!.splice(at,1)[0]!.xml : compared(prior,next)
            if (group && !fallback) {
              const records = matches ?? []
              records.push({before:prior,after:next,xml:content})
              twins.set(group.start,records)
            }
          }
          output += newXml.slice(cursor,box.start) + content
          cursor = box.end
        }
        const revisedBox = output + newXml.slice(cursor)
        blocks.push({kind:'xml',xml:compareTextboxAnchor(oldXml,revisedBox,compared)})
        continue
      }
      if (!leftBlock.textboxes && !rightBlock.textboxes && oldXml && newXml && samePictures && sameLinks &&
          /<w:(?:fldSimple|fldChar)\b/.test(oldXml + newXml)) {
        const story = (p: string) => '<w:body>' + p + '</w:body>'
        const compared = compareStoryXml(story(oldXml), story(newXml), granularity, rules, author, date, ids, summary, paragraphStyles)
        blocks.push({ kind: 'xml', xml: compared.slice('<w:body>'.length, -'</w:body>'.length) })
        continue
      }
      if (leftBlock.runs && rightBlock.runs && samePictures) {
        const beforeBreak = currentSection(leftBlock.originalXml), afterBreak = currentSection(rightBlock.originalXml)
        if (withoutTableStamps(withoutSectionReferences(beforeBreak?.xml ?? '')) !==
          withoutTableStamps(withoutSectionReferences(afterBreak?.xml ?? ''))) unsupported()
        assertComparableParagraph(leftBlock, true, beforeBreak)
        assertComparableParagraph(rightBlock, true, afterBreak)
        const leftGroups = textAroundObjects(leftBlock.runs)
        const rightGroups = textAroundObjects(rightBlock.runs)
        if (leftGroups.length !== rightGroups.length) unsupported()
        const runs: Run[] = []
        let changed = false
        for (const [index, group] of rightGroups.entries()) {
          const previous = leftGroups[index]!
          const leftRuns = previous.runs
          const a = previous.object?.noteRef, b = group.object?.noteRef
          if (a || b) {
            if (!a || !b || a.kind !== b.kind ||
              !oldNotes.numbers.has(a.kind + ':' + a.id) ||
              oldNotes.numbers.get(a.kind + ':' + a.id) !== newNotes.numbers.get(b.kind + ':' + b.id)) unsupported()
          }
          const chunks = paragraphChunks(
            leftRuns,
            group.runs,
            sameLinks ? granularity : 'char',
            rules,
          )
          changed ||= hasRevision(chunks)
          runs.push(...revisionRuns(chunks, leftRuns, group.runs, author, date, ids, summary))
          if (group.object) runs.push(group.object)
        }
        if (changed) {
          summary.changedParagraphs++
          const block = generatedFrom(rightBlock, runs)
          if (afterBreak && !block.rawPPr) block.rawPPr = childElements(rightBlock.originalXml!).find(c => c.name === 'w:pPr')?.xml
          blocks.push({ kind: 'generated', block, ...(afterBreak && rightBlock.docxIndex != null ? { docxIndex: rightBlock.docxIndex } : {}) })
        } else {
          summary.unchangedParagraphs++
          blocks.push(originalPassthrough(rightBlock))
        }
        continue
      }
      // Object replacements carry revisions on both whole paragraphs.
      summary.deletions++
      summary.insertions++
      summary.deletedParagraphs++
      summary.insertedParagraphs++
      blocks.push(wholeBlock(leftBlock, 'del', author, date, ids, original))
      blocks.push(wholeBlock(rightBlock, 'ins', author, date, ids, revised))
      continue
    }
    if (entry.kind === 'removed') {
      summary.deletedParagraphs++
      summary.deletions++
      blocks.push(wholeBlock(entry.left.block, 'del', author, date, ids, original))
      continue
    }
    summary.insertedParagraphs++
    summary.insertions++
    blocks.push(wholeBlock(entry.right.block, 'ins', author, date, ids, revised))
  }

  if (options.detectMoves !== false) recognizeMoves(blocks, rules, ids, summary)
  const partXml: Record<string, string> = {}
  const seen = new Map<string, string>()
  for (const key of new Set([...previousStories.keys(), ...nextStories.keys()])) {
    const after = nextStories.get(key)
    if (!after?.part.source) unsupported()
    const before = previousStories.get(key)
    if (!before?.part.source) unsupported()
    const { path, xml } = after.part.source
    if (seen.has(path)) {
      if (seen.get(path) !== before.part.source.xml) unsupported()
      continue
    }
    seen.set(path, before.part.source.xml)
    const reference = referenceChanges.get(key)
    if (!reference && before.part.source.xml === xml) continue
    const referenceId = reference && ids.take()
    const compared = compareStoryXml(
      before.part.source.xml,
      xml,
      granularity,
      rules,
      author,
      date,
      ids,
      summary,
      paragraphStyles,
      before.part.paras, after.part.paras,
    )
    if (reference && referenceId) {
      partXml[path] = markSectionStory(compared, { ...reference, id: referenceId, through: Number(ids.take()) - 1, author, date })
      summary.sectionReferences = (summary.sectionReferences ?? 0) + 1
      if (compared === xml) summary[reference.kind === 'ins' ? 'insertions' : 'deletions']++
    } else if (compared !== xml) partXml[path] = compared
  }
  for (const { kind, oldXml, newXml } of notes) {
    const old = new Map(noteEntriesOf(oldXml, kind).filter(n => !n.structural).map(n => [n.id, n.xml]))
    if (oldNotes[kind].length !== newNotes[kind].length) unsupported()
    const part = mapNoteEntries(newXml, kind, entry => {
      const number = newNotes.numbers.get(kind + ':' + entry.id)
      const twin = number && oldNotes[kind][number - 1]
      const previous = twin && old.get(twin.id)
      if (!previous) unsupported()
      return previous === entry.xml ? entry.xml :
        compareStoryXml(previous, entry.xml, granularity, rules, author, date, ids, summary, paragraphStyles)
    })
    if (newXml !== part) partXml[NOTE_PART_PATH[kind]] = part
  }
  return { blocks, summary, partXml }
}

function emptyComparisonStory(kind: HeaderFooterSlot['kind']): HfPartInfo {
  const name = kind === 'header' ? 'w:hdr' : 'w:ftr'
  return { text: '', hasPageNumber: false, paras: [],
    source: { path: '', xml: `<${name} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></${name}>` } }
}

/** A whole paragraph or a unique passage of four or more words can carry a native move pair. */
function recognizeMoves(blocks: SaveBlock[], rules: Rules, ids: RevisionIds, summary: CompareSummary) {
  const candidates: Array<MovePassage & { info: RevisionInfo }> = []
  for (const block of blocks) {
    if (block.kind !== 'generated') continue
    const runs = block.block.runs ?? []
    for (let i = 0; i < runs.length;) {
      const first = runs[i]!
      const kind = first.del ? 'del' : 'ins'
      const info = first[kind]
      if (!info || info.move) { i++; continue }
      const start = i++
      while (i < runs.length && runs[i]![kind] === info) i++
      const group = runs.slice(start, i)
      if (group.some(r => r.image || r.noteRef || r.math || r.ruby)) continue
      const entire = !!block.revision && start === 0 && i === runs.length
      candidates.push({ kind, entire, text: group.map(r => r.text).join(''), info })
    }
  }
  for (const [from, to] of matchedMoves(candidates, rules)) {
    const name = ids.moveName()
    for (const side of [from, to]) {
      side.info.move = name
      side.info.moveRangeId = ids.take()
    }
    summary.moves++
    summary.insertions--
    summary.deletions--
    if (from.entire) { summary.insertedParagraphs--; summary.deletedParagraphs-- }
  }
}

interface MovePassage { kind: 'ins' | 'del'; entire: boolean; text: string }

function matchedMoves<T extends MovePassage>(items: T[], rules: Rules) {
  const pairs = new Map<string, { ins: T[]; del: T[] }>()
  for (const item of items) {
    const text = item.text.trim()
    if (!text || (!item.entire && !isMovePassage(text))) continue
    const key = (item.entire ? 'p/' : 'r/') + comparisonTextKey(item.entire ? text : text.replace(/\s+/g, ' '), rules)
    const sides = pairs.get(key) ?? { ins: [], del: [] }
    sides[item.kind].push(item)
    pairs.set(key, sides)
  }
  const result: Array<[T, T]> = []
  for (const { ins, del } of pairs.values()) {
    if (!ins[0]?.entire && (ins.length !== 1 || del.length !== 1)) continue
    for (let i = 0; i < Math.min(ins.length, del.length); i++) result.push([del[i]!, ins[i]!])
  }
  return result
}

export function comparisonParagraphPairs(left: string[], right: string[], options: CompareOptions) {
  const rules = comparisonRules(options)
  return lcsPairs(left.map(s => comparisonTextKey(s, rules)), right.map(s => comparisonTextKey(s, rules)), (a, b) => a === b)
}

/** Text-only counterpart to the exported move marks, also available for previewing documents with opaque objects. */
export function comparisonTextMoves(left: string[], right: string[], options: CompareOptions,
  blockedLeft: Set<number>, blockedRight: Set<number>) {
  const rules = comparisonRules(options), granularity = options.granularity ?? 'word'
  const candidates: Array<MovePassage & { at: number }> = []
  const units = (lines: string[]) => lines.map((text, index) => ({ text, index }))
  for (const entry of alignUnits(units(left), units(right), rules, granularity)) {
    if (entry.kind === 'added' || entry.kind === 'removed') {
      const ins = entry.kind === 'added'
      const u = ins ? entry.right : entry.left
      if (!(ins ? blockedRight : blockedLeft).has(u.index))
        candidates.push({ kind: ins ? 'ins' : 'del', entire: true, text: u.text, at: u.index })
    } else if (!blockedLeft.has(entry.left.index) && !blockedRight.has(entry.right.index) && !textEqual(entry.left.text, entry.right.text, rules)) {
      const chunks = paragraphChunks([{ text: entry.left.text }], [{ text: entry.right.text }], granularity, rules)
      for (const c of chunks) {
        if (c.kind === 'keep') continue
        const unit = c.kind === 'del' ? entry.left : entry.right
        candidates.push({ kind: c.kind, entire: false, at: unit.index,
          text: unit.text.slice(...(c.kind === 'del' ? c.left! : c.right!)) })
      }
    }
  }
  return matchedMoves(candidates, rules).map(([from, to]) => ({ from: from.at, to: to.at, text: to.text.trim(), entire: to.entire }))
}

/** Text before or after an anchored drawing belongs to the body paragraph. Review each gap separately. */
function compareTextboxAnchor(source: string, revised: string, compare: (before:string,after:string) => string): string {
  const split = (xml: string) => {
    const root = xmlChildSlices(xml)[0]
    if (!root || root.name !== 'w:p') unsupported()
    const boxes = xmlChildSlices(xml,root).filter(c => c.xml.includes('<w:txbxContent'))
    const gaps: string[] = []
    let at = root.contentStart
    for (const box of boxes) { gaps.push(xml.slice(at,box.start)); at=box.end }
    gaps.push(xml.slice(at,root.contentEnd))
    return {root,boxes,gaps}
  }
  const before = split(source), after = split(revised)
  if (before.boxes.length !== after.boxes.length) unsupported()
  let out = revised.slice(0,after.root.contentStart)
  for (const [i,gap] of after.gaps.entries()) {
    const old = before.gaps[i]!
    if (old === gap) out += gap
    else {
      const prefix = '<w:body><w:p>', suffix = '</w:p></w:body>'
      out += compare(prefix+old+suffix,prefix+gap+suffix).slice(prefix.length,-suffix.length)
    }
    out += after.boxes[i]?.xml ?? ''
  }
  return out+revised.slice(after.root.contentEnd)
}

/** Keep the revised part's envelope, paragraph properties and unchanged paragraphs verbatim. */
function compareStoryXml(
  source: string, xml: string, granularity: CompareGranularity,
  rules: Rules, author: string, date: string, ids: RevisionIds, summary: CompareSummary,
  paragraphStyles: ReadonlySet<string>,
  beforeParas?: HfPartInfo['paras'], afterParas?: HfPartInfo['paras'],
  ancestorTags = '',
): string {
  const previousRoot = xmlChildSlices(source)[0], root = xmlChildSlices(xml)[0]
  if (!root || !previousRoot || root.name !== previousRoot.name ||
    !['w:body', 'w:txbxContent', 'w:hdr', 'w:ftr', 'w:footnote', 'w:endnote', 'w:tbl', 'w:tr', 'w:tc'].includes(root.name)) unsupported()
  const oldEnvelope = ancestorTags + source.slice(previousRoot.start, previousRoot.contentStart)
  const previous = storyBlocks(source, previousRoot)
  const next = storyBlocks(xml, root)
  const previousXml = previous.map(p => withoutTableStamps(p.xml))
  const nextXml = next.map(p => withoutTableStamps(p.xml))
  if (previous.length === next.length && previousXml.every((p, i) => p === nextXml[i])) return xml
  const beforeMatchesDisplay = previous.length === beforeParas?.length && previous.every(p => p.name === 'w:p')
  const afterMatchesDisplay = next.length === afterParas?.length && next.every(p => p.name === 'w:p')
  const props = (p: string) => childElements(p).find(c => c.name === 'w:pPr')?.xml ?? ''
  const attrs = () => ` w:id="${ids.take()}" w:author="${escapeXmlAttr(author)}" w:date="${escapeXmlAttr(date)}"`
  function wrapRuns(runs: string, kind: 'ins' | 'del', oldPara?: string) {
    if (!runs) return ''
    if (kind === 'del') {
      importedWordXml(runs.replace(/<w:drawing\b[^>]*>[\s\S]*?<\/w:drawing>/g, ''))
      if (runs.includes('<w:drawing')) {
        const inherited = new Map<string, string>()
        for (const tag of [oldEnvelope, oldPara?.match(/^<w:p\b[^>]*>/)?.[0] ?? '']) {
          for (const m of tag.matchAll(/\s(xmlns:[\w.-]+)\s*=\s*(?:"[^"]*"|'[^']*')/g)) inherited.set(m[1]!, m[0])
        }
        runs = runs.replace(/<w:r(?=[\s>])[^>]*>/g, tag => {
          const local = new Set([...tag.matchAll(/\s(xmlns:[\w.-]+)\s*=/g)].map(m => m[1]))
          const missing = [...inherited].filter(([name]) => !local.has(name)).map(([,attr]) => attr).join('')
          return tag.replace(/(\/?>)$/, (_, close) => missing + close)
        })
          .replace(/(<wp:docPr\b[^>]*?\sid\s*=\s*["'])\d+(["'])/g, (_, start, end) => start + ids.take() + end)
      }
      runs = storyRevisionText(runs, true)
    }
    return `<w:${kind}${attrs()}>${runs}</w:${kind}>`
  }
  function groups(p: string, field?: { depth: number }) {
    const nodes = xmlChildSlices(p, xmlChildSlices(p)[0]).filter(n => n.name !== 'w:pPr')
    return storyRunGroups(nodes, field) ?? unsupported()
  }
  function wholeParagraph(raw: string, kind: 'ins' | 'del', field?: { depth: number }) {
    if (!/^<w:p[\s/>]/.test(raw)) unsupported()
    if (kind === 'del') raw = withoutTableStamps(raw)
    if (kind === 'del') {
      const properties = props(raw).replace(/<w:pStyle\s+w:val\s*=\s*(["'])([^"']+)\1\s*\/>/g,
        (tag, _quote, id) => paragraphStyles.has(id) ? '' : tag)
      importedWordXml(properties)
    }
    const open = raw.slice(0, raw.indexOf('>') + 1).replace(/\s*\/>$/, '>')
    const tracked = wrapRuns(groups(raw, field).map(c => c.runs).join(''), kind, raw)
    if (kind === 'del') { summary.deletedParagraphs++; summary.deletions++ }
    else { summary.insertedParagraphs++; summary.insertions++ }
    return markParagraphRevision(open + props(raw) + tracked + '</w:p>', kind, attrs())
  }
  function whole(block: (typeof previous)[number], kind: 'ins' | 'del') {
    if (block.name === 'w:tbl') {
      const raw = kind === 'del' ? importedWordXml(block.xml) : block.xml
      const table = xmlChildSlices(raw)[0]!
      const children = xmlChildSlices(raw, table)
      const rows = children.filter(c => c.name === 'w:tr')
      if (!rows.length || children.some(c => !['w:tblPr', 'w:tblGrid', 'w:tr'].includes(c.name))) unsupported()
      const pieces: string[] = []
      let cursor = 0
      for (const row of rows) {
        pieces.push(raw.slice(cursor, row.start), whole(row, kind))
        cursor = row.end
      }
      return pieces.join('') + raw.slice(cursor)
    }
    if (block.name === 'w:tr') {
      const raw = kind === 'del' ? importedWordXml(block.xml) : block.xml
      const count = (raw.match(/<w:p(?=[\s/>])/g) ?? []).length
      summary[kind === 'del' ? 'deletedParagraphs' : 'insertedParagraphs'] += count
      summary[kind === 'del' ? 'deletions' : 'insertions']++
      return markTableRow(raw, `<w:${kind}${attrs()}/>`)
    }
    if (!block.paragraphs) return wholeParagraph(block.xml, kind)
    const story = kind === 'del' ? source : xml
    const field = { depth: 0 }
    let cursor = block.start
    const paragraphs = block.paragraphs.map(p => {
      const prefix = story.slice(cursor, p.start)
      cursor = p.end
      return prefix + wholeParagraph(p.xml, kind, field)
    })
    if (field.depth) unsupported()
    summary[kind === 'del' ? 'deletions' : 'insertions'] -= paragraphs.length - 1
    return paragraphs.join('')
  }
  function pair(i: number, j: number) {
    const old = previous[i]!, para = next[j]!
    if (previousXml[i] === nextXml[j]) return para.xml
    if (old.paragraphs || para.paragraphs) return whole(old, 'del') + whole(para, 'ins')
    if (old.name === para.name && ['w:tbl', 'w:tr', 'w:tc'].includes(para.name))
      return compareStoryXml(old.xml, para.xml, granularity, rules, author, date, ids, summary,
        paragraphStyles, undefined, undefined, oldEnvelope)
    if (old.name !== 'w:p' || para.name !== 'w:p') unsupported()
    if (withoutTableStamps(props(old.xml)) !== withoutTableStamps(props(para.xml))) unsupported()
    const oldNote = splitLeadingNoteMark(old.xml), newNote = splitLeadingNoteMark(para.xml)
    if (oldNote.prefix !== newNote.prefix || /<w:(?:fldSimple|fldChar|drawing|footnoteRef|endnoteRef)\b/.test(oldNote.text + newNote.text)) {
      const a = groups(old.xml), b = groups(para.xml)
      const isIgnoredField = (group: { runs: string }) => rules.ignoreFields && /<w:fldChar\b/.test(group.runs)
      const anchors = lcsPairs(a, b, (x, y) =>
        isIgnoredField(x) && isIgnoredField(y) || withoutTableStamps(x.runs) === withoutTableStamps(y.runs))
      const out = [xml.slice(para.start, para.contentStart).replace(/\s*\/>$/, '>'), props(para.xml)]
      let l = 0, r = 0
      let changed = false
      const emit = (groups: typeof a, kind: 'del' | 'ins') => {
        let runs = ''
        const flush = () => {
          if (!runs) return
          out.push(wrapRuns(runs, kind, old.xml))
          summary[kind === 'del' ? 'deletions' : 'insertions']++
          changed = true
          runs = ''
        }
        for (const group of groups) {
          if (!isIgnoredField(group)) runs += group.runs
          else {
            flush()
            if (kind === 'ins') out.push(group.raw)
          }
        }
        flush()
      }
      for (const [al, ar] of [...anchors, [a.length, b.length] as const]) {
        emit(a.slice(l, al), 'del')
        emit(b.slice(r, ar), 'ins')
        if (ar < b.length) out.push(b[ar]!.raw)
        l = al + 1
        r = ar + 1
      }
      if (!changed) return para.xml
      summary.changedParagraphs++
      return out.join('') + '</w:p>'
    }
    for (const p of [oldNote.text, newNote.text]) {
      if (/<w:(?:hyperlink|drawing|rStyle)\b/.test(p)) unsupported()
      assertComparableParagraph({ originalXml: p })
    }
    // Display paragraphs flatten tables and may omit logo-only paragraphs. Parse this source
    // paragraph in isolation when layout blocks would change the correspondence of the two lists.
    const runsOf = (raw: string) => hfContentFromXml('<w:hdr>' + raw + '</w:hdr>').paras[0]?.runs ?? []
    const beforeRuns = beforeMatchesDisplay
      ? beforeParas[i]!.runs : runsOf(oldNote.text)
    const afterRuns = afterMatchesDisplay
      ? afterParas[j]!.runs : runsOf(newNote.text)
    const chunks = paragraphChunks(beforeRuns, afterRuns, granularity, rules)
    if (!hasRevision(chunks)) return para.xml
    for (const run of beforeRuns) {
      if (run.rawRPr) importedWordXml(run.rawRPr)
    }
    const runs = revisionRuns(chunks, beforeRuns, afterRuns, author, date, ids, summary)
    summary.changedParagraphs++
    return xml.slice(para.start, para.contentStart).replace(/\s*\/>$/, '>') + props(para.xml) + newNote.prefix + inlineRunsXml(runs) + '</w:p>'
  }

  if (root.name === 'w:tbl') {
    const width = (nodes: typeof previous) => {
      const grid = nodes.find(node => node.name === 'w:tblGrid')
      return grid ? childElements(grid.xml).filter(c => c.name === 'w:gridCol').length : 0
    }
    const before = width(previous), after = width(next)
    if (before && after && before !== after) {
      const oldTable = comparableTable({ originalXml: source }), newTable = comparableTable({ originalXml: xml })
      if (oldTable.merged || newTable.merged) {
        validateMergeGrid(oldTable.rows.map(rowGeometry), before)
        validateMergeGrid(newTable.rows.map(rowGeometry), after)
        // A changed grid under a spanning cell cannot identify the same cell
        // on both sides. Keep the two complete layouts with native row records.
        return whole(previousRoot, 'del') + whole(root, 'ins')
      }
      if (/<w:(?:hdr|ftr)\b/.test(ancestorTags))
        return compareTableColumns(oldTable, newTable, granularity, rules, author, date, ids, summary)
    }
  }

  if (root.name === 'w:tbl' && /<w:(?:gridSpan|vMerge)\b/.test(source + xml)) {
    const leftRows = previous.filter(n => n.name === 'w:tr'), rightRows = next.filter(n => n.name === 'w:tr')
    const grid = next.find(n => n.name === 'w:tblGrid')
    const width = grid ? childElements(grid.xml).filter(c => c.name === 'w:gridCol').length : 0
    const bands = changedMergeBands(leftRows, rightRows, width)
    if (bands) {
      const settings = (nodes: typeof previous) => nodes.filter(n => n.name !== 'w:tr').map(n => withoutTableStamps(n.xml)).join('')
      if (settings(previous) !== settings(next)) unsupported()
      let cursor = 0
      const output: string[] = []
      const previousIndex = new Map(previous.map((row, i) => [row, i]))
      const nextIndex = new Map(next.map((row, i) => [row, i]))
      for (const band of bands) {
        const first = rightRows[band.start]!, last = rightRows[band.end - 1]!
        output.push(xml.slice(cursor, first.start))
        if (band.changed) {
          for (const row of leftRows.slice(band.start, band.end)) output.push(whole(row, 'del'))
          for (const row of rightRows.slice(band.start, band.end)) output.push(whole(row, 'ins'))
        } else {
          let at = first.start
          for (let i = band.start; i < band.end; i++) {
            const row = rightRows[i]!
            output.push(xml.slice(at, row.start), pair(previousIndex.get(leftRows[i]!)!, nextIndex.get(row)!))
            at = row.end
          }
        }
        cursor = last.end
      }
      return output.join('') + xml.slice(cursor)
    }
  }

  let cursor = root.contentStart, left = 0, right = 0
  const result = [xml.slice(0, cursor)]
  function emitRight(content: string) {
    const p = next[right++]!
    result.push(xml.slice(cursor, p.start), content)
    cursor = p.end
  }
  const anchors = lcsPairs(previousXml, nextXml, (a, b) => a === b)
  for (const [l, r] of [...anchors, [previous.length, next.length] as const]) {
    while (left < l && right < r) emitRight(pair(left++, right))
    while (left < l) result.push(whole(previous[left++]!, 'del'))
    while (right < r) emitRight(whole(next[right]!, 'ins'))
    if (right < next.length) { emitRight(next[right]!.xml); left++ }
  }
  return result.join('') + xml.slice(cursor)
}

function rowGeometry(row: { xml: string }) {
  return childElements(row.xml).filter(c => c.name === 'w:tc').map(cell => {
    const props = childElements(cell.xml).find(c => c.name === 'w:tcPr')?.xml ?? ''
    const spanTag = childElements(props).find(c => c.name === 'w:gridSpan')
    const mergeTag = childElements(props).find(c => c.name === 'w:vMerge')
    const value = (tag?: { xml: string }) => tag?.xml.match(/\sw:val\s*=\s*["']([^"']+)["']/)?.[1]
    const span = spanTag ? Number(value(spanTag)) : 1
    const merge = mergeTag ? value(mergeTag) ?? 'continue' : ''
    return { span, merge }
  })
}

function validateMergeGrid(rows: ReturnType<typeof rowGeometry>[], width: number) {
  let active = new Map<number, number>()
  for (const row of rows) {
    let at = 0
    const next = new Map<number, number>()
    for (const { span, merge } of row) {
      if (!Number.isInteger(span) || span < 1 || !['', 'restart', 'continue'].includes(merge) ||
        (merge === 'continue' && active.get(at) !== span)) unsupported()
      if (merge) next.set(at, span)
      at += span
    }
    if (at !== width) unsupported()
    active = next
  }
}

/** Mark complete row groups when the two versions merge or split cells on the same grid. */
function changedMergeBands(before: { xml: string }[], after: { xml: string }[], width: number) {
  if (!before.length || before.length !== after.length) return
  const left = before.map(rowGeometry), right = after.map(rowGeometry)
  const different = left.map((cells, i) => JSON.stringify(cells) !== JSON.stringify(right[i]))
  if (!different.some(Boolean)) return
  validateMergeGrid(left, width)
  validateMergeGrid(right, width)
  const bands: Array<{ start: number; end: number; changed: boolean }> = []
  for (let i = 0; i < left.length; i++) {
    const continuation = [left[i]!, right[i]!].some(row => row.some(c => c.merge === 'continue'))
    if (continuation && bands.length) {
      const band = bands[bands.length - 1]!
      band.end = i + 1
      band.changed ||= different[i]!
    } else bands.push({ start: i, end: i + 1, changed: different[i]! })
  }
  return bands
}

/** Leave the native self-reference in place when diffing the text beside a note number. */
function splitLeadingNoteMark(paragraph: string) {
  if (/<w:(?:footnote|endnote)Ref\b/.test(paragraph)) {
    const first = childElements(paragraph).find(c => c.name !== 'w:pPr')
    if (first?.name === 'w:r') {
      const parts = childElements(first.xml).filter(c => c.name !== 'w:rPr')
      if (parts.length === 1 && ['w:footnoteRef', 'w:endnoteRef'].includes(parts[0]!.name))
        return { prefix: first.xml, text: paragraph.replace(first.xml, '') }
    }
  }
  return { prefix: '', text: paragraph }
}

function revisionRuns(
  chunks: Chunk[],
  leftRuns: Run[],
  rightRuns: Run[],
  author: string,
  date: string,
  ids: RevisionIds,
  summary: CompareSummary,
): Run[] {
  const runs: Run[] = []
  for (const chunk of chunks) {
    if (chunk.kind === 'keep') {
      runs.push(...sliceRuns(rightRuns, ...chunk.right!))
    } else if (chunk.kind === 'del') {
      summary.deletions++
      const del: RevisionInfo = { author, date, id: ids.take() }
      runs.push(
        ...sliceRuns(leftRuns, ...chunk.left!).map((run) => ({
          ...importOriginalRun(run),
          del,
        })),
      )
    } else {
      summary.insertions++
      const ins: RevisionInfo = { author, date, id: ids.take() }
      runs.push(...sliceRuns(rightRuns, ...chunk.right!).map((run) => ({ ...run, ins })))
    }
  }
  return runs
}

/** Volatile Word save stamps have no effect on row or paragraph layout. */
function withoutTableStamps(xml: string): string {
  return xml.replace(/<[\w:.-]+(?:"[^"]*"|'[^']*'|[^"'>])*>/g, (tag) =>
    tag.replace(/\s+(?:w:rsid\w*|w14:(?:paraId|textId))=(?:"[^"]*"|'[^']*')/g, ''),
  )
}

function comparableTable(block: Pick<Block, 'originalXml' | 'table'>) {
  const xml = block.originalXml ?? ''
  if (
    !/^<w:tbl[\s>]/.test(xml) ||
    (xml.match(/<w:tbl[\s>]/g) ?? []).length !== 1 ||
    /<w:(?:gridBefore|gridAfter|hMerge|sdt|customXml|drawing|pict|object|hyperlink|ins|del|cellIns|cellDel|cellMerge|moveFrom|moveTo|\w+Change)\b|\br:[\w.-]+\s*=/.test(
      xml,
    )
  )
    unsupported()
  const children = childElements(xml)
  const firstRow = children.findIndex((child) => child.name === 'w:tr')
  const rowNodes = children.slice(firstRow)
  if (
    firstRow < 0 ||
    children.slice(0, firstRow).some((child) => !['w:tblPr', 'w:tblGrid'].includes(child.name)) ||
    (block.table && rowNodes.length !== block.table.rows.length) ||
    rowNodes.some((child) => child.name !== 'w:tr')
  )
    unsupported()
  const header = xml.slice(0, xml.indexOf(rowNodes[0]!.xml))
  const rows = rowNodes.map(({ xml: rowXml }, index) => {
    const entries: { raw: string; start: number; runs: Run[]; opening: string; props: string }[] =
      []
    const rowChildren = childElements(rowXml)
    const rawCells = rowChildren.filter(child => child.name === 'w:tc')
    const cells = block.table?.rows[index] ?? rawCells.map(cell => {
      const richParas = hfContentFromXml('<w:hdr>' + childElements(cell.xml)
        .filter(child => child.name === 'w:p').map(child => child.xml).join('') + '</w:hdr>').paras
      return { richParas, paras: richParas.map(p => p.runs.map(r => r.text).join('')) }
    })
    const runs = cells.flatMap(cell => cell.richParas?.map(para => para.runs) ?? [])
    if (rowChildren.some(child => !['w:trPr', 'w:tblPrEx', 'w:tc'].includes(child.name)) ||
      rawCells.length !== cells.length) unsupported()
    for (const cell of rawCells) {
      if (childElements(cell.xml).some(child => child.name !== 'w:tcPr' && child.name !== 'w:p')) unsupported()
    }
    const skeleton = rowXml.replace(
      /<w:p\b(?:"[^"]*"|'[^']*'|[^"'>])*?(?:\/>|>[\s\S]*?<\/w:p>)/g,
      (raw: string, start: number) => {
        const model = runs[entries.length]
        if (!model) unsupported()
        assertComparableParagraph({ ...block, originalXml: raw, runs: model })
        const opening = raw.slice(0, raw.indexOf('>') + 1).replace(/\s*\/>$/, '>')
        const props = childElements(raw).find((child) => child.name === 'w:pPr')?.xml ?? ''
        entries.push({ raw, start, runs: model, opening, props })
        return opening + props + '</w:p>'
      },
    )
    if (entries.length !== runs.length) unsupported()
    return {
      xml: rowXml,
      key: JSON.stringify(cells.map((cell) => cell.paras)),
      labels: cells.map(cell => cell.paras.join('\n')),
      columns: cells.length,
      text: cells.map((cell) => cell.paras.join('\n')).join('\t'),
      skeleton: withoutTableStamps(skeleton),
      entries,
    }
  })
  return { header, rows, merged: /<w:(?:gridSpan|vMerge)\b/.test(xml) }
}

function importedWordXml(source: string): string {
  const xml = withoutTableStamps(source)
  if (/<w:(?:numId|pStyle|rStyle|tblStyle)\b|<\/?(?!w:)[\w.-]+:|\s(?!w:|xml:)[\w.-]+:[\w.-]+\s*=/.test(xml)) unsupported()
  return xml
}

type ComparisonRow = ReturnType<typeof comparableTable>['rows'][number]

function markTableRow(xml: string, marker: string) {
  const row = xmlChildSlices(xml)[0]!
  const children = xmlChildSlices(xml, row)
  const props = children.find(c => c.name === 'w:trPr')
  if (!props) {
    const at = children.find(c => c.name === 'w:tc')?.start
    if (at === undefined) unsupported()
    return xml.slice(0, at) + '<w:trPr>' + marker + '</w:trPr>' + xml.slice(at)
  }
  if (props.xml.endsWith('/>'))
    return xml.slice(0, props.end - 2) + '>' + marker + '</w:trPr>' + xml.slice(props.end)
  const properties = xmlChildSlices(xml, props)
  if (properties.some(c => c.name === 'w:ins' || c.name === 'w:del')) unsupported()
  const at = properties.find(c => c.name === 'w:trPrChange')?.start ?? props.contentEnd
  return xml.slice(0, at) + marker + xml.slice(at)
}

function compareSimpleTable(
  left: Block,
  right: Block,
  granularity: CompareGranularity,
  rules: Rules,
  author: string,
  date: string,
  ids: RevisionIds,
  summary: CompareSummary,
): string {
  const previous = comparableTable(left)
  const next = comparableTable(right)
  if (previous.merged || next.merged) {
    if (withoutTableStamps(previous.header) === withoutTableStamps(next.header) &&
        previous.rows.length === next.rows.length && previous.rows.every((r, i) => r.skeleton === next.rows[i]!.skeleton))
      return next.header + next.rows.map((row, i) => compareRow(previous.rows[i]!, row)).join('') + '</w:tbl>'
    return compareStoryXml(left.originalXml!, right.originalXml!, granularity, rules, author, date, ids, summary, new Set())
  }
  if (previous.rows[0]!.columns !== next.rows[0]!.columns) {
    return compareTableColumns(previous, next, granularity, rules, author, date, ids, summary)
  }
  if (withoutTableStamps(previous.header) !== withoutTableStamps(next.header)) unsupported()
  function compareRow(a: ComparisonRow, b: ComparisonRow): string {
    if (a.skeleton !== b.skeleton || a.entries.length !== b.entries.length) unsupported()
    const parts: string[] = []
    let start = 0
    b.entries.forEach((entry, index) => {
      const old = a.entries[index]!
      const chunks = paragraphChunks(old.runs, entry.runs, granularity, rules)
      if (!hasRevision(chunks)) {
        summary.unchangedParagraphs++
        return
      }
      summary.changedParagraphs++
      const runs = revisionRuns(chunks, old.runs, entry.runs, author, date, ids, summary)
      parts.push(
        b.xml.slice(start, entry.start),
        entry.opening + entry.props + inlineRunsXml(runs) + '</w:p>',
      )
      start = entry.start + entry.raw.length
    })
    parts.push(b.xml.slice(start))
    return parts.join('')
  }
  const columns = next.rows[0]!.columns
  const rectangular =
    columns > 0 &&
    previous.rows.every((r) => r.columns === columns) &&
    next.rows.every((r) => r.columns === columns)
  function trackRow(row: ComparisonRow, kind: 'ins' | 'del'): string {
    if (!rectangular) unsupported()
    const mark = `<w:${kind} w:id="${ids.take()}" w:author="${escapeXmlAttr(author)}" w:date="${escapeXmlAttr(date)}"/>`
    const xml = kind === 'del' ? importedWordXml(row.xml) : row.xml
    if (kind === 'ins') {
      summary.insertions++
      summary.insertedParagraphs += row.entries.length
    } else {
      summary.deletions++
      summary.deletedParagraphs += row.entries.length
    }
    return markTableRow(xml, mark)
  }
  // Exact rows anchor insertions/deletions. Equal-length gaps can still carry ordinary cell text changes.
  const anchors = lcsPairs(
    previous.rows.map((row) => row.key),
    next.rows.map((row) => row.key),
    (a, b) => textEqual(a, b, rules),
  )
  const output = [next.header]
  let l = 0
  let r = 0
  for (const [li, ri] of [...anchors, [previous.rows.length, next.rows.length] as const]) {
    if (li - l === ri - r) {
      while (l < li) output.push(compareRow(previous.rows[l++]!, next.rows[r++]!))
    } else {
      for (const edit of pairRegion(previous.rows.slice(l, li), next.rows.slice(r, ri), rules, granularity)) {
        if (edit.kind === 'pair') output.push(compareRow(edit.left, edit.right))
        else if (edit.kind === 'added') output.push(trackRow(edit.right, 'ins'))
        else output.push(trackRow(edit.left, 'del'))
      }
      l = li
      r = ri
    }
    if (l < previous.rows.length) output.push(compareRow(previous.rows[l++]!, next.rows[r++]!))
  }
  return output.join('') + '</w:tbl>'
}

/** All possible ordered matches must agree on which cells belong to a retained column. */
function uniqueColumnOrder(candidates: number[][], width: number): number[] {
  let before = -1
  const first = candidates.map(options => {
    const col = options.find(i => i > before) ?? unsupported()
    before = col
    return col
  })
  let after = width
  for (let i = candidates.length - 1; i >= 0; i--) {
    const options = candidates[i]!
    let at = options.length - 1
    while (at >= 0 && options[at]! >= after) at--
    if (options[at] !== first[i]) unsupported()
    after = first[i]!
  }
  return first
}

/** Align the columns of a rectangular table when a complete column was inserted or dropped. */
function compareTableColumns(
  left: ReturnType<typeof comparableTable>, right: ReturnType<typeof comparableTable>,
  granularity: CompareGranularity, rules: Rules,
  author: string, date: string, ids: RevisionIds, summary: CompareSummary,
): string {
  const insertion = left.rows[0]!.columns < right.rows[0]!.columns
  const [wide, narrow] = insertion ? [right, left] : [left, right]
  const describe = (table: typeof wide) => {
    const cols = table.rows[0]!.columns
    const rows = table.rows.map(row => {
      if (row.columns !== cols) unsupported()
      return childElements(row.xml).filter(c => c.name === 'w:tc').map(c => c.xml)
    })
    const grid = table.header.match(/<w:tblGrid\b[^>]*>[\s\S]*?<\/w:tblGrid>/)?.[0]
    if (!grid) unsupported()
    const widths = childElements(grid).map(col => {
      const width = Number(col.xml.match(/\bw:w=["'](\d+)["']/)?.[1])
      if (col.name !== 'w:gridCol' || !(width > 0)) unsupported()
      return width
    })
    if (widths.length !== cols || cols > 63) unsupported()
    const keys = widths.map((width, i) => JSON.stringify([width, ...rows.map(row => withoutTableStamps(row[i]!))]))
    const header = withoutTableStamps(table.header.replace(grid, '').replace(/<w:tblW\b[^>]*>/g, tag => {
      if (!/\bw:type=["']dxa["']/.test(tag)) return tag
      const total = widths.reduce((a,b) => a+b, 0)
      if (Number(tag.match(/\bw:w=["'](\d+)["']/)?.[1]) !== total) unsupported()
      return tag.replace(/\bw:w=["']\d+["']/, 'w:w="total"')
    }))
    return { keys, widths, rows, header }
  }
  const from = describe(narrow)
  const to = describe(wide)
  if (from.header !== to.header) unsupported()
  const common = lcsPairs(from.keys, to.keys, (a,b) => a === b)
  const kept = new Map(common.map(([a,b]) => [b,a]))
  if (common.length !== from.keys.length) {
    const labels = to.widths.map((_, b) => new Set(wide.rows.map(row => comparisonTextKey(row.labels[b]!, rules)).filter(Boolean)))
    const candidates = from.keys.map((key, a) => {
      const exact = to.keys.flatMap((value, b) => key === value ? [b] : [])
      if (exact.length) return exact
      return to.widths.flatMap((width, b) => {
        if (width !== from.widths[a]) return []
        return narrow.rows.some(row => labels[b]!.has(comparisonTextKey(row.labels[a]!, rules))) ? [b] : []
      })
    })
    kept.clear()
    uniqueColumnOrder(candidates, to.widths.length).forEach((b, a) => kept.set(b, a))
  }
  const kind = insertion ? 'cellIns' : 'cellDel'
  if (insertion) summary.insertions += to.keys.length - from.keys.length
  else summary.deletions += to.keys.length - from.keys.length
  const result = [wide.header]
  const cells = /<w:tc\b[^>]*>[\s\S]*?<\/w:tc>/g
  const attrs = () => ` w:id="${ids.take()}" w:author="${escapeXmlAttr(author)}" w:date="${escapeXmlAttr(date)}"`
  function columnCell(cell: string, count: boolean) {
    if (!insertion) cell = importedWordXml(cell)
    const revision = insertion ? 'ins' : 'del'
    // Native table comparison also marks the paragraph separator and its runs.
    cell = cell.replace(/<w:p\b(?:"[^"]*"|'[^']*'|[^"'>])*?(?:\/>|>[\s\S]*?<\/w:p>)/g, paragraph => {
      const open = paragraph.slice(0, paragraph.indexOf('>') + 1).replace(/\s*\/>$/, '>')
      const children = childElements(paragraph)
      const props = children.find(child => child.name === 'w:pPr')?.xml ?? ''
      let runs = children.filter(child => child.name === 'w:r').map(child => child.xml).join('')
      if (!insertion) runs = runs.replace(/(<\/?w:)t(?=[\s/>])/g, '$1delText')
      const tracked = runs ? `<w:${revision}${attrs()}>${runs}</w:${revision}>` : ''
      return markParagraphRevision(open + props + tracked + '</w:p>', revision, attrs())
    })
    const mark = `<w:${kind}${attrs()}/>`
    if (count) summary[insertion ? 'insertedParagraphs' : 'deletedParagraphs'] += (cell.match(/<w:p\b/g) ?? []).length
    if (/<w:tcPr\b/.test(cell)) {
      return cell.replace(/<w:tcPr\b[^>]*\/>|<\/w:tcPr>/, end =>
        end === '</w:tcPr>' ? mark + end : end.slice(0,-2) + '>' + mark + '</w:tcPr>')
    }
    return cell.replace(/<w:tc\b[^>]*>/, open => open + '<w:tcPr>' + mark + '</w:tcPr>')
  }
  const retained = [...kept.keys()].sort((a, b) => a - b)
  const rows = alignUnits(
    narrow.rows.map((row, index) => ({ text: row.labels.join('\t'), index })),
    wide.rows.map((row, index) => ({ text: retained.map(c => row.labels[c]).join('\t'), index })),
    rules, granularity,
  )
  if (!rows.some(row => row.kind === 'pair')) unsupported()
  for (const row of rows) {
    const a = row.kind !== 'added' ? row.left.index : undefined
    const b = row.kind !== 'removed' ? row.right.index : undefined
    const base = b !== undefined ? wide.rows[b]! : narrow.rows[a!]!
    const rowKind = row.kind === 'pair' ? undefined : (row.kind === 'added') === insertion ? 'ins' : 'del'
    let xml = rowKind === 'del' ? importedWordXml(base.xml) : base.xml
    if (row.kind === 'pair' && withoutTableStamps(xml.replace(cells, '')) !== withoutTableStamps(narrow.rows[a!]!.xml.replace(cells, ''))) unsupported()
    let col = 0
    if (b !== undefined) {
      xml = xml.replace(cells, cell => {
        const commonCol = kept.get(col++)
        if (commonCol === undefined) return columnCell(cell, !rowKind)
        if (a === undefined) return cell
        const narrowCell = from.rows[a]![commonCol]!
        const [old, revised] = insertion ? [narrowCell, cell] : [cell, narrowCell]
        return old === revised ? revised : compareStoryXml(old, revised, granularity, rules, author, date, ids, summary, new Set())
      })
    } else {
      // A row present only in the narrower version still occupies the full pending grid.
      const empty = () => columnCell(`<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="${to.widths[col++]}"/></w:tcPr><w:p/></w:tc>`, false)
      let narrowIndex = 0
      xml = xml.replace(cells, cell => {
        let padded = ''
        const dest = retained[narrowIndex++]!
        while (col < dest) padded += empty()
        padded += cell
        col++
        if (narrowIndex === retained.length) while (col < to.widths.length) padded += empty()
        return padded
      })
    }
    if (rowKind) {
      summary[rowKind === 'ins' ? 'insertions' : 'deletions']++
      summary[rowKind === 'ins' ? 'insertedParagraphs' : 'deletedParagraphs'] += base.entries.length
      xml = markTableRow(xml, `<w:${rowKind}${attrs()}/>`)
    }
    result.push(xml)
  }
  return result.join('') + '</w:tbl>'
}

/** the comparable units of a document, in body order */
function noteNumberedXml(xml: string, numbers: Map<string, number>) {
  return mapNoteReferences(xml, (kind, id) => String(numbers.get(kind + ':' + id) ?? 'unresolved-' + id))
}

function unitsOf(parsed: ParsedDocFull, numbers: Map<string, number>): Unit[] {
  const out: Unit[] = []
  parsed.blocks.forEach((block, index) => {
    if (block.hidden) return
    const textual = Array.isArray(block.runs)
    const rowWidths = block.table?.rows.map((row) => row.length)
    const tableShape =
      rowWidths &&
      (rowWidths.every((width) => width === rowWidths[0])
        ? 'columns:' + rowWidths[0]
        : JSON.stringify(rowWidths))
    const raw = block.originalXml ?? ''
    const objectKey = raw.includes('<w:txbxContent') ? 'textbox:' + (/<wp:docPr\b[^>]*?\bname=["']([^"']*)/.exec(raw)?.[1] ?? '')
      : /<w:(?:fldSimple|fldChar)\b/.test(raw) ? 'field' : undefined
    out.push({ index, block, textual, objectKey, text: comparisonBlockText(block, numbers), tableShape, tableRows: rowWidths?.length })
  })
  return out
}

/** the text a block is compared by: its runs, a table's cell texts, or its preview */
export function comparisonBlockText(block: Block, noteNumbers?: ReadonlyMap<string, number>, options?: CompareOptions): string {
  if (options && block.textboxes?.length) {
    const outside = block.strayRuns?.map(run => run.text).join('') ?? ''
    if (options.compareTextBoxes === false) return outside
    return [outside, ...block.textboxes.flatMap(box => box.paras.map(p => p.runs.map(run => run.text).join('')))]
      .filter(Boolean).join('\n')
  }
  if (options && block.originalXml && /<w:(?:fldSimple|fldChar)\b/.test(block.originalXml)) {
    const groups = storyRunGroups(childElements(block.originalXml).filter(child => child.name !== 'w:pPr'))
    if (groups) return groups.map(group => {
      const field = /<w:fldChar\b/.test(group.runs)
      if (field && options.compareFields === false) return ''
      const values = [...group.runs.matchAll(/<w:(t|instrText)\b[^>]*>([^<]*)<\/w:\1>/g)]
      return values.map(([, tag, value]) => tag === 'instrText' ? '{ ' + decodeEntities(value!).trim() + ' }' : decodeEntities(value!)).join('')
    }).join('')
  }
  if (block.runs) return block.runs.map(r => r.noteRef && noteNumbers
    ? noteNumbers.get(r.noteRef.kind + ':' + r.noteRef.id) ?? r.text : r.text).join('')
  if (block.table) return comparisonTableText(block.table)
  return block.previewText ?? ''
}

function comparisonTableText(table: TableModel): string {
  return table.rows.map(row => row.map(cell => {
    if (!cell.nestedTables?.length) return cell.paras.join('\n')
    const text = cell.paras.slice()
    for (let i = cell.nestedTables.length - 1; i >= 0; i--) {
      text.splice(cell.nestedTableAnchors?.[i] ?? cell.paras.length, 0, comparisonTableText(cell.nestedTables[i]!))
    }
    return text.join('\n')
  }).join('\t')).join('\n')
}

/**
 * Align the two documents: unchanged paragraphs anchor the sequence, and the
 * paragraphs between two anchors are paired by how much they have in common,
 * so an edited paragraph reads as an edit and a paragraph that really was
 * deleted stays a deletion.
 */
function alignUnits<T extends Pick<Unit, 'text' | 'tableShape' | 'tableRows' | 'objectKey'>>(left: T[], right: T[], rules: Rules, granularity: CompareGranularity): Aligned<T>[] {
  const anchors = lcsPairs(
    left.map((u) => u.text),
    right.map((u) => u.text),
    (a, b) => textEqual(a, b, rules),
  )
  const out: Aligned<T>[] = []
  let li = 0
  let ri = 0
  for (const [l, r] of anchors) {
    out.push(...pairRegion(left.slice(li, l), right.slice(ri, r), rules, granularity))
    out.push({ kind: 'pair', left: left[l]!, right: right[r]! })
    li = l + 1
    ri = r + 1
  }
  out.push(...pairRegion(left.slice(li), right.slice(ri), rules, granularity))
  return out
}

/** the paragraphs between two anchors: pair the ones that resemble each other */
function pairRegion<T extends Pick<Unit, 'text' | 'tableShape' | 'tableRows' | 'objectKey'>>(
  left: T[],
  right: T[],
  rules: Rules,
  granularity: CompareGranularity,
): Aligned<T>[] {
  if (!left.length) return right.map((u) => ({ kind: 'added' as const, right: u }))
  if (!right.length) return left.map((u) => ({ kind: 'removed' as const, left: u }))
  const n = left.length
  const m = right.length
  if (n * m > 250_000) {
    return [
      ...left.map((u) => ({ kind: 'removed' as const, left: u })),
      ...right.map((u) => ({ kind: 'added' as const, right: u })),
    ]
  }
  const words = tokenIds(rules)
  const leftWords = left.map((unit) => words(tokenize(unit.text, granularity)))
  const rightWords = right.map((unit) => words(tokenize(unit.text, granularity)))
  let previous = new Float64Array(m + 1)
  let current = new Float64Array(m + 1)
  const paired = new Int8Array((n + 1) * (m + 1))
  for (let i = 1; i <= n; i++) {
    for (let j = 1; j <= m; j++) {
      let best = previous[j]!
      let from = -1
      if (current[j - 1]! > best) {
        best = current[j - 1]!
        from = -2
      }
      const tableShape = left[i - 1]!.tableShape
      const correspondingTable = tableShape !== undefined && right[j - 1]!.tableShape !== undefined &&
        ((n === 1 && m === 1) || tableShape === right[j - 1]!.tableShape || left[i-1]!.tableRows === right[j-1]!.tableRows)
      const sim = Math.max(
        correspondingTable || (left[i-1]!.objectKey && left[i-1]!.objectKey === right[j-1]!.objectKey) ? PAIR_THRESHOLD : 0,
        similarity(leftWords[i - 1]!, rightWords[j - 1]!),
      )
      if (sim >= PAIR_THRESHOLD && previous[j - 1]! + sim > best) {
        best = previous[j - 1]! + sim
        from = -3
      }
      current[j] = best
      paired[i * (m + 1) + j] = from
    }
    ;[previous, current] = [current, previous]
  }
  let i = n
  let j = m
  const region: Aligned<T>[] = []
  while (i > 0 || j > 0) {
    const from = i > 0 && j > 0 ? paired[i * (m + 1) + j]! : -1
    if (from === -3) {
      region.push({ kind: 'pair', left: left[i - 1]!, right: right[j - 1]! })
      i--
      j--
    } else if (from === -2) {
      region.push({ kind: 'added', right: right[j - 1]! })
      j--
    } else if (i > 0) {
      region.push({ kind: 'removed', left: left[i - 1]! })
      i--
    } else {
      region.push({ kind: 'added', right: right[j - 1]! })
      j--
    }
  }
  region.reverse()
  return region
}

/** the share of words two texts have in common, 0 to 1 */
function similarity(left: number[], right: number[]): number {
  const n = left.length
  const m = right.length
  if (!n && !m) return 1
  if (!n || !m || (2 * Math.min(n, m)) / (n + m) < PAIR_THRESHOLD) return 0
  let prefix = 0
  while (prefix < n && prefix < m && left[prefix] === right[prefix]) prefix++
  let tail = 0
  while (n - tail > prefix && m - tail > prefix && left[n - tail - 1] === right[m - tail - 1])
    tail++
  const height = n - prefix - tail
  const width = m - prefix - tail
  if (height * width > 4_000_000)
    throw new Error('This comparison region exceeds the alignment budget.')
  let previous = new Uint32Array(width + 1)
  let current = new Uint32Array(width + 1)
  for (let i = 0; i < height; i++) {
    for (let j = 1; j <= width; j++)
      current[j] =
        left[prefix + i] === right[prefix + j - 1]
          ? previous[j - 1]! + 1
          : Math.max(previous[j]!, current[j - 1]!)
    ;[previous, current] = [current, previous]
  }
  return (2 * (prefix + tail + previous[width]!)) / (n + m)
}

function tokenIds(rules: Rules): (tokens: Token[]) => number[] {
  const dictionary = new Map<string, number>()
  return (tokens) =>
    tokens.map((token) => {
      let key = token.text
      if (rules.ignoreWhitespace) key = key.replace(/\s+/g, ' ')
      if (rules.ignoreCase) key = key.toLowerCase()
      let id = dictionary.get(key)
      if (id === undefined) {
        id = dictionary.size
        dictionary.set(key, id)
      }
      return id
    })
}

/** the pieces of a changed paragraph: what stays, what was deleted, what was added */
function paragraphChunks(
  leftRuns: Run[],
  rightRuns: Run[],
  granularity: CompareGranularity,
  rules: Rules,
): Chunk[] {
  const leftText = leftRuns.map((r) => r.text).join('')
  const rightText = rightRuns.map((r) => r.text).join('')
  const leftTokens = tokenize(leftText, granularity)
  const rightTokens = tokenize(rightText, granularity)
  const ids = tokenIds(rules)
  const pairs = lcsPairs(ids(leftTokens), ids(rightTokens), (a, b) => a === b)

  type Op =
    { kind: 'eq'; l: Token; r: Token } | { kind: 'del'; l: Token } | { kind: 'ins'; r: Token }
  const ops: Op[] = []
  let li = 0
  let ri = 0
  for (const [l, r] of pairs) {
    while (li < l) ops.push({ kind: 'del', l: leftTokens[li++]! })
    while (ri < r) ops.push({ kind: 'ins', r: rightTokens[ri++]! })
    ops.push({ kind: 'eq', l: leftTokens[l]!, r: rightTokens[r]! })
    li = l + 1
    ri = r + 1
  }
  while (li < leftTokens.length) ops.push({ kind: 'del', l: leftTokens[li++]! })
  while (ri < rightTokens.length) ops.push({ kind: 'ins', r: rightTokens[ri++]! })

  const styles = new WeakMap<Run, string>()
  const leftStarts = runStarts(leftRuns)
  const rightStarts = runStarts(rightRuns)
  const chunks: Chunk[] = []
  let keepLeft: [number, number] | null = null
  let keepRight: [number, number] | null = null
  const flush = (): void => {
    if (keepLeft && keepRight) chunks.push({ kind: 'keep', left: keepLeft, right: keepRight })
    keepLeft = null
    keepRight = null
  }
  for (const op of ops) {
    if (op.kind === 'del') {
      // a whitespace run the caller asked to ignore is not a difference
      if (rules.ignoreWhitespace && !op.l.text.trim()) continue
      flush()
      chunks.push({ kind: 'del', left: [op.l.start, op.l.end] })
      continue
    }
    if (op.kind === 'ins') {
      flush()
      const kind = rules.ignoreWhitespace && !op.r.text.trim() ? 'keep' : 'ins'
      chunks.push({ kind, right: [op.r.start, op.r.end] })
      continue
    }
    const styled =
      !rules.ignoreFormatting &&
      styleOf(leftRuns, leftStarts, op.l, styles) !== styleOf(rightRuns, rightStarts, op.r, styles)
    if (styled) {
      flush()
      chunks.push({ kind: 'del', left: [op.l.start, op.l.end] })
      chunks.push({ kind: 'ins', right: [op.r.start, op.r.end] })
      continue
    }
    if (keepLeft && keepRight) {
      keepLeft = [keepLeft[0], op.l.end]
      keepRight = [keepRight[0], op.r.end]
    } else {
      keepLeft = [op.l.start, op.l.end]
      keepRight = [op.r.start, op.r.end]
    }
  }
  flush()
  return mergeChunks(chunks)
}

/** neighbouring deletions (or insertions) become one revision region */
function mergeChunks(chunks: Chunk[]): Chunk[] {
  const out: Chunk[] = []
  for (const chunk of chunks) {
    const last = out[out.length - 1]
    if (last && last.kind === chunk.kind && chunk.kind !== 'keep') {
      const lastRange = chunk.kind === 'del' ? last.left! : last.right!
      const range = chunk.kind === 'del' ? chunk.left! : chunk.right!
      if (lastRange[1] === range[0]) {
        lastRange[1] = range[1]
        continue
      }
    }
    out.push({ ...chunk })
  }
  return out
}

function hasRevision(chunks: Chunk[]): boolean {
  return chunks.some((c) => c.kind !== 'keep')
}

/** words (or characters) and the whitespace between them */
let graphemes: Intl.Segmenter | undefined
let words: Intl.Segmenter | undefined
const unspacedScript = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Thai}\p{Script=Lao}\p{Script=Khmer}\p{Script=Myanmar}]/u
function wordSegments(text: string) {
  words ??= new Intl.Segmenter(undefined, { granularity: 'word' })
  return words.segment(text)
}
function isMovePassage(text: string) {
  if (!unspacedScript.test(text)) return text.split(/\s+/).length >= 4
  let count = 0
  for (const word of wordSegments(text)) if (word.isWordLike && ++count === 4) return true
  return false
}
function tokenize(text: string, granularity: CompareGranularity): Token[] {
  const out: Token[] = []
  for (const m of text.matchAll(/\S+|\s+/g)) {
    if (!m[0].trim() || (granularity === 'word' && !unspacedScript.test(m[0]))) {
      out.push({ text: m[0], start: m.index, end: m.index + m[0].length })
      continue
    }
    const segments = granularity === 'word' ? wordSegments(m[0]) :
      (graphemes ??= new Intl.Segmenter(undefined, { granularity: 'grapheme' })).segment(m[0])
    for (const { segment, index } of segments) {
      const start = m.index + index
      out.push({ text: segment, start, end: start + segment.length })
    }
  }
  return out
}

/** the longest common subsequence of two sequences, as index pairs */
function lcsPairs<T>(
  a: readonly T[],
  b: readonly T[],
  eq: (x: T, y: T) => boolean,
): Array<[number, number]> {
  const n = a.length
  const m = b.length
  const out: Array<[number, number]> = []
  let prefix = 0
  while (prefix < n && prefix < m && eq(a[prefix]!, b[prefix]!)) {
    out.push([prefix, prefix])
    prefix++
  }
  let tail = 0
  while (tail < n - prefix && tail < m - prefix && eq(a[n - tail - 1]!, b[m - tail - 1]!)) tail++
  const height = n - prefix - tail
  const width = m - prefix - tail
  if (height * width > 4_000_000)
    throw new Error('This comparison region exceeds the alignment budget.')
  if (height && width) {
    const stride = width + 1
    const table = new Uint32Array((height + 1) * stride)
    for (let i = height - 1; i >= 0; i--) {
      for (let j = width - 1; j >= 0; j--) {
        const pos = i * stride + j
        table[pos] = eq(a[prefix + i]!, b[prefix + j]!)
          ? table[pos + stride + 1]! + 1
          : Math.max(table[pos + stride]!, table[pos + 1]!)
      }
    }
    let i = 0
    let j = 0
    while (i < height && j < width) {
      const pos = i * stride + j
      if (eq(a[prefix + i]!, b[prefix + j]!)) out.push([prefix + i++, prefix + j++])
      else if (table[pos + stride]! >= table[pos + 1]!) i++
      else j++
    }
  }
  for (let k = tail; k > 0; k--) out.push([n - k, m - k])
  return out
}

/** two texts are the same when the ignored differences are set aside */
function textEqual(a: string, b: string, rules: Rules): boolean {
  return comparisonTextKey(a, rules) === comparisonTextKey(b, rules)
}

export function comparisonTextKey(text: string, rules: Pick<Rules, 'ignoreCase' | 'ignoreWhitespace'>) {
  const spaced = rules.ignoreWhitespace ? text.replace(/\s+/g, ' ').trim() : text
  return rules.ignoreCase ? spaced.toLowerCase() : spaced
}

/** the runs covering a char range of the paragraph text */
function sliceRuns(runs: Run[], start: number, end: number): Run[] {
  const out: Run[] = []
  let pos = 0
  for (const run of runs) {
    const runStart = pos
    const runEnd = pos + run.text.length
    pos = runEnd
    if (runEnd <= start || runStart >= end) continue
    const from = Math.max(start, runStart)
    const to = Math.min(end, runEnd)
    const text = run.text.slice(from - runStart, to - runStart)
    if (!text) continue
    out.push({ ...run, text })
  }
  return out
}

/** the char offset each run starts at */
function runStarts(runs: Run[]): number[] {
  const out: number[] = []
  let pos = 0
  for (const run of runs) {
    out.push(pos)
    pos += run.text.length
  }
  return out
}

/** the formatting of the run a token starts in */
function styleOf(runs: Run[], starts: number[], token: Token, cache: WeakMap<Run, string>): string {
  const index = runIndexAt(starts, token.start)
  const run = index >= 0 ? runs[index] : undefined
  if (!run) return ''
  const cached = cache.get(run)
  if (cached !== undefined) return cached
  const style = JSON.stringify([
    run.styleId ?? null,
    run.bold ?? false,
    run.italic ?? false,
    run.underline ?? false,
    run.strike ?? false,
    run.color ?? null,
    run.sizeHalfPoints ?? null,
    run.font ?? null,
    run.fontAscii ?? null,
    run.highlight ?? null,
    run.shading ?? null,
    run.vertAlign ?? null,
    run.caps ?? null,
    run.vanish ?? false,
    run.charSpacingTwips ?? null,
    run.charScalePct ?? null,
    run.rtl ?? false,
    run.link?.href ?? null,
    run.link?.externalTarget ?? null,
    run.link?.anchor ?? null,
    run.link?.history ?? null,
    run.link?.docLocation ?? null,
    run.link?.targetFrame ?? null,
    run.link?.tooltip ?? null,
  ])
  cache.set(run, style)
  return style
}

/** the run that holds a char offset */
function runIndexAt(starts: number[], offset: number): number {
  let lo = 0
  let hi = starts.length - 1
  let ans = -1
  while (lo <= hi) {
    const mid = (lo + hi) >> 1
    if (starts[mid]! <= offset) {
      ans = mid
      lo = mid + 1
    } else hi = mid - 1
  }
  return ans
}

/** the block as the generator wants it, with the given runs */
function generatedFrom(block: Block, runs: Run[]): GeneratedBlock {
  const type: GeneratedBlock['type'] =
    block.type === 'heading' ? 'heading' : block.type === 'listItem' ? 'listItem' : 'paragraph'
  return {
    type,
    ...(block.level !== undefined ? { level: block.level } : {}),
    ...(block.styleId !== undefined ? { styleId: block.styleId } : {}),
    ...(block.list ? { list: block.list } : {}),
    ...(block.format ? { format: block.format } : {}),
    ...(block.rawPPr !== undefined ? { rawPPr: block.rawPPr } : {}),
    ...(block.bookmarks ? { bookmarks: block.bookmarks } : {}),
    ...(block.hiddenBookmarks ? { hiddenBookmarks: block.hiddenBookmarks } : {}),
    ...(block.commentStarts ? { commentStarts: block.commentStarts } : {}),
    ...(block.commentEnds ? { commentEnds: block.commentEnds } : {}),
    runs,
  }
}

/** an unchanged block: the original bytes, untouched */
function originalPassthrough(block: Block): SaveBlock {
  if (block.docxIndex !== null) return { kind: 'original', docxIndex: block.docxIndex }
  return { kind: 'generated', block: generatedFrom(block, block.runs ?? []) }
}

/** Diff text on either side of a retained drawing or native note reference. */
function textAroundObjects(runs: Run[]): Array<{ runs: Run[]; object?: Run }> {
  const groups: Array<{ runs: Run[]; object?: Run }> = []
  let text: Run[] = []
  for (const run of runs) {
    if (run.image || run.noteRef) {
      if (run.image && run.text) text.push({ ...run, image: undefined })
      groups.push({ runs: text, object: run.noteRef ? run : { ...run, text: '' } })
      text = []
    } else text.push(run)
  }
  groups.push({ runs: text })
  return groups
}

function tableResourceRuns(table: TableModel): Run[] {
  return table.rows.flatMap(row => row.flatMap(cell => [
    ...(cell.richParas?.flatMap(p => p.runs.filter(r => r.link || r.image)) ?? []),
    ...(cell.nestedTables?.flatMap(tableResourceRuns) ?? []),
  ]))
}

function linkDestinations(runs: Run[]): string {
  return JSON.stringify(runs.flatMap(run => run.link ? [[run.link.href, run.link.externalTarget ?? null]] : []))
}

function importOriginalRun(run: Run): Run {
  if (!run.link?.rId) return run
  if (!run.link.externalTarget) unsupported()
  return { ...run, link: { ...run.link, rId: undefined } }
}

function sameInlinePictures(left: Run[], right: Run[]): boolean {
  const a = left.flatMap((run) => (run.image ? [run.image] : []))
  const b = right.flatMap((run) => (run.image ? [run.image] : []))
  return (
    a.length === b.length &&
    a.every((image, i) => image.dataUrl === b[i]!.dataUrl && image.xml === b[i]!.xml)
  )
}

function unsupported(): never {
  throw new Error('Unsupported DOCX comparison object or reference in a changed paragraph.')
}

function childElements(xml: string) {
  return splitXmlChildren(xml.slice(xml.indexOf('>') + 1, xml.lastIndexOf('</')))
}

/** A text diff cannot represent fields, range endpoints, or other zero-width children. */
function assertComparableParagraph(block: Partial<Block>, allowNoteReferences = false, retainedSection?: { start: number; end: number }): void {
  let xml = block.originalXml
  if (!xml) return
  if (retainedSection) xml = xml.slice(0, retainedSection.start) + xml.slice(retainedSection.end)
  if (
    !/^<w:p[\s/>]/.test(xml) ||
    /<w:(?:sectPr|pPrChange|rPrChange)\b/.test(xml)
  )
    unsupported()
  for (const child of childElements(xml)) {
    if (child.name === 'w:pPr') continue
    if (allowNoteReferences && ['w:commentRangeStart', 'w:commentRangeEnd'].includes(child.name)) continue
    const runs = child.name === 'w:hyperlink' ? childElements(child.xml) : [child]
    if (child.name === 'w:hyperlink' && /<w:drawing\b/.test(xml)) unsupported()
    for (const run of runs) {
      if (run.name !== 'w:r') unsupported()
      for (const inner of childElements(run.xml)) {
        if (allowNoteReferences && inner.name === 'w:commentReference') continue
        if (allowNoteReferences && /^<w:(?:footnote|endnote)Reference\s+w:id\s*=\s*(["'])\d+\1\s*\/>$/.test(inner.xml)) continue
        if (!['w:rPr', 'w:t', 'w:tab', 'w:br', 'w:drawing'].includes(inner.name)) unsupported()
      }
    }
  }
  const drawings = xml.match(/<w:drawing\b/g)?.length ?? 0
  const resolved =
    block.type === 'image' && block.imageDataUrl
      ? 1
      : (block.runs?.filter((run) => run.image).length ?? 0)
  const otherXml = xml.replace(/<w:hyperlink\b[^>]*>/g, (tag) =>
    tag.replace(/\br:id\s*=\s*(?:"[^"]*"|'[^']*')/g, ''),
  )
  if (drawings !== resolved || /\br:(?!embed=)[\w.-]+\s*=/.test(otherXml)) unsupported()
}

function wholeBlock(
  block: Block,
  kind: 'ins' | 'del',
  author: string,
  date: string,
  ids: RevisionIds,
  source: ParsedDocFull,
): SaveBlock {
  assertComparableParagraph(block)
  const revision = { kind, author, date, id: ids.take() }
  const xml = block.originalXml ?? ''
  if (!/<w:drawing\b/.test(xml)) {
    if (!block.runs) unsupported()
    const mark = { author, date, id: ids.take() }
    return {
      kind: 'generated',
      block: generatedFrom(
        block,
        block.runs.map((run) => ({
          ...(kind === 'del' ? importOriginalRun(run) : run),
          [kind]: mark,
        })),
      ),
      revision,
    }
  }

  const attrs = `w:id="${ids.take()}" w:author="${escapeXmlAttr(author)}" w:date="${escapeXmlAttr(date)}"`
  const children = childElements(xml)
  const props = children.find((child) => child.name === 'w:pPr')?.xml ?? ''
  const runs = children
    .filter((child) => child.name === 'w:r')
    .map((child) => child.xml)
    .join('')
  const markedRuns = kind === 'del' ? runs.replace(/(<\/?w:)t(?=[\s/>])/g, '$1delText') : runs
  let opening = xml.slice(0, xml.indexOf('>') + 1)
  let tracked = `${props}<w:${kind} ${attrs}>${markedRuns}</w:${kind}>`
  if (kind === 'ins') return { kind: 'xml', xml: opening + tracked + '</w:p>', revision }

  // The save pipeline retargets one blip per XML block. It resets the crop on
  // image replacement, so only use it when that would preserve the drawing.
  if (
    (xml.match(/<a:blip\b/g) ?? []).length !== 1 ||
    (xml.match(/\br:embed=/g) ?? []).length !== 1 ||
    !/<a:blip\b[^>]*\br:embed="[^"]+"/.test(xml) ||
    !/<wp:inline\b/.test(xml) ||
    /<a:srcRect\b|<a:fillRect\s+[^/]|:svgBlip\b/.test(xml)
  )
    unsupported()
  const url = block.imageDataUrl ?? block.runs?.find((run) => run.image)?.image?.dataUrl
  const picture = /^data:(image\/(?:png|jpeg|gif));base64,([A-Za-z0-9+/]+=*)$/.exec(url ?? '')
  if (!picture) unsupported()
  // The imported fragment may rely on declarations from its own document root.
  const root = source.internal.documentXml.match(/<w:document\b[^>]*>/)?.[0] ?? ''
  const namespaces = [...root.matchAll(/\s(xmlns:[\w.-]+)=(?:"[^"]*"|'[^']*')/g)]
    .filter((match) => !opening.includes(match[1] + '='))
    .map((match) => match[0])
    .join('')
  opening = opening.slice(0, -1).replace(/\s+w14:(?:paraId|textId)="[^"]*"/g, '') + namespaces + '>'
  tracked = tracked.replace(
    /(<wp:docPr\b[^>]*\sid=")\d+(")/g,
    (_, before, after) => before + ids.take() + after,
  )
  return {
    kind: 'xml',
    xml: opening + tracked + '</w:p>',
    revision,
    replaceImage: { mime: picture[1] as NewImage['mime'], base64: picture[2]! },
  }
}

/**
 * Revision ids are unique across the document: they start above every id the
 * revised document already uses, so the redline never repeats one.
 */
class RevisionIds {
  private next: number
  private names = new Set<string>()

  constructor(parts: string[]) {
    let max = 0
    for (const xml of parts) {
      for (const m of xml.matchAll(/<w:move(?:From|To)RangeStart\b[^>]*?\sw:name=["'](move\d+)["']/g)) this.names.add(m[1]!)
      for (const m of xml.matchAll(/(?:\bw:id|<wp:docPr\b[^>]*?\sid)\s*=\s*["'](\d+)["']/g)) {
        max = Math.max(max, parseInt(m[1]!, 10))
      }
    }
    this.next = Math.max(9001, max + 1)
  }

  take(): string {
    return String(this.next++)
  }

  moveName() {
    let name: string
    do { name = 'move' + this.take() } while (this.names.has(name))
    return name
  }
}
