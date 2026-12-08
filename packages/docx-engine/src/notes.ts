// Modified by TandemFolio contributors for Word note round trips. See docs/migration/provenance.md.
import { decodedTextOf, paragraphSlices, patchParagraphTexts } from './text-patch'
import { inlineRunsXml } from './generate'
import { applyHeaderFooterDecisions, storyRevisionSpans, type HeaderFooterRevision } from './header-footer-review'
import { decodeEntities } from './parse-xml-text'
import type { NoteInfo, NoteRun, ParsedDoc } from './types'
import { escapeXmlAttr, escapeXmlText } from './xml-utils'

/**
 * Footnotes / endnotes part handling (word/footnotes.xml, word/endnotes.xml).
 *
 * Both parts share one schema: a list of w:footnote / w:endnote elements.
 * Entries carrying a w:type attribute (separator, continuationSeparator, ...)
 * are structural and must be preserved; only typeless entries are real notes.
 */

export type NoteKind = 'footnote' | 'endnote'

const ROOT: Record<NoteKind, string> = { footnote: 'w:footnotes', endnote: 'w:endnotes' }
const ENTRY: Record<NoteKind, string> = { footnote: 'w:footnote', endnote: 'w:endnote' }

/** A package's ids and the order of entries in its notes part are not display numbers. */
export function comparisonNotes(doc: Pick<ParsedDoc, 'blocks' | 'footnotes' | 'endnotes'>) {
  const numbers = new Map<string, number>()
  const ordered: Record<NoteKind, NoteInfo[]> = { footnote: [], endnote: [] }
  const byId = {
    footnote: new Map(doc.footnotes.map(n => [n.id, n])),
    endnote: new Map(doc.endnotes.map(n => [n.id, n])),
  }
  function visit(kind: NoteKind, id: string) {
    const note = byId[kind].get(id)
    const key = kind + ':' + id
    if (note && !numbers.has(key)) numbers.set(key, ordered[kind].push(note))
    return id
  }
  if (doc.footnotes.length || doc.endnotes.length)
    for (const b of doc.blocks) mapNoteReferences(b.originalXml ?? '', visit)
  for (const kind of ['footnote', 'endnote'] as const)
    for (const id of byId[kind].keys()) visit(kind, id)
  return { ...ordered, numbers }
}

export function mapNoteReferences(xml: string, map: (kind: NoteKind, id: string) => string) {
  if (!xml.includes('noteReference')) return xml
  return xml.replace(/<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<w:(footnote|endnote)Reference\b(?:[^>"']|"[^"]*"|'[^']*')*>/g,
    (tag, kind: NoteKind | undefined) => kind ? tag.replace(/(\sw:id\s*=\s*)(["'])(\d+)\2/, (_m: string, attr: string, _q: string, id: string) =>
      attr + '"' + map(kind, id) + '"') : tag)
}

export const NOTE_PART_PATH: Record<NoteKind, string> = {
  footnote: 'word/footnotes.xml',
  endnote: 'word/endnotes.xml',
}

export const NOTE_REL_TYPE: Record<NoteKind, string> = {
  footnote: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes',
  endnote: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes',
}

export const NOTE_CONTENT_TYPE: Record<NoteKind, string> = {
  footnote: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
  endnote: 'application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml',
}

const RELATIONSHIP_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NOTE_NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  `xmlns:r="${RELATIONSHIP_NS}"`

/**
 * Root attributes for a regenerated part. Entries are spliced back in as original bytes, so
 * the root has to keep declaring whatever prefixes those bytes use: Word puts w14:paraId on
 * every paragraph it writes, and a literal namespace list leaves that prefix unbound.
 *
 * `required` lists namespaces the rebuild itself emits (e.g. w14 on rebuilt comments): they
 * are appended when the reused original root does not declare them, since an original from
 * a non-Word producer may bind fewer prefixes than our generated markup uses.
 */
export function rootAttributes(
  originalXml: string | null,
  rootTag: string,
  fallback: string,
  required: Record<string, string> = {},
): string {
  const attrs = originalXml
    ? new RegExp(`<${rootTag}\\b([^>]*?)/?>`).exec(originalXml)?.[1]?.trim()
    : undefined
  const base = attrs && attrs.includes('xmlns:') ? attrs : fallback
  const missing = Object.entries(required)
    .filter(([prefix]) => !new RegExp(`(?:^|\\s)xmlns:${prefix}\\s*=`).test(base))
    .map(([prefix, uri]) => ` xmlns:${prefix}="${uri}"`)
    .join('')
  return base + missing
}

/** real notes (separator entries excluded), in file order */
export function parseNotesXml(xml: string, kind: NoteKind): NoteInfo[] {
  return noteEntriesOf(xml, kind)
    .filter((entry) => !entry.structural)
    .map(({ id, text, xml: entryXml }) => {
      const richParas = noteRichParas(entryXml)
      const hasFormat = richParas.some((paras) =>
        paras.some(
          (r) =>
            r.bold ||
            r.italic ||
            r.underline ||
            r.strike ||
            r.color ||
            r.sizeHalfPoints ||
            r.caps ||
            r.font ||
            r.fontAscii,
        ),
      )
      const styleId = /<w:pStyle w:val="([^"]+)"/.exec(entryXml)?.[1]
      const spacing = noteDirectSpacing(entryXml)
      // Word draws the entry number only where a self-reference mark run exists
      // (empty-body notes keep their line but show no numeral — Word probe 2026-09-01)
      const noRefMark = !/<w:footnoteRef\/>|<w:endnoteRef\/>/.test(entryXml)
      return {
        id,
        text,
        ...(/<w:(?:ins|del)\b/.test(entryXml) ? { revisionXml: entryXml } : {}),
        ...(hasFormat ? { richParas } : {}),
        ...(styleId ? { styleId } : {}),
        ...(spacing ? { spacing } : {}),
        ...(noRefMark ? { noRefMark: true as const } : {}),
      }
    })
}

/** direct w:spacing attrs of the first note paragraph (they override the style chain) */
function noteDirectSpacing(entryXml: string): NoteInfo['spacing'] {
  const pPr = /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(entryXml)?.[0]
  const sp = pPr && /<w:spacing [^>]*\/>/.exec(pPr)?.[0]
  if (!sp) return undefined
  const num = (attr: string): number | undefined => {
    const v = new RegExp(`w:${attr}="(-?\\d+)"`).exec(sp)?.[1]
    return v === undefined ? undefined : parseInt(v, 10)
  }
  const rule = /w:lineRule="(auto|atLeast|exact)"/.exec(sp)?.[1] as
    'auto' | 'atLeast' | 'exact' | undefined
  const before = num('before')
  const after = num('after')
  const line = num('line')
  if (before === undefined && after === undefined && line === undefined) return undefined
  return {
    ...(before !== undefined ? { beforeTwips: before } : {}),
    ...(after !== undefined ? { afterTwips: after } : {}),
    ...(line !== undefined ? { lineRawTwips: line, lineRule: rule ?? 'auto' } : {}),
  }
}

/** Display runs per paragraph (bold/italic/underline/strike, color, size); the footnote self-reference mark run is skipped */
function noteRichParas(entryXml: string): NoteRun[][] {
  const out: NoteRun[][] = []
  const flag = (rPr: string, tag: string) => {
    const element = new RegExp(`<w:${tag}(?=[\\s/>])[^>]*>`).exec(rPr)?.[0]
    if (!element) return false
    return !['0', 'false', 'none', 'off'].includes(noteAttr(element, 'val')?.toLowerCase() ?? '')
  }
  for (const paragraph of paragraphSlices(entryXml)) {
    const runs: NoteRun[] = []
    const rRe = /<w:r(?:\s[^>]*)?>([\s\S]*?)<\/w:r>/g
    let r: RegExpExecArray | null
    while ((r = rRe.exec(paragraph.xml)) !== null) {
      const inner = r[1]
      if (/<w:footnoteRef\/>|<w:endnoteRef\/>/.test(inner)) continue
      const text = decodedTextOf(inner)
      if (!text) continue
      const rPr = /<w:rPr>[\s\S]*?<\/w:rPr>/.exec(inner)?.[0] ?? ''
      const run: NoteRun = { text }
      const fonts = /<w:rFonts\b[^>]*>/.exec(rPr)?.[0]
      if (fonts) {
        const ascii = noteAttr(fonts, 'ascii') ?? noteAttr(fonts, 'hAnsi')
        const eastAsia = noteAttr(fonts, 'eastAsia')
        if (ascii) run.fontAscii = decodeEntities(ascii)
        if (eastAsia) run.font = decodeEntities(eastAsia)
      }
      if (flag(rPr, 'b')) run.bold = true
      if (flag(rPr, 'i')) run.italic = true
      // w:u is not a boolean prop: underline needs an explicit non-"none" w:val
      const uVal = /<w:u\s[^>]*w:val="([^"]*)"/.exec(rPr)?.[1]
      if (uVal && uVal !== 'none') run.underline = true
      if (flag(rPr, 'strike')) run.strike = true
      const color = /<w:color [^>]*w:val="([0-9A-Fa-f]{6})"/.exec(rPr)?.[1]
      if (color) run.color = color.toUpperCase()
      const sz = /<w:sz [^>]*w:val="(\d+)"/.exec(rPr)?.[1]
      if (sz) run.sizeHalfPoints = parseInt(sz, 10)
      if (flag(rPr, 'caps')) run.caps = 'all'
      else if (flag(rPr, 'smallCaps')) run.caps = 'small'
      runs.push(run)
    }
    out.push(runs)
  }
  // Strip the first paragraph's leading space (spacer after the self-reference
  // mark); a spacer that was its own run empties out and is dropped entirely
  if (out[0]?.[0]) {
    out[0][0].text = out[0][0].text.replace(/^\s+/, '')
    if (out[0][0].text === '') out[0].shift()
  }
  return out
}

function noteAttr(attrs: string, name: string): string | undefined {
  return new RegExp(`(?:^|\\s)w:${name}\\s*=\\s*(["'])(.*?)\\1`).exec(attrs)?.[2]
}

/** Read structural and ordinary entries separately so editing one preserves its neighbours. */
export function noteEntriesOf(xml: string, kind: NoteKind) {
  const out: { id: string; text: string; xml: string; at: number; structural: boolean }[] = []
  const entry = ENTRY[kind]
  const re = new RegExp(
    `<${entry}(?=[\\s/>])((?:"[^"]*"|'[^']*'|[^"'<>])*?)(?:/>|>([\\s\\S]*?)</${entry}>)`,
    'g',
  )
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    const attrs = m[1]
    const id = noteAttr(attrs, 'id')
    const type = noteAttr(attrs, 'type')
    const structural = !!type && type !== 'normal'
    if (!id && !structural) continue
    const paras = paragraphSlices(m[2] ?? '').map((paragraph) => decodedTextOf(paragraph.xml))
    // the first paragraph starts with the self-reference mark + a spacer
    if (paras.length > 0) paras[0] = paras[0].replace(/^\s+/, '')
    out.push({ id: id ?? '', text: paras.join('\n'), xml: m[0], at: m.index, structural })
  }
  return out
}

export function noteRevisions(notes: NoteInfo[], kind: NoteKind): HeaderFooterRevision[] {
  return notes.flatMap(note => {
    if (!note.revisionXml) return []
    const spans = storyRevisionSpans(note.revisionXml)
    if (new Set(spans.map(span => span.id)).size !== spans.length) return []
    return spans.map(({ id, kind: change, author, date }) => ({
      part: NOTE_PART_PATH[kind], slots: [], noteId: note.id, id, kind: change, author, date,
    }))
  })
}

export function reviewedNotes(notes: NoteInfo[], kind: NoteKind, review: HeaderFooterRevision[] | null) {
  const choices = review?.filter(r => r.part === NOTE_PART_PATH[kind] && r.decision)
  if (!choices?.length) return notes
  return notes.map(note => {
    if (!note.revisionXml) return note
    const records = choices.filter(r => r.noteId === note.id)
    if (!records.length) return note
    const xml = applyHeaderFooterDecisions(note.revisionXml, records)
    return parseNotesXml(xml, kind)[0] ?? note
  })
}

/** Splice reviewed entries into the existing part, preserving separators and untouched XML. */
export function mapNoteEntries(xml: string, kind: NoteKind, rewrite: (entry: ReturnType<typeof noteEntriesOf>[number], index: number) => string) {
  let cursor = 0, out = '', index = 0
  for (const entry of noteEntriesOf(xml, kind)) {
    if (entry.structural) continue
    out += xml.slice(cursor, entry.at) + rewrite(entry, index++)
    cursor = entry.at + entry.xml.length
  }
  return out + xml.slice(cursor)
}

/** default separator entries required by Word when the part is created fresh */
function separatorEntries(kind: NoteKind): string {
  const entry = ENTRY[kind]
  return (
    `<${entry} w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></${entry}>` +
    `<${entry} w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></${entry}>`
  )
}

function noteEntryXml(
  kind: NoteKind,
  note: NoteInfo,
  allocateLink?: (href: string) => string,
): string {
  const entry = ENTRY[kind]
  const refTag = kind === 'footnote' ? 'w:footnoteRef' : 'w:endnoteRef'
  if (note.richParas?.length) {
    // rich rebuild (P17): runs keep their measured size/font, the reference
    // mark + spacer shrink to the first run's size, and the paragraph pins
    // single spacing — a note rendered from measured source content must not
    // inflate past its source area via template docDefaults (after=120,
    // line=276) or a body-sized marker run
    const paras = note.richParas.map((runs, i) => {
      const sz = runs[0]?.sizeHalfPoints
      const szXml = sz ? `<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/>` : ''
      const refRun =
        i === 0
          ? `<w:r><w:rPr><w:vertAlign w:val="superscript"/>${szXml}</w:rPr><${refTag}/></w:r>` +
            `<w:r>${sz ? `<w:rPr>${szXml}</w:rPr>` : ''}<w:t xml:space="preserve"> </w:t></w:r>`
          : ''
      const pPr = '<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
      const noteRuns = runs.map((run) => {
        if (!run.font && !run.fontAscii) return run
        // Notes specify independent script slots. Leave unspecified fonts inherited.
        const latin = run.fontAscii
          ? ` w:ascii="${escapeXmlAttr(run.fontAscii)}" w:hAnsi="${escapeXmlAttr(run.fontAscii)}"`
          : ''
        const eastAsia = run.font ? ` w:eastAsia="${escapeXmlAttr(run.font)}"` : ''
        return { ...run, rawRPr: `<w:rPr><w:rFonts${latin}${eastAsia}/></w:rPr>` }
      })
      return `<w:p>${pPr}${refRun}${inlineRunsXml(noteRuns, allocateLink)}</w:p>`
    })
    return `<${entry} w:id="${escapeXmlAttr(note.id)}">${paras.join('')}</${entry}>`
  }
  const paras = note.text.split('\n').map((line, i) => {
    // OOXML convention: the note body starts with the self-reference mark
    const refRun =
      i === 0
        ? `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><${refTag}/></w:r>` +
          '<w:r><w:t xml:space="preserve"> </w:t></w:r>'
        : ''
    const textRun =
      line === '' ? '' : `<w:r><w:t xml:space="preserve">${escapeXmlText(line)}</w:t></w:r>`
    return `<w:p>${refRun}${textRun}</w:p>`
  })
  return `<${entry} w:id="${escapeXmlAttr(note.id)}">${paras.join('')}</${entry}>`
}

/**
 * Regenerate the notes part from the full desired list. Structural entries
 * (separator/continuation) from the original part are kept byte-identical;
 * when there is no original part, standard separators are created.
 * Surgical: existing entries whose text is unchanged keep their original bytes (inline
 * formatting, images, and hyperlinks are preserved); entries with changed text first try
 * an in-paragraph w:t-level patch (formatting still preserved), and only fall back to a
 * plain-text rebuild when patching fails (paragraph count changed, etc.).
 */
export function buildNotesXml(
  kind: NoteKind,
  notes: NoteInfo[],
  originalXml: string | null,
  allocateLink?: (href: string) => string,
  authoredContent?: ReadonlyMap<string, string>,
): string {
  let structural = ''
  const originals = new Map<string, { text: string; xml: string }>()
  if (originalXml) {
    for (const entry of noteEntriesOf(originalXml, kind)) {
      if (entry.structural) structural += entry.xml
      else originals.set(entry.id, entry)
    }
  }
  if (!structural) structural = separatorEntries(kind)
  const body = notes
    .map((n) => {
      const authored = authoredContent?.get(n.id)
      if (authored !== undefined) {
        const marker = `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Ref/></w:r>` +
          '<w:r><w:t xml:space="preserve"> </w:t></w:r>'
        // The self-reference follows the first paragraph's properties, before any text.
        const start = /^(<w:p(?:\s[^>]*)?>)(<w:pPr(?:\s[^>]*)?(?:\/>|>[\s\S]*?<\/w:pPr>))?/.exec(authored)
        const inner = start ? start[0] + marker + authored.slice(start[0].length) : '<w:p>' + marker + '</w:p>' + authored
        return `<${ENTRY[kind]} w:id="${escapeXmlAttr(n.id)}">${inner}</${ENTRY[kind]}>`
      }
      const orig = originals.get(n.id)
      if (!orig) return noteEntryXml(kind, n, allocateLink)
      if (orig.text === n.text) return orig.xml
      const patched = patchParagraphTexts(orig.xml, n.text, {
        stripFirstParaLeadingSpace: true,
      })
      return patched ?? noteEntryXml(kind, n, allocateLink)
    })
    .join('')
  const required: Record<string, string> = {}
  if (/\br:(?:id|embed)=/.test(body)) required.r = RELATIONSHIP_NS
  if (body.includes('<wp:')) required.wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
  if (body.includes('<m:')) required.m = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
  const attrs = rootAttributes(originalXml, ROOT[kind], NOTE_NS, required)
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<${ROOT[kind]} ${attrs}>${structural}${body}</${ROOT[kind]}>`
  )
}

/** next free numeric note id (separator ids -1/0 and existing notes considered) */
export function nextNoteId(notes: NoteInfo[]): string {
  let max = 0
  for (const note of notes) {
    const n = parseInt(note.id, 10)
    if (Number.isFinite(n)) max = Math.max(max, n)
  }
  return String(max + 1)
}
