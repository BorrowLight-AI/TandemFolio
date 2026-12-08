// Modified by TandemFolio contributors for section-aware Word comparison and review.
import { clearRowRevision, xmlChildSlices } from './generate'
import { decodeEntities } from './parse-xml-text'
import { escapeXmlAttr, escapeXmlText, storyRevisionText } from './xml-utils'
import { sectionStoryRecord, type SectionReferenceRevision } from './section-reference-review'
import type { HfPartInfo, SectionInfo } from './types'

export type HeaderFooterSlot = {
  sectionIndex: number
  kind: 'header' | 'footer'
  variant: 'default' | 'first' | 'even'
  part: HfPartInfo
}

/** A linked-to-previous section inherits its story; visit each explicit reference. */
export function headerFooterSlots(sections: SectionInfo[], parts: Record<string, HfPartInfo> = {}) {
  const slots = new Map<string, HeaderFooterSlot>()
  sections.forEach((section, sectionIndex) => {
    for (const kind of ['header', 'footer'] as const) {
      for (const variant of ['default', 'first', 'even'] as const) {
        const id = section[`${kind}Refs`][variant]
        if (id && parts[id])
          slots.set(`${sectionIndex}/${kind}/${variant}`, {
            sectionIndex,
            kind,
            variant,
            part: parts[id],
          })
      }
    }
  })
  return slots
}

/** Compare explicit links at their section and page type, using the inherited story on either side. */
export function sectionStoryPairs(
  original: SectionInfo[], originalParts: Record<string, HfPartInfo> = {},
  revised: SectionInfo[], revisedParts: Record<string, HfPartInfo> = {},
) {
  const left = headerFooterSlots(original, originalParts), right = headerFooterSlots(revised, revisedParts)
  const previous = new Map<string, HfPartInfo>(), next = new Map<string, HfPartInfo>()
  const pairs = []
  for (let sectionIndex = 0; sectionIndex < Math.max(original.length, revised.length); sectionIndex++) {
    for (const kind of ['header', 'footer'] as const) for (const variant of ['default', 'first', 'even'] as const) {
      const type = `${kind}/${variant}`, key = `${sectionIndex}/${type}`
      const a = left.get(key), b = right.get(key)
      if (a) previous.set(type, a.part)
      if (b) next.set(type, b.part)
      if (!a && !b) continue
      const before = previous.get(type), after = next.get(type)
      pairs.push({ key, sectionIndex, kind, variant, before, after,
        beforeId: original[sectionIndex]?.[`${kind}Refs`][variant],
        afterId: revised[sectionIndex]?.[`${kind}Refs`][variant] })
    }
  }
  return pairs
}

export interface HeaderFooterRevision {
  part: string
  slots: string[]
  /** Footnote/endnote identities are local to their own part. */
  noteId?: string
  reference?: Pick<SectionReferenceRevision, 'through' | 'target'>
  kind: 'ins' | 'del'
  id: string
  author: string
  date?: string
  decision?: 'accept' | 'reject'
}

type StoryElement = ReturnType<typeof xmlChildSlices>[number]
type StoryBlock = StoryElement & { paragraphs?: StoryElement[] }
type StoryTable = { start: number; end: number; rows: number }

/** A complex field may keep its instruction or cached display across several paragraphs. */
export function storyBlocks(xml: string, parent: StoryElement): StoryBlock[] {
  const children = xmlChildSlices(xml, parent)
  if (!xml.includes('fldChar')) return children
  const blocks: StoryBlock[] = []
  let depth = 0
  let first = 0
  for (const [index, paragraph] of children.entries()) {
    if (!depth) first = index
    if (paragraph.name !== 'w:p') depth = 0
    else if (paragraph.xml.includes('fldChar')) {
      const runs = xmlChildSlices(xml, paragraph).flatMap(child =>
        child.name === 'w:ins' || child.name === 'w:del' ? xmlChildSlices(xml, child) : [child])
      for (const run of runs) {
        if (run.name !== 'w:r' || !run.xml.includes('fldChar')) continue
        for (const part of xmlChildSlices(xml, run)) {
          if (part.name !== 'w:fldChar') continue
          const type = wordAttribute(part.xml, 'fldCharType')
          if (type === 'begin') depth++
          else if (type === 'end' && depth) depth--
        }
      }
    }
    if (depth && index + 1 < children.length) continue
    if (first === index) blocks.push(paragraph)
    else {
      const paragraphs = children.slice(first, index + 1)
      if (depth || paragraphs.some(p => p.name !== 'w:p')) blocks.push(...paragraphs)
      else {
        const start = paragraphs[0]!
        blocks.push({ ...start, paragraphs, end: paragraph.end, xml: xml.slice(start.start, paragraph.end) })
      }
    }
  }
  return blocks
}

function wordAttribute(tag: string, name: string) {
  return new RegExp(`\\sw:${name}\\s*=\\s*(["'])(.*?)\\1`).exec(tag)?.[2]
}

/** Group field runs so a decision keeps the instruction, its cache and both delimiters together. */
export function storyRunGroups(
  children: Array<{ name: string; xml: string }>,
  continuation?: { depth: number },
): Array<{ raw: string; runs: string }> | undefined {
  const groups: Array<{ raw: string; runs: string }> = []
  const field: typeof groups = []
  let depth = continuation?.depth ?? 0
  for (const child of children) {
    const node = xmlChildSlices(child.xml)[0]!
    const parts = xmlChildSlices(child.xml, node)
    if (child.name === 'w:fldSimple') {
      const tag = child.xml.slice(0, node.contentStart)
      const instruction = wordAttribute(tag, 'instr')
      const contents = storyRunGroups(parts)
      if (!instruction || !contents) return
      const flags = ['fldLock', 'dirty']
        .map((name) => {
          const value = wordAttribute(tag, name)
          return value === undefined ? '' : ` w:${name}="${escapeXmlAttr(decodeEntities(value))}"`
        })
        .join('')
      // The instruction was escaped for an attribute. Use its XML text value in the run.
      const code = escapeXmlText(decodeEntities(instruction))
      const runs =
        `<w:r><w:fldChar w:fldCharType="begin"${flags}/></w:r><w:r><w:instrText xml:space="preserve">${code}</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
        contents.map(group => group.runs).join('') +
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
      const target = depth ? field : groups
      target.push({ raw: child.xml, runs })
      continue
    }
    if (
      child.name !== 'w:r' ||
      parts.some(
        (c) =>
          ![
            'w:rPr',
            'w:t',
            'w:delText',
            'w:br',
            'w:tab',
            'w:fldChar',
            'w:instrText',
            'w:delInstrText',
            'w:drawing',
            'w:footnoteRef',
            'w:endnoteRef',
          ].includes(c.name),
      )
    )
      return
    for (const drawing of parts.filter((c) => c.name === 'w:drawing')) {
      if (
        !/<pic:pic\b/.test(drawing.xml) ||
        !/<wp:(?:inline|anchor)\b/.test(drawing.xml) ||
        !/<a:blip\b[^>]*\sr:embed\s*=/.test(drawing.xml) ||
        /\sr:[\w.-]+\s*=/.test(
          drawing.xml.replace(/(<a:blip\b[^>]*?)\sr:embed\s*=\s*(?:"[^"]*"|'[^']*')/g, '$1'),
        )
      )
        return
    }
    const insideField = depth > 0
    for (const part of parts) {
      if (part.name === 'w:fldChar') {
        const type = wordAttribute(part.xml, 'fldCharType')
        if (type === 'begin') depth++
        else if (!depth || (type !== 'separate' && type !== 'end')) return
        else if (type === 'end') depth--
      } else if (!depth && (part.name === 'w:instrText' || part.name === 'w:delInstrText')) return
    }
    const run = { raw: child.xml, runs: child.xml }
    if (insideField || depth) {
      field.push(run)
      if (!depth) {
        groups.push({ raw: field.map(g => g.raw).join(''), runs: field.map(g => g.runs).join('') })
        field.length = 0
      }
    } else groups.push(run)
  }
  if (continuation) {
    continuation.depth = depth
    if (field.length)
      groups.push({ raw: field.map(g => g.raw).join(''), runs: field.map(g => g.runs).join('') })
    return groups
  }
  return depth ? undefined : groups
}

function credit(xml: string, node?: StoryElement) {
  if (!node || !['w:ins', 'w:del', 'w:cellIns', 'w:cellDel'].includes(node.name)) return
  const open = xml.slice(node.start, node.contentStart)
  const attr = (name: string) => wordAttribute(open, name)
  const id = attr('id')
  if (!id || !/^\d+$/.test(id)) return
  return {
    id,
    kind: (node.name === 'w:ins' || node.name === 'w:cellIns' ? 'ins' : 'del') as 'ins' | 'del',
    author: decodeEntities(attr('author') ?? ''),
    date: attr('date'),
  }
}

interface StoryColumn {
  cells: Array<{ cell: StoryElement; marker: StoryElement }>
  gridColumn: StoryElement
  width: number
  tableWidth?: StoryElement
}

type StoryEdit = { start: number; end: number; value: string }

/** A native whole column has a cell record in every physical row at the same grid position. */
function storyTableColumns(xml: string, children: StoryElement[]) {
  const result: Array<NonNullable<ReturnType<typeof credit>> & { column: StoryColumn }> = []
  const grid = children.find(child => child.name === 'w:tblGrid')
  if (!grid) return result
  const columns = xmlChildSlices(xml, grid).filter(child => child.name === 'w:gridCol')
  const rows = children.filter(child => child.name === 'w:tr').map(row =>
    xmlChildSlices(xml, row).filter(cell => cell.name === 'w:tc'))
  if (columns.length < 2 || !rows.length || rows.some(row => row.length !== columns.length)) return result
  const props = children.find(child => child.name === 'w:tblPr')
  const declaredWidth = props && xmlChildSlices(xml, props).find(child => child.name === 'w:tblW')
  const widths = columns.map(c => Number(wordAttribute(c.xml, 'w')))
  const total = widths.reduce((a, b) => a + b, 0)
  const tableWidth = declaredWidth && wordAttribute(declaredWidth.xml, 'type') === 'dxa' &&
    Number(wordAttribute(declaredWidth.xml, 'w')) === total ? declaredWidth : undefined
  for (let i = 0; i < columns.length; i++) {
    const cells: StoryColumn['cells'] = []
    for (const row of rows) {
      const cell = row[i]!
      const props = xmlChildSlices(xml, cell).find(c => c.name === 'w:tcPr')
      const parts = props ? xmlChildSlices(xml, props) : []
      if (parts.some(p => ['w:gridSpan', 'w:hMerge', 'w:vMerge'].includes(p.name))) return []
      const marks = parts.filter(p => p.name === 'w:cellIns' || p.name === 'w:cellDel')
      if (marks.length === 1) cells.push({ cell, marker: marks[0]! })
    }
    if (cells.length !== rows.length) continue
    const record = credit(xml, cells[0]!.marker)
    if (!record || !cells.every(c => {
      const other = credit(xml, c.marker)
      return other?.kind === record.kind && other.author === record.author && other.date === record.date
    })) continue
    result.push({ ...record, column: { cells, gridColumn: columns[i]!, width: widths[i]!, tableWidth } })
  }
  return result.length === columns.length ? [] : result
}

function writeStoryEdits(xml: string, edits: StoryEdit[]): string {
  const result: string[] = []
  let cursor = 0
  for (const edit of edits.sort((a, b) => a.start - b.start || b.end - a.end)) {
    if (edit.start < cursor) continue
    result.push(xml.slice(cursor, edit.start), edit.value)
    cursor = edit.end
  }
  return result.join('') + xml.slice(cursor)
}

/** Resolve a paragraph as one change only when its paragraph mark and all its content agree. */
export function storyRevisionSpans(xml: string) {
  const changes: Array<
    Pick<HeaderFooterRevision, 'id' | 'kind' | 'author' | 'date'> & {
      start: number
      end: number
      inner: string
      keepRunText?: boolean
      table?: StoryTable
      rowCount?: number
      column?: StoryColumn
    }
  > = []
  if (!/<w:(?:ins|del|cellIns|cellDel)\b/.test(xml)) return changes
  const root = xmlChildSlices(xml)[0]
  if (!root || !['w:hdr', 'w:ftr', 'w:footnote', 'w:endnote'].includes(root.name)) return changes
  function paragraphChanges(p: StoryElement, continuation?: { depth: number }): typeof changes {
    const children = xmlChildSlices(xml, p)
    const props = children.find((c) => c.name === 'w:pPr')
    const propsRun = props && xmlChildSlices(xml, props).find((c) => c.name === 'w:rPr')
    const marks =
      propsRun &&
      xmlChildSlices(xml, propsRun).filter((c) => c.name === 'w:del' || c.name === 'w:ins')
    const mark = marks?.length === 1 ? marks[0] : undefined
    const boundary = credit(xml, mark)
    const content = children.filter((c) => c !== props)
    const regions: typeof changes = []
    for (const child of content) {
      const record = credit(xml, child)
      if (!record) continue
      const runs = xmlChildSlices(xml, child)
      if (!runs.length || !storyRunGroups(runs, continuation)) continue
      regions.push({
        ...record,
        start: child.start,
        end: child.end,
        inner: xml.slice(child.contentStart, child.contentEnd),
      })
    }
    if (
      boundary &&
      mark &&
      regions.length === content.length &&
      regions.every(
        (r) => r.kind === boundary.kind && r.author === boundary.author && r.date === boundary.date,
      )
    ) {
      let cursor = mark.end
      let inner = xml.slice(p.start, mark.start)
      for (const region of regions) {
        inner += xml.slice(cursor, region.start) + region.inner
        cursor = region.end
      }
      return [{
        ...boundary,
        start: p.start,
        end: p.end,
        inner: inner + xml.slice(cursor, p.end),
      }]
    }
    return regions
  }
  const markedCells = new Set<number>()
  function visit(parent: StoryElement) {
    const children = storyBlocks(xml, parent)
    const table = parent.name === 'w:tbl' && children.every(c => ['w:tblPr', 'w:tblGrid', 'w:tr'].includes(c.name))
      ? { start: parent.start, end: parent.end, rows: children.filter(c => c.name === 'w:tr').length } : undefined
    if (table && /<w:cell(?:Ins|Del)\b/.test(parent.xml)) {
      for (const { column, ...record } of storyTableColumns(xml, children)) {
        for (const { cell } of column.cells) markedCells.add(cell.start)
        const first = column.cells[0]!.cell
        changes.push({ ...record, column, start: first.start, end: first.end, inner: '' })
      }
    }
    let previousRow: (typeof changes)[number] | undefined
    for (const block of children) {
      if (markedCells.has(block.start)) continue
      if (!block.paragraphs) {
        if (block.name === 'w:tr') {
          const props = xmlChildSlices(xml, block).find(c => c.name === 'w:trPr')
          const marks = props && xmlChildSlices(xml, props).filter(c => c.name === 'w:ins' || c.name === 'w:del')
          const marker = marks?.length === 1 ? marks[0] : undefined
          const record = credit(xml, marker)
          if (marker && record) {
            const inner = xml.slice(block.start, props!.start) + clearRowRevision(props!.xml, record.kind) + xml.slice(props!.end, block.end)
            // Rows of a tracked vertical merge have one review target. Removing
            // just the restart row would leave orphan continuation cells on disk.
            const continues = previousRow && xmlChildSlices(xml, block)
              .filter(c => c.name === 'w:tc').some(cell => {
                const props = xmlChildSlices(xml, cell).find(c => c.name === 'w:tcPr')
                const merge = props && xmlChildSlices(xml, props).find(c => c.name === 'w:vMerge')
                return merge && wordAttribute(merge.xml, 'val') !== 'restart'
              })
            if (continues && previousRow && previousRow.kind === record.kind &&
              previousRow.author === record.author && previousRow.date === record.date) {
              previousRow.inner += xml.slice(previousRow.end, block.start) + inner
              previousRow.end = block.end
              previousRow.rowCount = (previousRow.rowCount ?? 1) + 1
            } else {
              previousRow = { ...record, start: block.start, end: block.end, keepRunText: true, table, inner }
              changes.push(previousRow)
            }
            continue
          }
        }
        previousRow = undefined
        if (block.name === 'w:p') changes.push(...paragraphChanges(block))
        else if (['w:tbl', 'w:tr', 'w:tc'].includes(block.name)) visit(block)
        continue
      }
      const paragraphs = block.paragraphs
      const continuation = { depth: 0 }
      const spans = paragraphs.flatMap(p => paragraphChanges(p, continuation))
      const first = spans[0]
      if (!first || continuation.depth || spans.length !== paragraphs.length ||
        !spans.every((span, i) => span.start === paragraphs[i]!.start &&
          span.end === paragraphs[i]!.end && span.kind === first.kind &&
          span.author === first.author && span.date === first.date)) {
        // A Word-authored story may instead track an ordinary change inside the cached result.
        for (const p of paragraphs) changes.push(...paragraphChanges(p))
        continue
      }
      let cursor = block.start
      const kept = spans.map(span => {
        const prefix = xml.slice(cursor, span.start)
        cursor = span.end
        return prefix + span.inner
      })
      changes.push({ ...first, end: block.end, inner: kept.join('') })
    }
  }
  visit(root)
  return changes
}

export function headerFooterRevisions(
  sections: SectionInfo[],
  parts?: Record<string, HfPartInfo>,
): HeaderFooterRevision[] {
  const locations = new Map<string, string[]>()
  const revisions: HeaderFooterRevision[] = []
  for (const [key, { part }] of headerFooterSlots(sections, parts)) {
    if (!part.source) continue
    const { path, xml } = part.source
    const aliases = locations.get(path)
    if (aliases) {
      aliases.push(key)
      continue
    }
    const slots = [key]
    locations.set(path, slots)
    const reference = sectionStoryRecord(xml)?.revision
    if (reference) revisions.push({ part: path, slots, id: reference.id, kind: reference.kind,
      author: reference.author, date: reference.date, reference: { through: reference.through, target: reference.target } })
    const spans = storyRevisionSpans(xml)
    const ids = new Set(spans.map((r) => r.id))
    if (ids.size !== spans.length) continue
    for (const { id, kind, author, date } of spans) {
      if (!reference || Number(id) <= Number(reference.id) || Number(id) > reference.through)
        revisions.push({ part: path, slots, kind, id, author, date })
    }
  }
  return revisions
}

/** Section relationships resolved by a review decision, shared by the mounted view and save. */
export function sectionReferenceEdits(
  sections: SectionInfo[], parts: Record<string, HfPartInfo> = {}, records?: HeaderFooterRevision[] | null,
) {
  const edits: Array<Omit<HeaderFooterSlot, 'part'> & { from: string; to: string | null }> = []
  const decisions = new Map(records?.filter(r => r.reference && r.decision).map(r => [r.part, r]))
  if (!decisions.size) return edits
  for (const [key, slot] of headerFooterSlots(sections, parts)) {
    const record = slot.part.source && decisions.get(slot.part.source.path)
    if (!record?.slots.includes(key)) continue
    const { sectionIndex, kind, variant } = slot
    const from = sections[sectionIndex]![`${kind}Refs`][variant]!
    const inherit = (record.kind === 'ins') === (record.decision === 'reject')
    const to = inherit ? null : record.reference?.target
    if (to === undefined || to === from) continue
    if (to && xmlChildSlices(parts[to]?.source?.xml ?? '')[0]?.name !== (kind === 'header' ? 'w:hdr' : 'w:ftr')) continue
    edits.push({ sectionIndex, kind, variant, from, to })
  }
  return edits
}

export function applyHeaderFooterDecisions(xml: string, records: HeaderFooterRevision[], removedRevisions?: Set<string>): string {
  const choices = new Map(records.filter((r) => r.decision).map((r) => [r.id, r]))
  if (!choices.size) return xml
  const reference = sectionStoryRecord(xml)
  const group = reference && choices.get(reference.revision.id)
  if (reference && group?.reference)
    xml = xml.slice(0, reference.element.start) + xml.slice(reference.element.end)
  const choice = (span: { id: string; kind: string }) => {
    if (group?.reference && Number(span.id) > Number(group.id) && Number(span.id) <= group.reference.through) return group
    const rec = choices.get(span.id)
    return rec?.kind === span.kind ? rec : undefined
  }
  let spans = storyRevisionSpans(xml)
  const columnEdits: StoryEdit[] = []
  const widths = new Map<number, { part: StoryElement; value: number }>()
  for (const span of spans) {
    const col = span.column
    const rec = choice(span)
    if (!col || !rec) continue
    const keep = (rec.decision === 'accept') === (span.kind === 'ins')
    if (!keep) {
      removedRevisions?.add(span.id)
      columnEdits.push({ ...col.gridColumn, value: '' })
      if (col.tableWidth) {
        const part = col.tableWidth
        const previous = widths.get(part.start)?.value ?? Number(wordAttribute(part.xml, 'w'))
        widths.set(part.start, { part, value: previous - col.width })
      }
    }
    for (const { cell, marker } of col.cells) {
      if (!keep) {
        columnEdits.push({ ...cell, value: '' })
        continue
      }
      columnEdits.push({ ...marker, value: '' })
      // Native columns may also mark the runs and paragraph ends inside each cell.
      // Resolve those companion marks while leaving other authors' changes intact.
      for (const p of xmlChildSlices(xml, cell).filter(child => child.name === 'w:p')) {
        const children = xmlChildSlices(xml, p)
        const pPr = children.find(c => c.name === 'w:pPr')
        const rPr = pPr && xmlChildSlices(xml, pPr).find(c => c.name === 'w:rPr')
        for (const mark of [...children, ...(rPr ? xmlChildSlices(xml, rPr) : [])]) {
          const companion = credit(xml, mark)
          if (companion?.kind !== span.kind || companion.author !== span.author || companion.date !== span.date) continue
          columnEdits.push({ ...mark, value: storyRevisionText(xml.slice(mark.contentStart, mark.contentEnd), false) })
        }
      }
    }
  }
  if (columnEdits.length) {
    for (const { part, value } of widths.values())
      columnEdits.push({ ...part, value: part.xml.replace(/(\sw:w\s*=\s*["'])\d+(["'])/, (_, start, end) => start + value + end) })
    xml = writeStoryEdits(xml, columnEdits)
    spans = storyRevisionSpans(xml)
  }
  const edits: StoryEdit[] = []
  const droppedRows = new Map<StoryTable, number>()
  for (const span of spans) {
    const rec = choice(span)
    if (!rec || span.column) continue
    const keep = (rec.decision === 'accept') === (span.kind === 'ins')
    if (!keep) {
      removedRevisions?.add(span.id)
      if (span.table) droppedRows.set(span.table, (droppedRows.get(span.table) ?? 0) + (span.rowCount ?? 1))
    }
    const value = keep ? (span.keepRunText ? span.inner : storyRevisionText(span.inner, false)) : ''
    edits.push({ start: span.start, end: span.end, value })
  }
  for (const [table, count] of droppedRows)
    if (count === table.rows) edits.push({ start: table.start, end: table.end, value: '' })
  return writeStoryEdits(xml, edits)
}
