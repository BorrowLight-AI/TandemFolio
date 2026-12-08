// Modified by TandemFolio contributors for native review inside a nested Word table.
import { clearRowRevision, type RevisionInfo, type Run, type TableCell, type TableParagraph, type TableModel } from '@genoffice/docx-engine'

export interface NestedRevision extends RevisionInfo {
  key: string
  kind: 'ins' | 'del' | 'both' | 'rowIns' | 'rowDel' | 'blockIns' | 'blockDel'
}

/** Positions of the surviving rows in the imported XML, for byte-preserving saves. */
export interface ReviewedNestedTable extends TableModel {
  sourceRows?: number[]
}

type Decide = (record: NestedRevision) => 'accept' | 'reject' | undefined

export interface ReviewedNestedCell extends TableCell {
  sourceParagraphs?: number[]
}

function visitCell(cell: ReviewedNestedCell, path: string, decide: Decide): TableCell {
  let textChanged = false
  let reviewedBoundary = false
  const kept: number[] = []
  const richParas = cell.richParas?.flatMap((paragraph, pi): TableParagraph[] => {
    for (const kind of ['ins', 'del'] as const) {
      const field = kind === 'ins' ? 'paraMarkIns' : 'paraMarkDel'
      const mark = paragraph[field]
      const opposite = kind === 'ins' ? 'del' : 'ins'
      if (!mark || paragraph[opposite === 'ins' ? 'paraMarkIns' : 'paraMarkDel'] ||
        !paragraph.runs.every(r => !r[opposite] && r[kind]?.author === mark.author && r[kind]?.date === mark.date)) continue
      const key = JSON.stringify([path, pi, field, mark.id, mark.author, mark.date])
      const decision = decide({ ...mark, key, kind: kind === 'ins' ? 'blockIns' : 'blockDel' })
      if (!decision) {
        kept.push(pi)
        return [paragraph]
      }
      textChanged = true
      reviewedBoundary = true
      if ((kind === 'ins') !== (decision === 'accept')) return []
      kept.push(pi)
      const { [field]: boundary, ...rest } = paragraph
      return [{ ...rest, runs: paragraph.runs.map(run => {
        const { [kind]: revision, ...clean } = run
        return clean
      }) }]
    }
    kept.push(pi)
    let edited = false
    const runs = paragraph.runs.flatMap((run, i): Run[] => {
      const credit = run.ins ?? run.del
      if (!credit) return [run]
      const kind = run.ins && run.del ? 'both' : run.ins ? 'ins' : 'del'
      const key = JSON.stringify([path, pi, kind, credit.id ?? i, credit.author, credit.date])
      const decision = decide({ ...credit, kind, key })
      if (!decision) return [run]
      edited = true
      if (kind === 'both' || (kind === 'ins') !== (decision === 'accept')) return []
      const { ins, del, ...kept } = run
      return [kept]
    })
    if (!edited) return [paragraph]
    textChanged = true
    return [{ ...paragraph, runs }]
  })
  const nested = cell.nestedTables?.map((child, i) => visitTable(child, path + '/' + i, decide))
  const childrenChanged = nested?.some((part, i) => part !== cell.nestedTables![i])
  if (!textChanged && !childrenChanged) return cell
  const removed = kept.length !== (cell.richParas?.length ?? 0)
  const reviewed: ReviewedNestedCell = {
    ...cell,
    ...(reviewedBoundary ? {
      sourceParagraphs: kept.map(i => cell.sourceParagraphs?.[i] ?? i),
    } : {}),
    ...(removed ? {
      nestedTableAnchors: cell.nestedTableAnchors?.map(at => kept.filter(i => i < at).length),
    } : {}),
    ...(textChanged && richParas ? { richParas, paras: richParas.map(p => p.runs.map(r => r.text).join('')) } : {}),
    ...(childrenChanged ? { nestedTables: nested } : {}),
  }
  return reviewed
}

function visitTable(table: ReviewedNestedTable, path: string, decide: Decide): ReviewedNestedTable {
  const kept: number[] = []
  const clean = new Set<number>()
  let changed = false
  const rows: TableCell[][] = []
  let groupStart = 0
  table.rows.forEach((row, i) => {
    const at = path + '/' + i
    const record = table.rowRevisions?.[i]
    let cellDecision = decide
    if (record) {
      const kind = record.kind === 'ins' ? 'rowIns' : 'rowDel'
      const prior = table.rowRevisions?.[i - 1]
      if (!prior || prior.kind !== record.kind || prior.author !== record.author ||
        prior.date !== record.date || !row.some(cell => cell.vMerge === 'continue')) groupStart = i
      const leader = table.rowRevisions![groupStart]!
      const key = JSON.stringify([path, groupStart, kind, leader.id, leader.author, leader.date])
      const decision = decide({ ...record, kind, key })
      if (!decision) {
        rows.push(row)
        kept.push(i)
        return
      }
      changed = true
      if ((record.kind === 'ins') !== (decision === 'accept')) return
      clean.add(i)
      const wholeParagraph = record.kind === 'ins' ? 'blockIns' : 'blockDel'
      cellDecision = r => (r.kind === record.kind || r.kind === wholeParagraph) &&
        r.author === record.author && r.date === record.date ? decision : undefined
    }
    kept.push(i)
    const cells = row.map((cell, j) => visitCell(cell, at + '/' + j, cellDecision))
    if (cells.some((cell, j) => cell !== row[j])) changed = true
    rows.push(cells)
  })
  if (!changed) return table
  const result: ReviewedNestedTable = { ...table, rows }
  if (kept.length === table.rows.length && !clean.size) return result
  result.sourceRows = kept.map(i => table.sourceRows?.[i] ?? i)
  if (table.rowRevisions) result.rowRevisions = kept.map(i => clean.has(i) ? null : table.rowRevisions![i]!)
  if (table.rawTrPrs) result.rawTrPrs = kept.map(i => {
    const raw = table.rawTrPrs![i]
    return clean.has(i) && raw ? clearRowRevision(raw, table.rowRevisions![i]!.kind) : raw ?? null
  })
  if (table.rowHeightsTwips) result.rowHeightsTwips = kept.map(i => table.rowHeightsTwips![i]!)
  if (table.rowHeightRules) result.rowHeightRules = kept.map(i => table.rowHeightRules![i]!)
  if (table.repeatHeaderRows) result.repeatHeaderRows = kept.map(i => table.repeatHeaderRows![i]!)
  return result
}

const pending = new WeakMap<TableModel, NestedRevision[]>()
export function nestedTableRevisions(model: TableModel): NestedRevision[] {
  const known = pending.get(model)
  if (known) return known
  const records = new Map<string, NestedRevision>()
  visitTable(model, '', r => { records.set(r.key, r); return undefined })
  const list = [...records.values()]
  pending.set(model, list)
  return list
}

export function reviewNestedTable(model: TableModel, keys: Set<string>, decision: 'accept' | 'reject'): TableModel {
  return visitTable(model, '', r => keys.has(r.key) ? decision : undefined)
}
