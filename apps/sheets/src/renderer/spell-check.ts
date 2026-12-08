// Modified by TandemFolio contributors for local, browser-owned workbook proofing.
import nspell from 'nspell'
import affixes from 'typo-js/dictionaries/en_US/en_US.aff?raw'
import words from 'typo-js/dictionaries/en_US/en_US.dic?raw'
import {
  CellValueType,
  ObjectMatrix,
  type ICellData,
  type IDocumentBody,
  type Nullable,
} from '@univerjs/core'
import { formatAddress, parseAddress } from '../domain/cell-address'
import { resolveDuplicateSource, sourceCellAddress } from './edit-journal'
import type {
  ActiveWorkbook,
  LazyWorkbookState,
  UniverRuntime,
  UniverWorksheet,
} from './univer-state'
import { commitWorkbookSheetCells } from './range-copy'
import { screenToFile } from './view-transform'
import {
  clearCellSpellingIgnores,
  isSpellingDismissed,
  isSpellingWord,
  spellingEnabled,
} from './spellcheck-pref'

export const spellingLanguage = 'en-US'
const maxCells = 5000
const dictionary = nspell(affixes, words)
type SpellingState = Pick<LazyWorkbookState, 'editJournal'> &
  Partial<Pick<LazyWorkbookState, 'flags' | 'formulaText'>>

export interface SpellFinding {
  sheet: string
  address: string
  word: string
}

function spellWords(text: string) {
  // Keep mixed scripts, identifiers, addresses and URLs outside the English dictionary.
  const tokens =
    /(?:https?:\/\/|www\.)\S+|[\p{L}\p{N}_.%+-]+@[\p{L}\p{N}.-]+\.[\p{L}]{2,}|[\p{L}\p{M}\p{N}_’'-]+/giu
  return [...text.matchAll(tokens)].filter(([word]) => isSpellingWord(word))
}

function textOf(cell: Nullable<ICellData>): string | undefined {
  if (!cell || cell.f || cell.si || cell.custom?.cellPicture) return
  const stream = cell.p?.body?.dataStream
  if (stream !== undefined) return stream.replace(/\r\n$/, '').replace(/\r/g, '\n')
  if (typeof cell.v === 'string') return cell.v
}

function hasFileFormula(
  state: SpellingState,
  sheetId: string,
  row: number,
  column: number,
  cell: ICellData,
): boolean {
  const edit = state.editJournal.cells.get(sheetId)?.get(`${row}:${column}`)
  if (edit?.hasValue) return !!edit.formula
  const cached = cell.custom?.cachedTextFormula
  if (cached && cached.address === sourceCellAddress(state.editJournal, sheetId, row, column)) return true
  const source = resolveDuplicateSource(state.editJournal, sheetId)
  const formulas = source && state.formulaText?.get(source)
  if (!formulas) return false
  const ops = state.editJournal.structuralOps.get(sheetId) ?? []
  const fileRow = screenToFile(ops, 'row', row)
  const fileColumn = screenToFile(ops, 'column', column)
  return fileRow !== null && fileColumn !== null && formulas.has(`${fileRow}:${fileColumn}`)
}

function worksheetsToCheck(workbook: ActiveWorkbook, name?: string) {
  const sheets = workbook.getSheets()
  if (name === undefined) return sheets
  const found = sheets.find((ws) => ws.getSheetName().toLowerCase() === name.toLowerCase())
  if (!found) throw new Error(`Unknown worksheet "${name}".`)
  return [found]
}

function visitTextCells(
  sheets: readonly UniverWorksheet[],
  state: SpellingState,
  visit: (
    sheet: UniverWorksheet,
    row: number,
    column: number,
    cell: ICellData,
    text: string,
    matches: RegExpExecArray[],
  ) => void,
) {
  let checkedCells = 0
  let truncated = false
  for (const sheet of sheets) {
    sheet
      .getSheet()
      .getCellMatrix()
      .forValue((row, column, cell) => {
        if (!cell) return
        const text = textOf(cell)
        if (!text || hasFileFormula(state, sheet.getSheetId(), row, column, cell)) return
        const matches = spellWords(text)
        if (!matches.length) return
        if (checkedCells === maxCells) {
          truncated = true
          return false
        }
        checkedCells++
        visit(sheet, row, column, cell, text, matches)
      })
    if (truncated) break
  }
  return { checkedCells, truncated, loadedOnly: !state.flags?.preloadComplete }
}

export function checkWorkbookSpelling(
  workbook: ActiveWorkbook,
  state: SpellingState,
  {
    sheet,
    offset = 0,
    limit = 25,
    restart = false,
  }: { sheet?: string; offset?: number; limit?: number; restart?: boolean } = {},
) {
  const sheets = worksheetsToCheck(workbook, sheet)
  const verdicts = new Map<string, boolean>()
  const findings: SpellFinding[] = []
  const enabled = spellingEnabled()
  if (!enabled)
    return {
      enabled,
      checkedCells: 0,
      truncated: false,
      loadedOnly: !state.flags?.preloadComplete,
      findings,
      total: 0,
      language: spellingLanguage,
      nextOffset: null,
    }
  if (restart) clearCellSpellingIgnores()
  let total = 0
  const coverage = visitTextCells(sheets, state, (ws, row, column, _cell, _text, matches) => {
    const seen = new Set<string>()
    for (const [word] of matches) {
      if (seen.has(word)) continue
      seen.add(word)
      let correct = verdicts.get(word)
      if (correct === undefined) {
        correct = dictionary.correct(word.replace(/’/g, "'"))
        verdicts.set(word, correct)
      }
      if (correct || isSpellingDismissed(ws.getSheetId(), formatAddress(row, column), word))
        continue
      if (total >= offset && findings.length < limit)
        findings.push({ sheet: ws.getSheetName(), address: formatAddress(row, column), word })
      total++
    }
  })
  return {
    ...coverage,
    enabled,
    findings,
    total,
    language: spellingLanguage,
    nextOffset: offset + findings.length < total ? offset + findings.length : null,
  }
}

export function spellingSuggestions(word: string): string[] {
  if (!spellingEnabled() || !isSpellingWord(word)) return []
  const value = word.replace(/’/g, "'")
  return dictionary.correct(value) ? [] : dictionary.suggest(value).slice(0, 5)
}

/** Shift rich-text positions with the correction, including paragraph and section ends. */
function correctRichBody(
  body: IDocumentBody,
  at: number,
  before: number,
  next: string,
): IDocumentBody {
  const end = at + before
  const shift = (index: number) =>
    index <= at
      ? index
      : index >= end
        ? index + next.length - before
        : at + Math.min(index - at, next.length)
  const point = <T extends { startIndex: number }>(value: T): T => ({
    ...value,
    startIndex: shift(value.startIndex),
  })
  const span = <T extends { startIndex: number; endIndex: number }>(value: T): T => ({
    ...point(value),
    endIndex: shift(value.endIndex),
  })
  return {
    ...body,
    dataStream: body.dataStream.slice(0, at) + next + body.dataStream.slice(end),
    ...(body.textRuns && {
      textRuns: body.textRuns
        .map((run) => ({ ...run, st: shift(run.st), ed: shift(run.ed) }))
        .filter((run) => run.ed > run.st),
    }),
    ...(body.paragraphs && { paragraphs: body.paragraphs.map(point) }),
    ...(body.sectionBreaks && { sectionBreaks: body.sectionBreaks.map(point) }),
    ...(body.customBlocks && { customBlocks: body.customBlocks.map(point) }),
    ...(body.customRanges && { customRanges: body.customRanges.map(span) }),
    ...(body.customDecorations && { customDecorations: body.customDecorations.map(span) }),
    ...(body.tables && { tables: body.tables.map(span) }),
    ...(body.blockRanges && { blockRanges: body.blockRanges.map(span) }),
  }
}

function replacementText(word: string, replacement: string): string {
  if (!replacement.trim() || /[\r\n]/.test(replacement))
    throw new Error('Enter a word or phrase as the correction.')
  if (word === word.toUpperCase()) return replacement.toUpperCase()
  if (/^\p{Lu}\p{Ll}*$/u.test(word))
    return replacement.charAt(0).toUpperCase() + replacement.slice(1)
  return replacement
}

function correctedCell(
  cell: ICellData,
  text: string,
  positions: number[],
  word: string,
  next: string,
): ICellData {
  if (text.length + positions.length * (next.length - word.length) > 32_767)
    throw new Error('The corrected text exceeds the Excel cell limit.')
  let body = cell.p?.body
  // Walk backward so each offset continues to refer to the original string.
  for (const at of positions.reverse()) {
    if (body) body = correctRichBody(body, at, word.length, next)
    else text = text.slice(0, at) + next + text.slice(at + word.length)
  }
  return body && cell.p
    ? { f: null, v: null, p: { ...cell.p, body } }
    : { f: null, p: null, t: CellValueType.STRING, v: text }
}

export function replaceWorkbookSpelling(
  runtime: UniverRuntime,
  state: SpellingState,
  worksheet: UniverWorksheet,
  address: string,
  word: string,
  replacement: string,
) {
  if (!spellingEnabled()) throw new Error('Turn on spelling to apply corrections.')
  const { row, column } = parseAddress(address.toUpperCase())
  if (row >= 1_048_576 || column >= 16_384) throw new Error('Invalid Excel cell address.')
  const sheetId = worksheet.getSheetId()
  const cell = worksheet.getSheet().getCellRaw(row, column)
  const text = textOf(cell)
  const match = text && spellWords(text).find(([token]) => word === token)
  if (!cell || !match || hasFileFormula(state, sheetId, row, column, cell)) {
    throw new Error('The addressed cell no longer contains this spelling.')
  }
  const next = replacementText(word, replacement)
  if (word !== next) {
    const value = correctedCell(cell, text, [match.index], word, next)
    const ok = runtime.univerAPI.syncExecuteCommand('sheet.command.set-range-values', {
      unitId: runtime.univerAPI.getActiveWorkbook()?.getId(),
      subUnitId: sheetId,
      range: { startRow: row, endRow: row, startColumn: column, endColumn: column },
      value,
    })
    if (!ok) throw new Error('The worksheet could not apply the correction.')
  }
  return {
    sheet: worksheet.getSheetName(),
    address: formatAddress(row, column),
    word,
    replacement: next,
  }
}

export function replaceAllWorkbookSpelling(
  runtime: UniverRuntime,
  state: SpellingState,
  word: string,
  replacement: string,
  sheet?: string,
) {
  if (!spellingEnabled()) throw new Error('Turn on spelling to apply corrections.')
  const workbook = runtime.univerAPI.getActiveWorkbook()
  if (!workbook) throw new Error('Open an XLSX workbook first.')
  const next = replacementText(word, replacement)
  const edits = new Map<string, ObjectMatrix<ICellData>>()
  let changedCells = 0
  let occurrences = 0
  const coverage = visitTextCells(
    worksheetsToCheck(workbook, sheet),
    state,
    (ws, row, column, cell, text, tokens) => {
      if (isSpellingDismissed(ws.getSheetId(), formatAddress(row, column), word)) return
      const positions = tokens.filter(([token]) => token === word).map((match) => match.index)
      if (!positions.length || word === next) return
      const id = ws.getSheetId()
      const changes = edits.get(id) ?? new ObjectMatrix<ICellData>()
      changes.setValue(row, column, correctedCell(cell, text, positions, word, next))
      edits.set(id, changes)
      changedCells++
      occurrences += positions.length
    },
  )
  if (!commitWorkbookSheetCells(runtime, edits))
    throw new Error('The workbook could not apply the corrections.')
  return { ...coverage, changedCells, occurrences }
}
