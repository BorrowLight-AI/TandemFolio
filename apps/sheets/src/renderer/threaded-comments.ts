/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import type { ISheetNote } from '@univerjs/sheets-note'
import { formatAddress, parseAddress } from '../domain/cell-address'
import { personIdFor } from '../gateway/xlsx-threaded-comments'
import type { WorkbookCommentThread } from '../shared/desktop-api'
import { t } from './i18n/locale'
import type { UniverRuntime, UniverWorksheet } from './univer-state'

/** The native note model carries this payload through range moves and its serializable undo mutations. */
export type ThreadNote = ISheetNote & { thread: WorkbookCommentThread }
export function isThreadNote(note: ISheetNote | null | void): note is ThreadNote {
  return !!note && 'thread' in note && !!note.thread
}

export type CommentChange =
  | { kind: 'add' | 'reply'; text: string; author?: string | undefined }
  | { kind: 'edit'; text: string; messageId: string }
  | { kind: 'set_resolved'; resolved: boolean }
  | { kind: 'remove' }

export function readWorksheetComment(
  worksheet: UniverWorksheet,
  address: string,
  offset = 0,
  limit = 20,
) {
  const note = worksheet.getRange(address).getNote()
  const sheet = worksheet.getSheetName()
  if (!isThreadNote(note)) return { sheet, address, thread: null, nextOffset: null }
  const { id, author, dT, done, replies } = note.thread
  return {
    sheet,
    address,
    thread: {
      id,
      author,
      date: dT,
      text: note.note,
      resolved: done,
      replies: replies.slice(offset, offset + limit).map((reply) => ({
        id: reply.id,
        parentId: reply.parentId ?? id,
        author: reply.author,
        date: reply.dT,
        text: reply.text,
      })),
    },
    nextOffset: offset + limit < replies.length ? offset + limit : null,
  }
}

export function worksheetThreads(worksheet: UniverWorksheet): ThreadNote[] {
  return worksheet
    .getNotes()
    .filter(isThreadNote)
    .sort((a, b) => a.row - b.row || a.col - b.col)
}

export function changeWorksheetComment(
  runtime: UniverRuntime,
  worksheet: UniverWorksheet,
  address: string,
  change: CommentChange,
) {
  const range = worksheet.getRange(address)
  const existing = range.getNote()
  const workbook = runtime.univerAPI.getActiveWorkbook()
  if (!workbook) throw new Error('Open an XLSX workbook first.')
  const subUnitId = worksheet.getSheetId()
  const { row, column } = parseAddress(address)
  if (change.kind === 'add' ? existing : !isThreadNote(existing)) {
    if (existing && !isThreadNote(existing)) throw new Error(t('appThreadCellHasNote'))
    throw new Error(
      change.kind === 'add'
        ? 'A comment already exists at this cell.'
        : t('appThreadNoneAtSelection'),
    )
  }
  if (
    'text' in change &&
    (!change.text.trim() ||
      change.text.length > 32_767 ||
      /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(change.text))
  ) {
    throw new Error('Enter comment text of at most 32,767 characters.')
  }
  const sheet = worksheet.getSheetName()
  const target = { unitId: workbook.getId(), subUnitId, row, col: column, threadedComment: true }
  if (change.kind === 'remove') {
    workbook.setActiveSheet(worksheet)
    range.activate()
    if (!runtime.univerAPI.syncExecuteCommand('sheet.command.delete-note', target))
      throw new Error('The comment could not be removed.')
    return { sheet, address, changed: 1 }
  }
  const before = isThreadNote(existing) ? existing.thread : undefined
  let thread: WorkbookCommentThread
  let text = existing?.note ?? ''
  if (change.kind === 'add' || change.kind === 'reply') {
    if (before?.done) throw new Error(t('appThreadResolved'))
    const author = (change.author ?? 'Reviewer').trim()
    if (!author || author.length > 255 || /[\u0000-\u001f]/.test(author))
      throw new Error('Enter a reviewer name of at most 255 characters.')
    const message = {
      id: '{' + crypto.randomUUID().toUpperCase() + '}',
      author,
      personId: personIdFor(author),
      dT: new Date().toISOString(),
    }
    if (before)
      thread = {
        ...before,
        replies: [...before.replies, { ...message, text: change.text, parentId: before.id }],
      }
    else {
      text = change.text
      thread = { ...message, done: false, replies: [] }
    }
  } else if (change.kind === 'set_resolved') {
    if (before!.done === change.resolved) return { sheet, address, changed: 0 }
    thread = { ...before!, done: change.resolved }
  } else if (change.kind === 'edit') {
    if (before!.done) throw new Error(t('appThreadResolved'))
    thread = before!
    if (thread.id === change.messageId) text = change.text
    else {
      if (!thread.replies.some((reply) => reply.id === change.messageId))
        throw new Error('Unknown comment message.')
      thread = {
        ...thread,
        replies: thread.replies.map((reply) =>
          reply.id === change.messageId ? { ...reply, text: change.text } : reply,
        ),
      }
    }
  } else throw new Error('Unknown comment action.')
  const note: ThreadNote = {
    id: thread.id,
    row,
    col: column,
    width: 220,
    height: 90,
    note: text,
    thread,
  }
  if (!runtime.univerAPI.syncExecuteCommand('sheet.command.update-note', { ...target, note }))
    throw new Error('The comment could not be updated.')
  return { sheet, address: formatAddress(row, column), changed: 1 }
}
