/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import type { ISheetNote } from '@univerjs/sheets-note'
import type { WorkbookNotePicture } from '../shared/desktop-api'
import { parseAddress } from '../domain/cell-address'
import { isThreadNote } from './threaded-comments'
export { readPictureFile as pictureForNote } from './image-data'
import { t } from './i18n/locale'
import type { UniverRuntime, UniverWorksheet } from './univer-state'

export function importedNoteId(sheetId: string, row: number, column: number): string {
  return `note-${sheetId}-${row}-${column}`
}

export function notePicture(
  note: ISheetNote | null | void,
): WorkbookNotePicture | null | undefined {
  return (note as (ISheetNote & { picture?: WorkbookNotePicture | null }) | null | undefined)
    ?.picture
}

export function pictureInfo(worksheet: UniverWorksheet, address: string) {
  const image = notePicture(worksheet.getRange(address).getNote())
  return {
    sheet: worksheet.getSheetName(),
    address,
    picture: image
      ? {
          name: image.name,
          mediaType: image.mediaType,
          widthPx: image.widthPx,
          heightPx: image.heightPx,
        }
      : null,
  }
}

export function setNotePicture(
  runtime: UniverRuntime,
  worksheet: UniverWorksheet,
  address: string,
  picture: WorkbookNotePicture | null,
) {
  const workbook = runtime.univerAPI.getActiveWorkbook()
  const current = worksheet.getRange(address).getNote()
  if (!workbook) throw new Error('Open an XLSX workbook first.')
  if (isThreadNote(current)) throw new Error(t('appNoteCellHasThread'))
  if (!picture && !notePicture(current)) throw new Error('The addressed note has no picture.')
  const sheetId = worksheet.getSheetId()
  const { row, column } = parseAddress(address)
  const note = {
    id: importedNoteId(sheetId, row, column),
    row,
    col: column,
    width: 220,
    height: 90,
    note: '',
    ...current,
    picture,
  }
  if (
    !runtime.univerAPI.syncExecuteCommand('sheet.command.update-note', {
      unitId: workbook.getId(),
      subUnitId: sheetId,
      row,
      col: column,
      note,
    })
  )
    throw new Error('The note picture could not be updated.')
  return { sheet: worksheet.getSheetName(), address, changed: 1 }
}
