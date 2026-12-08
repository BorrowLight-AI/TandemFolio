// Modified by TandemFolio contributors for in-cell pictures in the mounted Univer workbook.
import { CellValueType, type ICellData } from '@univerjs/core'
import type { WorkbookCellPicture } from '../shared/desktop-api'
import { parseAddress } from '../domain/cell-address'
import { readPictureFile } from './image-data'
import type { UniverRuntime, UniverWorksheet } from './univer-state'

export function cellPicture(
  cell: Pick<ICellData, 'custom' | 'v' | 'f'> | null | void,
): WorkbookCellPicture | undefined {
  const picture = cell?.custom?.cellPicture as WorkbookCellPicture | undefined
  return cell?.v === '#VALUE!' &&
    !cell.f &&
    (picture?.kind === 'part' || picture?.kind === 'inline')
    ? picture
    : undefined
}

export function pictureCellValue(
  picture: WorkbookCellPicture | null,
  custom?: ICellData['custom'],
): ICellData {
  const properties: Record<string, unknown> = { ...custom }
  delete properties.cachedTextFormula
  if (picture) properties.cellPicture = picture
  else delete properties.cellPicture
  return {
    v: picture ? '#VALUE!' : null,
    t: CellValueType.STRING,
    f: null,
    p: null,
    si: null,
    custom: Object.keys(properties).length ? properties : null,
  }
}

export async function cellPictureFromFile(
  name: string,
  bytes: ArrayBuffer,
): Promise<WorkbookCellPicture> {
  const { mediaType, base64 } = await readPictureFile(name, bytes)
  return { kind: 'inline', mediaType, name, base64 }
}

export function setCellPicture(
  runtime: UniverRuntime,
  worksheet: UniverWorksheet,
  address: string,
  picture: WorkbookCellPicture | null,
) {
  const { row, column } = parseAddress(address)
  const current = worksheet.getSheet().getCellRaw(row, column)
  if (!picture && !cellPicture(current)) throw new Error('The addressed cell has no picture.')
  const applied = runtime.univerAPI.syncExecuteCommand('sheet.command.set-range-values', {
    unitId: runtime.univerAPI.getActiveWorkbook()?.getId(),
    subUnitId: worksheet.getSheetId(),
    range: { startRow: row, endRow: row, startColumn: column, endColumn: column },
    value: pictureCellValue(picture, current?.custom),
  })
  if (!applied) throw new Error('The worksheet could not update the cell picture.')
  return { sheet: worksheet.getSheetName(), address, changed: 1 }
}

/** Native Undo captures this metadata. A replacement literal must no longer inherit it. */
export function detachOverwrittenCellMetadata(
  worksheet: UniverWorksheet,
  matrix: Record<string, Record<string, ICellData | null>>,
) {
  for (const [row, columns] of Object.entries(matrix)) {
    for (const [column, patch] of Object.entries(columns)) {
      if (!patch || 'custom' in patch || !('v' in patch || 'f' in patch || 'p' in patch)) continue
      const prior = worksheet.getSheet().getCellRaw(Number(row), Number(column))
      if (cellPicture(prior) || prior?.custom?.cachedTextFormula) {
        patch.custom = pictureCellValue(null, prior?.custom).custom ?? null
      }
    }
  }
}
