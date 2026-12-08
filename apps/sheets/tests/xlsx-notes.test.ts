import JSZip from 'jszip'
import { SheetsNoteModel, type ISheetNote } from '@univerjs/sheets-note'
import { describe, expect, it } from 'vitest'

import { createBufferEntrySource, planCellEditsToXlsx } from '../src/gateway/xlsx-gateway'
import type { SheetNoteState } from '../src/gateway/xlsx-gateway'
import { openBrowserWorkbook } from '../src/host/browser-workbook'
import { createEditJournal } from '../src/renderer/edit-journal'
import { applyWorkbookNotes, collectNoteStates } from '../src/renderer/univer-sync'
import type { LazyWorkbookState, UniverRuntime } from '../src/renderer/univer-state'
import { buildEditFixture, buildKitchenSinkFixture } from './fixture-builder'

async function planNotes(noteStates: SheetNoteState[]) {
  const source = await createBufferEntrySource(await buildEditFixture())
  return planCellEditsToXlsx(
    source, [], [], [], undefined, [], [], [], [], [], null, [], [], noteStates,
  )
}

const NOTES: SheetNoteState[] = [{
  sheetName: 'Data',
  notes: [
    { row: 0, column: 1, author: 'Reviewer', text: 'Tax inclusive <confirm>' },
    { row: 4, column: 0, author: '', text: 'second note' },
  ],
}]

describe('note snapshots', () => {
  it('creates the comments part with authors, refs, and escaped text', async () => {
    const plan = await planNotes(NOTES)
    const comments = [...plan.added.entries()].find(([path]) => /xl\/comments\d+\.xml/.test(path))
    expect(comments).toBeDefined()
    const xml = comments![1]
    expect(xml).toContain('<author>Reviewer</author>')
    expect(xml).toContain('<comment ref="B1" authorId="0">')
    expect(xml).toContain('Tax inclusive &lt;confirm&gt;')
    expect(xml).toContain('<comment ref="A5" authorId="1">')
  })

  it('creates the VML drawing with one Note shape per comment', async () => {
    const plan = await planNotes(NOTES)
    const vml = [...plan.added.entries()]
      .find(([path]) => /xl\/drawings\/vmlDrawing\d+\.vml/.test(path))
    expect(vml).toBeDefined()
    expect(vml![1].match(/ObjectType="Note"/g)).toHaveLength(2)
    expect(vml![1]).toContain('<x:Row>0</x:Row><x:Column>1</x:Column>')
    expect(vml![1]).toContain('<x:Row>4</x:Row><x:Column>0</x:Column>')
  })

  it('registers rels, content types, and the legacyDrawing element', async () => {
    const plan = await planNotes(NOTES)
    const rels = plan.replaced.get('xl/worksheets/_rels/sheet1.xml.rels')
      ?? plan.added.get('xl/worksheets/_rels/sheet1.xml.rels')
    expect(rels).toContain('relationships/comments')
    expect(rels).toContain('relationships/vmlDrawing')
    const contentTypes = plan.replaced.get('[Content_Types].xml')
    expect(contentTypes).toContain('spreadsheetml.comments+xml')
    expect(contentTypes).toContain('Extension="vml"')
    const worksheet = plan.replaced.get('xl/worksheets/sheet1.xml')
    expect(worksheet).toContain('<legacyDrawing r:id="')
  })

  it('keeps a picture and its original note shape when editing neighboring notes and reopening', async () => {
    const source = await JSZip.loadAsync(await buildKitchenSinkFixture())
    const vmlPath = 'xl/drawings/vmlDrawing1.vml'
    const relsPath = 'xl/drawings/_rels/vmlDrawing1.vml.rels'
    const imagePath = 'xl/media/image1.png'
    const photo =
      '<v:shape id="_x0000_s1025" type="#_x0000_t202" style="width:151pt;height:109pt">' +
      '<v:fill type="frame" o:relid="rId2"/><x:ClientData ObjectType="Note"><x:Anchor>0,0,1,0,3,0,4,0</x:Anchor><x:Row>0</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>'
    const control = '<v:shape id="_x0000_s1026"><x:ClientData ObjectType="Button"/></v:shape>'
    source.file(
      vmlPath,
      '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns:o="urn:schemas-microsoft-com:office:office">' +
        control +
        photo +
        '</xml>',
    )
    source.file(
      relsPath,
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Target="../media/image1.png" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"/></Relationships>',
    )
    const workbook = await openBrowserWorkbook(
      await source.generateAsync({ type: 'uint8array' }),
      'photo-note.xlsx',
    )
    const original = workbook.sheets[0]!.comments[0]!
    expect(original.picture).toMatchObject({
      kind: 'part', mediaPath: imagePath, mediaType: 'image/png', name: 'image1.png',
    })
    await workbook.applyNotes('Data', [
      { row: 2, column: 2, author: '', text: 'Added note' },
      { ...original, text: 'Updated caption' },
    ])
    const savedBytes = await workbook.save()
    const saved = await JSZip.loadAsync(savedBytes)
    const drawing = await saved.file(vmlPath)!.async('text')
    expect(drawing).toContain(photo)
    expect(drawing).toContain(control)
    const shapeIds = [...drawing.matchAll(/<v:shape\b[^>]*\bid="([^"]+)"/g)].map((m) => m[1])
    expect(new Set(shapeIds).size).toBe(3)
    for (const path of [relsPath, imagePath])
      expect(await saved.file(path)!.async('uint8array')).toEqual(
        await source.file(path)!.async('uint8array'),
      )
    const reopened = await openBrowserWorkbook(savedBytes, 'photo-note.xlsx')
    expect(reopened.sheets[0]!.comments).toContainEqual({ ...original, text: 'Updated caption' })
    await reopened.applyNotes('Data', [reopened.sheets[0]!.comments.find((n) => n.row === 2)!])
    const removed = await JSZip.loadAsync(await reopened.save())
    const remaining = await removed.file(vmlPath)!.async('text')
    expect(remaining).not.toContain(photo)
    expect(remaining).toContain(control)
  })

  it('preserves a label line in authorless notes and recognizes literal authors installed by the editor', () => {
    const model = new SheetsNoteModel()
    const worksheet = {
      getNotes: () => Array.from(model.getSheetNotes('unit', 'sheet-1')!.values()),
      getRange: (row: number, col: number) => ({
        createOrUpdateNote: (note: ISheetNote) =>
          model.updateNote('unit', 'sheet-1', row, col, note),
      }),
    }
    const runtime = {
      univerAPI: { getActiveWorkbook: () => ({ getSheetBySheetId: () => worksheet }) },
    } as unknown as UniverRuntime
    const author = 'A long reviewer name '.repeat(4).trim()
    const comments = [
      { row: 0, column: 1, author: '', text: 'Checklist:\nVerify amount' },
      { row: 1, column: 1, author, text: 'Reviewer comment' },
      { row: 4, column: 1, author: 'Ada', text: 'A separate discussion',
        thread: { id: 'root', personId: 'ada', author: 'Ada', dT: '2026-01-01T00:00:00Z', done: true,
          replies: [{ id: 'reply', personId: 'bo', author: 'Bo', dT: '2026-01-02T00:00:00Z', text: 'Agreed', parentId: 'root' }] } },
    ]
    const file = { sheets: [{ id: 'sheet-1', comments }] } as LazyWorkbookState['file']
    const editJournal = createEditJournal()
    editJournal.noteDirty.add('sheet-1')
    applyWorkbookNotes(runtime, file)
    model.updateNotePosition('unit', 'sheet-1', { row: 4, col: 1, newRow: 5, newCol: 1 })
    model.updateNote('unit', 'sheet-1', 1, 1, { note: author + ':\nRevised comment' })
    model.updateNote('unit', 'sheet-1', 2, 1, { note: 'TODO:\nReview before Friday' })
    const notes = collectNoteStates(runtime, { file, editJournal } as LazyWorkbookState)[0]!.notes
    expect(notes).toEqual([
      comments[0],
      { ...comments[1], text: 'Revised comment' },
      { ...comments[2], row: 5 },
      { row: 2, column: 1, author: '', text: 'TODO:\nReview before Friday' },
    ])
  })

  it('adds a note picture to VML, moves its anchor and removes the fill while keeping the text', async () => {
    const bytes = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGMQDDIGAAEOAJdPpIE1AAAAAElFTkSuQmCC', 'base64')
    const book = await openBrowserWorkbook(await buildEditFixture(), 'caption.xlsx')
    const note = { row: 4, column: 3, author: 'Ada', text: 'Receipt' }
    await book.applyNotes('Data', [{ ...note, picture: { kind: 'inline', mediaType: 'image/png',
      name: 'Receipt $&.png', base64: bytes.toString('base64'), widthPx: 160, heightPx: 80 } }])
    const written = await book.save()
    const file = await openBrowserWorkbook(written, 'pictured.xlsx')
    const picture = file.sheets[0]!.comments[0]!.picture
    expect(picture).toMatchObject({ kind: 'part', name: 'Receipt $&.png', mediaType: 'image/png', widthPx: 160, heightPx: 80 })
    if (picture?.kind !== 'part') throw new Error('A saved note needs a native picture fill')
    expect(Buffer.from(await file.readBinary(picture.mediaPath))).toEqual(bytes)
    await file.applyNotes('Data', [{ ...note, row: 5, picture }])
    const shifted = await openBrowserWorkbook(await file.save(), 'shifted.xlsx')
    expect(shifted.sheets[0]!.comments[0]).toMatchObject({ ...note, row: 5, picture })
    await shifted.applyNotes('Data', [{ ...note, row: 5, picture: null }])
    const cleared = await openBrowserWorkbook(await shifted.save(), 'cleared.xlsx')
    expect(cleared.sheets[0]!.comments).toEqual([{ ...note, row: 5 }])
  })

  it('is a no-op when clearing notes on a sheet that never had any', async () => {
    const plan = await planNotes([{ sheetName: 'Data', notes: [] }])
    expect([...plan.added.keys()].some((path) => path.includes('comments'))).toBe(false)
    expect(plan.replaced.has('xl/worksheets/sheet1.xml')).toBe(false)
  })
})
