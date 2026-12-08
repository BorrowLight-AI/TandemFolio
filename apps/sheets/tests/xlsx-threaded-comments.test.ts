import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { blankXlsxBuffer } from '../src/gateway/csv-import'
import { openBrowserWorkbook } from '../src/host/browser-workbook'

const ns = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments'
const rel = 'http://schemas.microsoft.com/office/2017/10/relationships'
const root = '{00000000-0000-4000-8000-000000000001}'
const reply = '{00000000-0000-4000-8000-000000000002}'
const ada = '{10000000-0000-4000-8000-000000000001}'
const bo = '{10000000-0000-4000-8000-000000000002}'
const at = '2026-09-14T12:13:14Z'
const people = `<personList xmlns="${ns}"><person displayName="Ada" id="${ada}" userId="local-A" providerId="None"/><person displayName="Bo" id="${bo}" userId="local-B" providerId="None"/></personList>`
const threads = `<ThreadedComments xmlns="${ns}"><threadedComment ref="C2" id="${root}" personId="${ada}" dT="${at}" done="1"><text>Check the total</text></threadedComment><threadedComment ref="C2" id="${reply}" personId="${bo}" parentId="${root}" dT="${at}"><text>Agreed &amp; checked</text></threadedComment></ThreadedComments>`

async function reviewWorkbook() {
  const zip = await JSZip.loadAsync(await blankXlsxBuffer())
  const rels = 'xl/_rels/workbook.xml.rels'
  zip.file(
    rels,
    (await zip.file(rels)!.async('string')).replace(
      '</Relationships>',
      `<Relationship Id="authors" Type="${rel}/person" Target="persons/team.xml"/></Relationships>`,
    ),
  )
  zip.file(
    'xl/worksheets/_rels/sheet1.xml.rels',
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="comments" Type="${rel}/threadedComment" Target="../threadedComments/review.xml"/></Relationships>`,
  )
  const types = '[Content_Types].xml'
  zip.file(
    types,
    (await zip.file(types)!.async('string')).replace(
      '</Types>',
      '<Override PartName="/xl/persons/team.xml" ContentType="application/vnd.ms-excel.person+xml"/><Override PartName="/xl/threadedComments/review.xml" ContentType="application/vnd.ms-excel.threadedcomments+xml"/></Types>',
    ),
  )
  zip.file('xl/persons/team.xml', people)
  zip.file('xl/threadedComments/review.xml', threads)
  return zip.generateAsync({ type: 'uint8array' })
}

describe('native worksheet comment threads', () => {
  it('removes the last thread and its references while keeping other worksheet relationships and people', async () => {
    const zip = await JSZip.loadAsync(await reviewWorkbook())
    const path = 'xl/worksheets/_rels/sheet1.xml.rels'
    const link =
      '<p:Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/>'
    zip.file(
      path,
      `<p:Relationships xmlns:p="http://schemas.openxmlformats.org/package/2006/relationships"><p:Relationship Type='${rel}/threadedComment' Id='rId1' Target='../threadedComments/review.xml'/>${link}</p:Relationships>`,
    )
    const typesPath = '[Content_Types].xml'
    zip.file(
      typesPath,
      (await zip.file(typesPath)!.async('string')).replace(
        'PartName="/xl/threadedComments/review.xml"',
        "PartName='/xl/threadedComments/review.xml'",
      ),
    )
    const book = await openBrowserWorkbook(
      await zip.generateAsync({ type: 'uint8array' }),
      'remove-last.xlsx',
    )
    expect(book.sheets[0]!.comments[0]?.thread?.id).toBe(root)
    await book.applyNotes('Sheet1', [])
    const saved = await JSZip.loadAsync(await book.save())
    expect(saved.file('xl/threadedComments/review.xml')).toBeNull()
    expect(await saved.file(path)!.async('string')).not.toContain('threadedComment')
    expect(await saved.file(path)!.async('string')).toContain(link)
    expect(await saved.file(typesPath)!.async('string')).not.toContain('review.xml')
    expect(await saved.file('xl/persons/team.xml')!.async('string')).toBe(people)
  })
  it('opens the root, reply authors and resolution even when a legacy note mirror is absent', async () => {
    const book = await openBrowserWorkbook(await reviewWorkbook(), 'review.xlsx')
    expect(book.sheets[0]!.comments).toMatchObject([
      {
        row: 1,
        column: 2,
        author: 'Ada',
        text: 'Check the total',
        thread: {
          id: root,
          personId: ada,
          dT: at,
          done: true,
          replies: [{ id: reply, personId: bo, author: 'Bo', dT: at, text: 'Agreed & checked' }],
        },
      },
    ])
    const saved = await JSZip.loadAsync(await book.save())
    expect(await saved.file('xl/threadedComments/review.xml')!.async('string')).toBe(threads)
    expect(await saved.file('xl/persons/team.xml')!.async('string')).toBe(people)
  })
  it('saves a new reply and the reopened status in the native part, person list and legacy mirror', async () => {
    const book = await openBrowserWorkbook(await reviewWorkbook(), 'review.xlsx')
    const note = book.sheets[0]!.comments[0]!
    const third = {
      id: '{00000000-0000-4000-8000-000000000003}',
      personId: '{10000000-0000-4000-8000-000000000003}',
      author: 'Lin',
      dT: at,
      text: 'Updated <$1>',
      parentId: root,
    }
    await book.applyNotes('Sheet1', [
      {
        ...note,
        thread: { ...note.thread!, done: false, replies: [...note.thread!.replies, third] },
      },
    ])
    const bytes = await book.save()
    const saved = await JSZip.loadAsync(bytes)
    const sheet = await saved.file('xl/worksheets/sheet1.xml')!.async('string')
    expect(sheet).toContain(
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
    )
    const result = await openBrowserWorkbook(bytes, 'reopened.xlsx')
    expect(result.sheets[0]!.comments).toMatchObject([
      {
        author: 'Ada',
        text: 'Check the total',
        thread: { id: root, done: false, replies: [{ id: reply, author: 'Bo' }, third] },
      },
    ])
    expect(await saved.file('xl/persons/team.xml')!.async('string')).toContain('displayName="Lin"')
    const mirrored = Object.keys(saved.files).find((path) => /^xl\/comments\d+\.xml$/.test(path))
    const mirror = await saved.file(mirrored!)!.async('string')
    expect(mirror).toContain('tc=' + root)
    expect(mirror).toContain('Updated &lt;$1&gt;')
  })
  it('preserves imported mentions, nested reply ownership, and namespaced parts during a neighboring edit', async () => {
    const zip = await JSZip.loadAsync(await reviewWorkbook())
    const thirdId = '{00000000-0000-4000-8000-000000000003}'
    const mention =
      '<tc:mentions><tc:mention personId="' + bo + '" startIndex="0" length="2"/></tc:mentions>'
    const nested = `<tc:threadedComment ref='C2' id='${thirdId}' parentId='${reply}' personId='${ada}' dT='${at}'><tc:text>Second reply</tc:text></tc:threadedComment>`
    const native = threads
      .replace(/<(\/?)(ThreadedComments|threadedComment|text)(?=[\s>])/g, '<$1tc:$2')
      .replace('xmlns=', 'xmlns:tc=')
      .replace('done="1"', "done='true'")
      .replace('</tc:text>', '</tc:text>' + mention)
      .replace('</tc:ThreadedComments>', nested + '</tc:ThreadedComments>')
    zip.file('xl/threadedComments/review.xml', native)
    zip.file(
      'xl/persons/team.xml',
      people
        .replace(/<(\/?)(personList|person)(?=[\s>])/g, '<$1tc:$2')
        .replace('xmlns=', 'xmlns:tc='),
    )
    const relsPath = 'xl/worksheets/_rels/sheet1.xml.rels'
    zip.file(
      relsPath,
      (await zip.file(relsPath)!.async('string')).replace(
        '../threadedComments/review.xml',
        '/xl/threadedComments/review.xml',
      ),
    )
    const book = await openBrowserWorkbook(
      await zip.generateAsync({ type: 'uint8array' }),
      'mentioned.xlsx',
    )
    const note = book.sheets[0]!.comments[0]!
    expect(note.thread?.replies.at(-1)?.parentId).toBe(reply)
    const added = {
      id: '{00000000-0000-4000-8000-000000000004}',
      personId: '{10000000-0000-4000-8000-000000000003}',
      author: 'Li$&',
      dT: at,
      text: 'Approved',
      parentId: root,
    }
    await book.applyNotes('Sheet1', [
      {
        ...note,
        thread: { ...note.thread!, done: false, replies: [...note.thread!.replies, added] },
      },
    ])
    const bytes = await book.save()
    const saved = await JSZip.loadAsync(bytes)
    const part = await saved.file('xl/threadedComments/review.xml')!.async('string')
    expect(part).toContain(mention)
    expect(part).toContain(nested)
    expect(part.match(/<tc:threadedComment\s/g)).toHaveLength(4)
    expect(await saved.file('xl/persons/team.xml')!.async('string')).toContain(
      'displayName="Li$&amp;"',
    )
    const reopened = await openBrowserWorkbook(bytes, 'reopened.xlsx')
    expect(reopened.sheets[0]!.comments[0]!.thread).toMatchObject({
      done: false,
      replies: [{ id: reply }, { id: thirdId, parentId: reply }, added],
    })
  })
})
