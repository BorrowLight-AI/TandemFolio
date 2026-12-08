// @vitest-environment node
import { PDFDict, PDFDocument, PDFHexString, PDFName, PDFNumber, PDFString } from 'pdf-lib'
import { expect, it } from 'vitest'
import { loadPdfJsForNodeEvidence } from '../../../tests/visual/pdfjs-node-bootstrap'
import { applySaveRequest } from '../src/domain/save-pdf'
import type { SavePdfRequest } from '../src/shared/ipc'

const empty: SavePdfRequest = {
  path: 'bookmarks.pdf',
  markups: [],
  drawings: [],
  formValues: [],
  stamps: [],
}

async function outlineOf(bytes: Uint8Array) {
  const { getDocument } = await loadPdfJsForNodeEvidence()
  const task = getDocument({ data: Uint8Array.from(bytes) })
  try {
    const document = await task.promise
    const outline = (await document.getOutline()) ?? []
    return Promise.all(
      outline.map(async (item) => ({
        title: item.title,
        url: item.url,
        pageIndex: Array.isArray(item.dest) ? await document.getPageIndex(item.dest[0]) : undefined,
        dest: typeof item.dest === 'string' ? item.dest : undefined,
      })),
    )
  } finally {
    await task.destroy()
  }
}

it('adds a titled bookmark to an explicit page and retains its destination through reordering', async () => {
  const document = await PDFDocument.create()
  document.addPage([400, 300])
  document.addPage([500, 400])
  const { bytes } = await applySaveRequest(await document.save(), {
    ...empty,
    bookmarkEdits: [{ kind: 'add', title: '第二章', pageIndex: 1 }],
    pageOrder: [1, 0],
  })
  expect(await outlineOf(bytes)).toMatchObject([{ title: '第二章', pageIndex: 0 }])
})

it('renames nested bookmarks and removes siblings without changing named destinations or URI actions', async () => {
  const document = await PDFDocument.create()
  document.addPage([400, 300])
  const { context } = document
  const root = context.obj({ Type: 'Outlines', Count: 3 })
  const rootRef = context.register(root)
  document.catalog.set(PDFName.of('Outlines'), rootRef)
  const link = context.obj({
    Title: PDFHexString.fromText('Website'),
    Parent: rootRef,
    F: 2,
    Count: 1,
    A: { S: 'URI', URI: PDFString.of('https://example.org') },
  })
  const linkRef = context.register(link)
  const nested = context.obj({
    Title: PDFHexString.fromText('Named target'),
    Parent: linkRef,
    Dest: PDFString.of('Appendix'),
  })
  const nestedRef = context.register(nested)
  link.set(PDFName.of('First'), nestedRef)
  link.set(PDFName.of('Last'), nestedRef)
  const last = context.register(
    context.obj({ Title: PDFString.of('Remove'), Parent: rootRef, Prev: linkRef }),
  )
  link.set(PDFName.of('Next'), last)
  root.set(PDFName.of('First'), linkRef)
  root.set(PDFName.of('Last'), last)
  const initial = await document.save()
  const { bytes } = await applySaveRequest(initial, {
    ...empty,
    bookmarkEdits: [
      { kind: 'rename', path: [0, 0], title: '附录' },
      { kind: 'delete', path: [1] },
    ],
  })
  const back = await PDFDocument.load(bytes)
  const catalog = back.catalog.lookup(PDFName.of('Outlines'), PDFDict)
  const kept = back.context.lookup(linkRef, PDFDict)
  const child = back.context.lookup(nestedRef, PDFDict)
  expect(catalog.get(PDFName.of('Last'))).toBe(linkRef)
  expect(catalog.lookup(PDFName.of('Count'), PDFNumber).asNumber()).toBe(2)
  expect(kept.get(PDFName.of('Next'))).toBeUndefined()
  expect(
    kept.lookup(PDFName.of('A'), PDFDict).lookup(PDFName.of('URI'), PDFString).decodeText(),
  ).toBe('https://example.org')
  expect(kept.lookup(PDFName.of('F'), PDFNumber).asNumber()).toBe(2)
  expect(child.lookup(PDFName.of('Title'), PDFHexString).decodeText()).toBe('附录')
  expect(child.lookup(PDFName.of('Dest'), PDFString).decodeText()).toBe('Appendix')
})

it('drops edited bookmarks targeting removed pages and rejects a stale item before saving', async () => {
  const file = await PDFDocument.create()
  file.addPage([100, 100])
  file.addPage([200, 200])
  const source = await file.save()
  const saved = await applySaveRequest(source, {
    ...empty,
    bookmarkEdits: [
      { kind: 'add', title: 'Remove me', pageIndex: 0 },
      { kind: 'add', title: 'Keep me', pageIndex: 1 },
    ],
    deletedPages: [0],
  })
  expect(await outlineOf(saved.bytes)).toMatchObject([{ title: 'Keep me', pageIndex: 0 }])
  await expect(
    applySaveRequest(saved.bytes, {
      ...empty,
      bookmarkEdits: [{ kind: 'rename', path: [0], title: 'Wrong', expectedTitle: 'Remove me' }],
    }),
  ).rejects.toThrow('title')
  await expect(
    applySaveRequest(saved.bytes, {
      ...empty,
      bookmarkEdits: [{ kind: 'add', title: 'Past end', pageIndex: 1 }],
    }),
  ).rejects.toThrow('page')
})
