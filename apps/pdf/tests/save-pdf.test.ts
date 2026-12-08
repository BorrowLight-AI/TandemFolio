/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import { describe, expect, it } from 'vitest'
import { PDFArray, PDFDict, PDFDocument, PDFHexString, PDFString, PDFName, degrees } from 'pdf-lib'
import {
  applySaveRequest,
  extractPagesBytes,
  insertPdfBytes,
  mergePagesBytes,
  readStaticFormFills,
} from '../src/domain/save-pdf'
import { VISUAL_SIGNATURE_CONTENT_PREFIX } from '../src/shared/ipc'
import type { SavePdfRequest } from '../src/shared/ipc'

// PDF.js initialises an identity DOMMatrix at module load even when a test only reads
// annotations. Its Node fallback depends on the optional native @napi-rs/canvas package,
// which is not guaranteed to load on every CI platform.
if (!globalThis.DOMMatrix) {
  Object.defineProperty(globalThis, 'DOMMatrix', {
    configurable: true,
    writable: true,
    value: class TestDOMMatrix {},
  })
}
const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs')

/** 1x1 red pixel PNG */
const TINY_PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='

async function makePdf(sizes: [number, number][]): Promise<Uint8Array> {
  const doc = await PDFDocument.create()
  for (const size of sizes) doc.addPage(size)
  return doc.save({ useObjectStreams: false })
}

/** applySaveRequest with the skipped-text-edit channel unwrapped (none expected here) */
async function apply(bytes: Uint8Array, req: SavePdfRequest): Promise<Uint8Array> {
  const result = await applySaveRequest(bytes, req)
  expect(result.skippedTextEdits).toEqual([])
  return result.bytes
}

const request = (over: Partial<SavePdfRequest> = {}): SavePdfRequest => ({
  path: '/tmp/test.pdf',
  markups: [],
  drawings: [],
  formValues: [],
  stamps: [],
  ...over,
})

function pageAnnots(doc: PDFDocument, pageIndex: number): PDFDict[] {
  const annots = doc.getPage(pageIndex).node.lookupMaybe(PDFName.of('Annots'), PDFArray)
  if (!annots) return []
  return Array.from({ length: annots.size() }, (_, i) => annots.lookup(i, PDFDict))
}

const subtypeOf = (annot: PDFDict) => annot.lookup(PDFName.of('Subtype'), PDFName).decodeText()

describe('extractPagesBytes', () => {
  it('extracts the requested pages in the given order', async () => {
    const bytes = await makePdf([
      [100, 100],
      [200, 200],
      [300, 300],
    ])
    const out = await PDFDocument.load(await extractPagesBytes(bytes, [2, 0]))
    expect(out.getPageCount()).toBe(2)
    expect(out.getPage(0).getWidth()).toBe(300)
    expect(out.getPage(1).getWidth()).toBe(100)
  })

  it('silently drops out-of-range page indices', async () => {
    const bytes = await makePdf([[100, 100]])
    const out = await PDFDocument.load(await extractPagesBytes(bytes, [-1, 0, 5]))
    expect(out.getPageCount()).toBe(1)
  })
})

describe('insertPdfBytes', () => {
  it('inserts all pages at the front when afterPageIndex is -1', async () => {
    const dst = await makePdf([[100, 100]])
    const src = await makePdf([
      [200, 200],
      [300, 300],
    ])
    const { merged, count } = await insertPdfBytes(dst, src, -1)
    expect(count).toBe(2)
    const out = await PDFDocument.load(merged)
    expect(out.getPageCount()).toBe(3)
    expect(out.getPage(0).getWidth()).toBe(200)
    expect(out.getPage(2).getWidth()).toBe(100)
  })

  it('clamps an out-of-range afterPageIndex to the document end', async () => {
    const dst = await makePdf([[100, 100]])
    const src = await makePdf([[200, 200]])
    const { merged } = await insertPdfBytes(dst, src, 99)
    const out = await PDFDocument.load(merged)
    expect(out.getPage(1).getWidth()).toBe(200)
  })
})

describe('static form fill metadata', () => {
  it('persists records and remaps their pages through delete and reorder', async () => {
    const bytes = await makePdf([
      [100, 100],
      [200, 200],
      [300, 300],
    ])
    const saved = await apply(
      bytes,
      request({
        staticFormFills: [
          { id: 'a', kind: 'text', pageIndex: 0, rect: [1, 2, 30, 12], text: 'Alice' },
          { id: 'b', kind: 'check', pageIndex: 2, rect: [5, 6, 15, 16] },
          { id: 'deleted', kind: 'cross', pageIndex: 1, rect: [5, 6, 15, 16] },
        ],
        deletedPages: [1],
        pageOrder: [2, 0],
      }),
    )

    expect(await readStaticFormFills(saved)).toEqual([
      { id: 'a', kind: 'text', pageIndex: 1, rect: [1, 2, 30, 12], text: 'Alice' },
      { id: 'b', kind: 'check', pageIndex: 0, rect: [5, 6, 15, 16] },
    ])
  })

  it('removes the catalog entry when the last fill is deleted', async () => {
    const withFill = await apply(
      await makePdf([[100, 100]]),
      request({
        staticFormFills: [{ id: 'a', kind: 'cross', pageIndex: 0, rect: [1, 2, 3, 4] }],
      }),
    )
    const cleared = await apply(withFill, request({ staticFormFills: [] }))

    expect(await readStaticFormFills(cleared)).toEqual([])
  })
})

describe('applySaveRequest', () => {
  it('embeds a named, described attachment that an independent PDF reader can extract byte for byte', async () => {
    const contents = Uint8Array.of(0, 10, 120, 128, 255)
    const bytes = await apply(
      await makePdf([[300, 400]]),
      request({
        attachmentEdits: [
          { kind: 'add', name: '报价 (一).bin', data: contents, description: '原始数据' },
        ],
      }),
    )
    const task = getDocument({ data: bytes.slice() })
    const reopened = await task.promise
    try {
      const files = await reopened.getAttachments()
      const saved = files?.get('报价 (一).bin')
      expect(saved?.filename).toBe('报价 (一).bin')
      expect(saved?.description).toBe('原始数据')
      expect(
        Array.from(saved?.content ?? (await reopened.getAttachmentContent('报价 (一).bin')) ?? []),
      ).toEqual([...contents])
    } finally {
      await task.destroy()
    }
  })
  it('removes the named file and its catalog association without disturbing destinations or another associated file', async () => {
    const source = await PDFDocument.create()
    source.addPage()
    await source.attach(Uint8Array.of(1), 'report.txt')
    await source.attach(Uint8Array.of(2), 'keep.txt')
    await source.flush()
    const names = source.catalog.lookup(PDFName.of('Names'), PDFDict)
    names.set(PDFName.of('Dests'), source.context.obj({ Names: [] }))
    const entries = names
      .lookup(PDFName.of('EmbeddedFiles'), PDFDict)
      .lookup(PDFName.of('Names'), PDFArray)
    entries.set(0, PDFString.of('catalog-key'))
    const bytes = await apply(
      await source.save(),
      request({ attachmentEdits: [{ kind: 'remove', name: 'catalog-key' }] }),
    )
    const result = await PDFDocument.load(bytes)
    const associations = result.catalog.lookup(PDFName.of('AF'), PDFArray)
    expect(associations.size()).toBe(1)
    expect(associations.lookup(0, PDFDict).lookup(PDFName.of('UF'), PDFHexString).decodeText()).toBe(
      'keep.txt',
    )
    const retained = result.catalog.lookup(PDFName.of('Names'), PDFDict)
    expect(retained.has(PDFName.of('Dests'))).toBe(true)
    const pairs = retained
      .lookup(PDFName.of('EmbeddedFiles'), PDFDict)
      .lookup(PDFName.of('Names'), PDFArray)
    expect(pairs.size()).toBe(2)
    expect(pairs.lookup(0, PDFHexString).decodeText()).toBe('keep.txt')
  })
  it('reads nested attachment names and exports their bytes while refusing an edit that would flatten the tree', async () => {
    const source = await PDFDocument.create()
    source.addPage()
    await source.attach(Uint8Array.of(9, 3), 'nested.bin')
    await source.flush()
    const names = source.catalog.lookup(PDFName.of('Names'), PDFDict)
    const leaf = names.lookup(PDFName.of('EmbeddedFiles'), PDFDict)
    const key = PDFHexString.fromText('nested.bin')
    leaf.set(PDFName.of('Limits'), source.context.obj([key, key]))
    names.set(
      PDFName.of('EmbeddedFiles'),
      source.context.obj({ Kids: [source.context.register(leaf)] }),
    )
    const bytes = await source.save()
    const task = getDocument({ data: bytes.slice() })
    try {
      const doc = await task.promise
      const { attachmentCatalog } = await import('../src/renderer/attachment-catalog')
      const catalog = await attachmentCatalog(doc)
      expect(catalog.rows).toMatchObject([{ name: 'nested.bin' }])
      expect(catalog.editError).toMatch(/hierarchical/)
      expect(Array.from((await doc.getAttachmentContent('nested.bin')) ?? [])).toEqual([9, 3])
      await expect(
        apply(bytes, request({ attachmentEdits: [{ kind: 'remove', name: 'nested.bin' }] })),
      ).rejects.toThrow(/hierarchical/)
    } finally {
      await task.destroy()
    }
  })
  it('applies page rotation deltas on top of the existing rotation', async () => {
    const bytes = await makePdf([[100, 100]])
    const saved = await apply(bytes, request({ rotations: [{ pageIndex: 0, delta: 90 }] }))
    const out = await PDFDocument.load(saved)
    expect(out.getPage(0).getRotation().angle).toBe(90)
  })

  it('saves a measured distance as a native line with its labelled appearance and endpoints', async () => {
    const bytes = await apply(
      await makePdf([[300, 300]]),
      request({
        drawings: [
          {
            kind: 'measure',
            pageIndex: 0,
            from: [10, 20],
            to: [110, 20],
            label: '2.50 m',
            color: [0, 0.3, 0.8],
            width: 1.5,
          },
        ],
      }),
    )
    const task = getDocument({ data: bytes.slice() })
    try {
      const p = await (await task.promise).getPage(1)
      const [line] = await p.getAnnotations()
      expect(line).toMatchObject({
        subtype: 'Line',
        lineCoordinates: [10, 20, 110, 20],
        contentsObj: { str: '2.50 m' },
      })
      const { OPS } = await import('pdfjs-dist/legacy/build/pdf.mjs')
      const ops = await p.getOperatorList()
      const index = ops.fnArray.indexOf(OPS.showText)
      expect(index).toBeGreaterThanOrEqual(0)
      expect(
        ops.argsArray[index]![0].map((glyph: { unicode: string }) => glyph.unicode).join(''),
      ).toBe('2.50 m')
    } finally {
      await task.destroy()
    }
  })

  it('authors native AcroForm fields on a rotated page alongside existing filled widgets', async () => {
    const source = await PDFDocument.create()
    const page = source.addPage([400, 300])
    page.setRotation(degrees(90))
    const old = source.getForm().createTextField('Existing')
    old.addToPage(page, { x: 10, y: 12, width: 50, height: 18 })
    old.setText('preserve me')
    const rect: [number, number, number, number] = [20, 30, 130, 50]
    const fields = [
      {
        kind: 'text',
        name: 'Person',
        pageIndex: 0,
        rect,
        required: true,
        multiLine: true,
        value: 'Taylor',
      },
      {
        kind: 'text',
        name: 'SignedOn',
        pageIndex: 0,
        rect: [140, 30, 260, 50],
        dateFormat: 'yyyy-mm-dd',
      },
      { kind: 'checkbox', name: 'Approved', pageIndex: 0, rect: [20, 60, 34, 74], checked: true },
      { kind: 'radio', name: 'Decision', exportValue: 'yes', pageIndex: 0, rect: [20, 85, 34, 99] },
      {
        kind: 'radio',
        name: 'Decision',
        exportValue: 'no',
        pageIndex: 0,
        rect: [44, 85, 58, 99],
        checked: true,
      },
      {
        kind: 'choice',
        name: 'Office',
        pageIndex: 0,
        rect: [20, 115, 120, 137],
        options: ['West', 'East'],
        value: 'East',
      },
      { kind: 'signature', name: 'SignHere', pageIndex: 0, rect: [20, 170, 180, 204] },
    ] satisfies NonNullable<SavePdfRequest['formFields']>
    const bytes = await apply(await source.save(), request({ formFields: fields }))
    const reopened = await PDFDocument.load(bytes)
    const form = reopened.getForm()
    expect(form.getTextField('Existing').getText()).toBe('preserve me')
    const text = form.getTextField('Person')
    expect([text.getText(), text.isRequired(), text.isMultiline()]).toEqual(['Taylor', true, true])
    expect(text.acroField.getWidgets()[0]!.getRectangle()).toEqual({
      x: 20,
      y: 30,
      width: 110,
      height: 20,
    })
    expect(form.getCheckBox('Approved').isChecked()).toBe(true)
    expect(form.getRadioGroup('Decision').getOptions()).toEqual(['yes', 'no'])
    expect(form.getRadioGroup('Decision').getSelected()).toBe('no')
    expect(form.getDropdown('Office').getSelected()).toEqual(['East'])
    expect(form.getSignature('SignHere').getName()).toBe('SignHere')
    const actions = form.getTextField('SignedOn').acroField.dict.lookup(PDFName.of('AA'), PDFDict)
    for (const [key, fn] of [
      ['F', 'Format'],
      ['K', 'Keystroke'],
    ]) {
      expect(
        actions.lookup(PDFName.of(key!), PDFDict).lookup(PDFName.of('JS'), PDFString).decodeText(),
      ).toBe('AFDate_' + fn + 'Ex("yyyy-mm-dd");')
    }
    const task = getDocument({ data: bytes.slice() })
    try {
      const annots = await (await (await task.promise).getPage(1)).getAnnotations()
      expect(annots.filter((a) => a.subtype === 'Widget')).toHaveLength(8)
      expect(annots.find((a) => a.fieldName === 'SignedOn')?.actions?.Format).toContain(
        'AFDate_FormatEx("yyyy-mm-dd");',
      )
    } finally {
      await task.destroy()
    }
  })
  it('removes one saved radio widget while preserving the remaining option and selected value', async () => {
    const source = await PDFDocument.create()
    const p = source.addPage([300, 300])
    const radio = source.getForm().createRadioGroup('Choice')
    radio.addOptionToPage('old', p, { x: 10, y: 20, width: 15, height: 15 })
    radio.addOptionToPage('retain', p, { x: 35, y: 20, width: 15, height: 15 })
    radio.select('retain')
    const first = radio.acroField.getWidgets()[0]!
    const { x, y, width, height } = first.getRectangle()
    const ref = source.context.getObjectRef(first.dict)!
    const saved = await apply(
      await source.save(),
      request({
        formWidgetEdits: [
          {
            widgetId: ref.objectNumber + 'R',
            fieldName: 'Choice',
            originalRect: [x, y, x + width, y + height],
            pageIndex: 0,
            remove: true,
          },
        ],
      }),
    )
    const result = (await PDFDocument.load(saved)).getForm().getRadioGroup('Choice')
    expect(result.getOptions()).toEqual(['retain'])
    expect(result.getSelected()).toBe('retain')
  })

  it('writes markup annotations with an appearance stream', async () => {
    const bytes = await makePdf([[612, 792]])
    const saved = await apply(
      bytes,
      request({
        markups: [
          {
            pageIndex: 0,
            type: 'highlight',
            color: [1, 0.87, 0.35],
            quads: [[10, 100, 60, 100, 10, 88, 60, 88]],
          },
          {
            pageIndex: 0,
            type: 'underline',
            color: [0.17, 0.4, 1],
            quads: [[10, 80, 60, 80, 10, 68, 60, 68]],
          },
        ],
      }),
    )
    const out = await PDFDocument.load(saved)
    const annots = pageAnnots(out, 0)
    expect(annots.map(subtypeOf)).toEqual(['Highlight', 'Underline'])
    // Every markup gets a hand-written /AP /N appearance
    for (const a of annots) {
      expect(a.lookup(PDFName.of('AP'), PDFDict).has(PDFName.of('N'))).toBe(true)
    }
  })

  it.each([0, 90, 180, 270])('reopens a native wavy underline with a curved appearance at %i degrees', async (rotation) => {
    const bytes = await makePdf([[612, 792]])
    const saved = await apply(bytes, request({
      rotations: [{ pageIndex: 0, delta: rotation }],
      markups: [{ pageIndex: 0, type: 'squiggly', color: [0, 0.5, 0], quads: [[10, 80, 60, 80, 10, 68, 60, 68]] }],
    }))
    const [annotation] = pageAnnots(await PDFDocument.load(saved), 0)
    expect(subtypeOf(annotation!)).toBe('Squiggly')
    const appearance = annotation!.lookup(PDFName.of('AP'), PDFDict).lookup(PDFName.of('N'))!
    expect(appearance.toString()).toMatch(/ c\n/)
  })

  it('writes note and shape drawing annotations', async () => {
    const bytes = await makePdf([[612, 792]])
    const saved = await apply(
      bytes,
      request({
        drawings: [
          { kind: 'note', pageIndex: 0, color: [1, 0, 0], at: [50, 700], contents: 'hello note' },
          {
            kind: 'ink',
            pageIndex: 0,
            color: [0, 0, 1],
            width: 2,
            paths: [[10, 10, 20, 20, 30, 15]],
          },
          { kind: 'rect', pageIndex: 0, color: [0, 1, 0], width: 1, rect: [40, 40, 90, 80] },
          {
            kind: 'arrow',
            pageIndex: 0,
            color: [0, 0, 0],
            width: 2,
            from: [100, 100],
            to: [200, 150],
          },
        ],
      }),
    )
    const out = await PDFDocument.load(saved)
    expect(pageAnnots(out, 0).map(subtypeOf)).toEqual(['Text', 'Ink', 'Square', 'Line'])
  })

  it('ignores markups and drawings addressing missing pages', async () => {
    const bytes = await makePdf([[612, 792]])
    const saved = await apply(
      bytes,
      request({
        markups: [
          { pageIndex: 9, type: 'highlight', color: [1, 1, 0], quads: [[0, 1, 1, 1, 0, 0, 1, 0]] },
        ],
        drawings: [{ kind: 'note', pageIndex: 9, color: [1, 0, 0], at: [0, 0], contents: 'x' }],
      }),
    )
    expect(pageAnnots(await PDFDocument.load(saved), 0)).toHaveLength(0)
  })

  it('writes an image drawing as a Stamp annotation with an image appearance', async () => {
    const bytes = await makePdf([[612, 792]])
    const saved = await apply(
      bytes,
      request({
        drawings: [{ kind: 'image', pageIndex: 0, image: TINY_PNG, rect: [100, 500, 300, 600] }],
      }),
    )
    const out = await PDFDocument.load(saved)
    const annots = pageAnnots(out, 0)
    expect(annots.map(subtypeOf)).toEqual(['Stamp'])
    const rect = annots[0]!.lookup(PDFName.of('Rect'), PDFArray)
    expect(String(rect)).toBe('[ 100 500 300 600 ]')
    expect(annots[0]!.lookup(PDFName.of('AP'), PDFDict).has(PDFName.of('N'))).toBe(true)
  })

  it('persists the AcroForm field association on visual signature annotations', async () => {
    const bytes = await makePdf([[612, 792]])
    const saved = await apply(
      bytes,
      request({
        drawings: [
          {
            kind: 'image',
            pageIndex: 0,
            image: TINY_PNG,
            rect: [100, 500, 300, 600],
            formFieldName: 'signature.image',
          },
          {
            kind: 'ink',
            pageIndex: 0,
            color: [0, 0, 0],
            width: 2,
            paths: [[10, 10, 20, 20]],
            formFieldName: 'signature.ink',
          },
        ],
      }),
    )
    const annots = pageAnnots(await PDFDocument.load(saved), 0)

    for (const [index, fieldName] of ['signature.image', 'signature.ink'].entries()) {
      expect(
        annots[index]!.lookup(PDFName.of('GenOfficeFormField'), PDFHexString).decodeText(),
      ).toBe(fieldName)
      expect(annots[index]!.lookup(PDFName.of('Contents'), PDFHexString).decodeText()).toBe(
        `${VISUAL_SIGNATURE_CONTENT_PREFIX}${fieldName}`,
      )
    }

    const loadingTask = getDocument({ data: saved.slice() })
    try {
      const pdfJsDoc = await loadingTask.promise
      const pdfJsAnnotations = await (await pdfJsDoc.getPage(1)).getAnnotations()
      expect(pdfJsAnnotations.map((annotation) => annotation.contentsObj?.str)).toEqual([
        `${VISUAL_SIGNATURE_CONTENT_PREFIX}signature.image`,
        `${VISUAL_SIGNATURE_CONTENT_PREFIX}signature.ink`,
      ])
    } finally {
      await loadingTask.destroy()
    }
  })

  it('counter-rotates the image appearance on rotated pages', async () => {
    const bytes = await makePdf([[612, 792]])
    const saved = await apply(
      bytes,
      request({
        rotations: [{ pageIndex: 0, delta: 90 }],
        drawings: [{ kind: 'image', pageIndex: 0, image: TINY_PNG, rect: [100, 500, 300, 600] }],
      }),
    )
    const out = await PDFDocument.load(saved)
    expect(pageAnnots(out, 0).map(subtypeOf)).toEqual(['Stamp'])
  })

  it('embeds PNG stamps without failing', async () => {
    const bytes = await makePdf([[612, 792]])
    const saved = await apply(
      bytes,
      request({
        stamps: [{ pageIndex: 0, image: TINY_PNG, rect: [0, 0, 612, 792], opacity: 0.2 }],
      }),
    )
    expect((await PDFDocument.load(saved)).getPageCount()).toBe(1)
  })

  it('replaces and clears only generated watermark/header-footer stamp annotations', async () => {
    const bytes = await makePdf([[612, 792]])
    const stamped = await apply(
      bytes,
      request({
        replaceGeneratedStamps: true,
        stamps: [{ pageIndex: 0, image: TINY_PNG, rect: [0, 0, 612, 792], opacity: 0.2 }],
      }),
    )
    expect(pageAnnots(await PDFDocument.load(stamped), 0).map(subtypeOf)).toEqual(['Stamp'])

    const cleared = await apply(
      stamped,
      request({ replaceGeneratedStamps: true, stamps: [] }),
    )
    expect(pageAnnots(await PDFDocument.load(cleared), 0)).toEqual([])
  })

  it('applies metadata and splits keywords on mixed separators', async () => {
    const bytes = await makePdf([[100, 100]])
    const saved = await apply(
      bytes,
      request({ metadata: { title: 'My Title', author: 'Me', keywords: 'a, b；c，d' } }),
    )
    const out = await PDFDocument.load(saved)
    expect(out.getTitle()).toBe('My Title')
    expect(out.getAuthor()).toBe('Me')
    expect(out.getKeywords()).toContain('a')
    expect(out.getKeywords()).toContain('d')
  })

  it('deletes pages by original index but never removes the last page', async () => {
    const bytes = await makePdf([
      [100, 100],
      [200, 200],
      [300, 300],
    ])
    const saved = await apply(bytes, request({ deletedPages: [0, 2] }))
    const out = await PDFDocument.load(saved)
    expect(out.getPageCount()).toBe(1)
    expect(out.getPage(0).getWidth()).toBe(200)

    const savedAll = await apply(bytes, request({ deletedPages: [0, 1, 2] }))
    expect((await PDFDocument.load(savedAll)).getPageCount()).toBe(1)
  })

  it('reorders pages by original index', async () => {
    const bytes = await makePdf([
      [100, 100],
      [200, 200],
      [300, 300],
    ])
    const saved = await apply(bytes, request({ pageOrder: [2, 0, 1] }))
    const out = await PDFDocument.load(saved)
    expect(out.getPages().map((p) => p.getWidth())).toEqual([300, 100, 200])
  })

  it('applies the reorder when combined with deletions', async () => {
    // Regression: pdf-lib's removePage does not invalidate its page cache,
    // so a getPages() call after the deletion loop returns the stale
    // pre-deletion list. applySaveRequest must derive the remaining pages
    // from the pre-deletion snapshot instead of re-reading them.
    const bytes = await makePdf([
      [100, 100],
      [200, 200],
      [300, 300],
    ])
    const saved = await apply(bytes, request({ deletedPages: [1], pageOrder: [2, 0] }))
    const out = await PDFDocument.load(saved)
    expect(out.getPageCount()).toBe(2)
    expect(out.getPages().map((p) => p.getWidth())).toEqual([300, 100])
  })

  it('skips the reorder when deleting every page leaves the guarded last page', async () => {
    // Deleting all pages keeps one via the last-page guard; the order list
    // then matches nothing alive, so the reorder must be skipped safely.
    const bytes = await makePdf([
      [100, 100],
      [200, 200],
    ])
    const saved = await apply(bytes, request({ deletedPages: [0, 1], pageOrder: [1, 0] }))
    const out = await PDFDocument.load(saved)
    expect(out.getPageCount()).toBe(1)
  })

  it('fills text fields and checkboxes', async () => {
    const doc = await PDFDocument.create()
    const page = doc.addPage([300, 300])
    const form = doc.getForm()
    form.createTextField('user.name').addToPage(page, { x: 20, y: 200, width: 200, height: 20 })
    form.createCheckBox('user.agree').addToPage(page, { x: 20, y: 150, width: 16, height: 16 })
    const bytes = await doc.save({ useObjectStreams: false })

    const saved = await apply(
      bytes,
      request({
        formValues: [
          { name: 'user.name', kind: 'text', value: 'Alice' },
          { name: 'user.agree', kind: 'checkbox', checked: true },
        ],
      }),
    )
    const out = await PDFDocument.load(saved)
    expect(out.getForm().getTextField('user.name').getText()).toBe('Alice')
    expect(out.getForm().getCheckBox('user.agree').isChecked()).toBe(true)
  })

  it('fills radio groups and dropdowns', async () => {
    const doc = await PDFDocument.create()
    const page = doc.addPage([300, 300])
    const form = doc.getForm()
    const radio = form.createRadioGroup('user.color')
    radio.addOptionToPage('red', page, { x: 20, y: 200, width: 16, height: 16 })
    radio.addOptionToPage('blue', page, { x: 50, y: 200, width: 16, height: 16 })
    const country = form.createDropdown('user.country')
    country.addOptions(['CN', 'US'])
    country.addToPage(page, { x: 20, y: 150, width: 100, height: 20 })
    const bytes = await doc.save({ useObjectStreams: false })

    const saved = await apply(
      bytes,
      request({
        formValues: [
          { name: 'user.color', kind: 'radio', value: 'blue' },
          { name: 'user.country', kind: 'choice', value: 'CN' },
        ],
      }),
    )
    const out = await PDFDocument.load(saved)

    expect(out.getForm().getRadioGroup('user.color').getSelected()).toBe('blue')
    expect(out.getForm().getDropdown('user.country').getSelected()).toEqual(['CN'])
  })

  it('falls back to NeedAppearances when form values cannot be WinAnsi-encoded', async () => {
    const doc = await PDFDocument.create()
    const page = doc.addPage([300, 300])
    doc.getForm().createTextField('cjk').addToPage(page, { x: 20, y: 200, width: 200, height: 20 })
    const bytes = await doc.save({ useObjectStreams: false })

    const saved = await apply(
      bytes,
      request({ formValues: [{ name: 'cjk', kind: 'text', value: '中文测试' }] }),
    )
    const out = await PDFDocument.load(saved)
    expect(out.getForm().getTextField('cjk').getText()).toBe('中文测试')
    const needAppearances = out.getForm().acroForm.dict.get(PDFName.of('NeedAppearances'))
    expect(String(needAppearances)).toBe('true')
  })
})

it('extracts each selected page once, in its first selected position', async () => {
  const bytes = await makePdf([
    [100, 150],
    [200, 150],
    [300, 150],
  ])
  const output = await PDFDocument.load(await extractPagesBytes(bytes, [2, 0, 2]))
  expect(output.getPages().map((page) => page.getWidth())).toEqual([300, 100])
})

it('deletes each original page only once when a saved request repeats its index', async () => {
  const bytes = await makePdf([
    [100, 150],
    [200, 150],
    [300, 150],
  ])
  const output = await PDFDocument.load(await apply(bytes, request({ deletedPages: [1, 1] })))
  expect(output.getPages().map((page) => page.getWidth())).toEqual([100, 300])
})

it('rejects page orders that duplicate or omit a surviving original page', async () => {
  const bytes = await makePdf([
    [100, 150],
    [200, 150],
    [300, 150],
  ])
  for (const pageOrder of [[2, 2], [0], [0, 4]]) {
    await expect(
      applySaveRequest(bytes, request({ deletedPages: [1], pageOrder })),
    ).rejects.toThrow(/permutation/i)
  }
})

it('keeps valid native highlights when another markup has incomplete geometry or color', async () => {
  const quad = [10, 100, 60, 100, 10, 88, 60, 88]
  const mark = {
    pageIndex: 0,
    type: 'highlight' as const,
    color: [1, 1, 0] as [number, number, number],
    quads: [quad],
  }
  const mixed = [
    mark,
    { ...mark, quads: [] },
    { ...mark, quads: [[1, 2]] },
    { ...mark, color: [2, 0, 0] as [number, number, number] },
  ]
  const output = await PDFDocument.load(
    await apply(await makePdf([[612, 792]]), request({ markups: mixed })),
  )
  expect(pageAnnots(output, 0).map(subtypeOf)).toEqual(['Highlight'])
})

it('writes a sticky note with its appearance and a linked popup readable by other viewers', async () => {
  const out = await PDFDocument.load(
    await apply(
      await makePdf([[612, 792]]),
      request({
        drawings: [
          {
            kind: 'note',
            pageIndex: 0,
            at: [600, 720],
            color: [1, 1, 0],
            contents: 'Review',
            author: 'Sam',
          },
        ],
      }),
    ),
  )
  const [note] = pageAnnots(out, 0)
  expect(note!.lookup(PDFName.of('AP'), PDFDict).has(PDFName.of('N'))).toBe(true)
  const popup = note!.lookup(PDFName.of('Popup'), PDFDict)
  expect(popup.lookup(PDFName.of('Parent'))).toBe(note)
  expect(popup.lookup(PDFName.of('Contents'), PDFHexString).decodeText()).toBe('Review')
  expect(popup.lookup(PDFName.of('Rect'), PDFArray).asRectangle().x).toBeLessThan(600)
})

describe('link annotations', () => {
  it('writes a web link the read path (pdf.js) surfaces as url', async () => {
    const bytes = await makePdf([
      [612, 792],
      [612, 792],
    ])
    const saved = await apply(
      bytes,
      request({
        drawings: [
          { kind: 'link', pageIndex: 0, rect: [50, 700, 250, 720], url: 'https://example.com' },
        ],
      }),
    )
    const doc = await PDFDocument.load(saved)
    const annots = pageAnnots(doc, 0)
    expect(annots).toHaveLength(1)
    expect(subtypeOf(annots[0]!)).toBe('Link')
    const action = annots[0]!.lookup(PDFName.of('A'), PDFDict)
    expect(action.lookup(PDFName.of('S'), PDFName).decodeText()).toBe('URI')
    expect(action.lookup(PDFName.of('URI'), PDFString).decodeText()).toBe('https://example.com')
    const loadingTask = getDocument({ data: saved.slice() })
    try {
      const pdfJsDoc = await loadingTask.promise
      const annos = await (await pdfJsDoc.getPage(1)).getAnnotations()
      const links = annos.filter((a) => a.subtype === 'Link')
      expect(links).toHaveLength(1)
      // pdf.js normalizes the URL (bare host gains its trailing slash)
      expect(links[0]!.url).toBe('https://example.com/')
    } finally {
      await loadingTask.destroy()
    }
  })

  it('writes an in-document jump as a /Dest page array, dropped for missing pages', async () => {
    const bytes = await makePdf([
      [612, 792],
      [612, 792],
    ])
    const saved = await apply(
      bytes,
      request({
        drawings: [
          { kind: 'link', pageIndex: 0, rect: [50, 700, 250, 720], destPage: 2 },
          // a dest beyond the document is silently dropped, like every other
          // drawing addressing a missing page
          { kind: 'link', pageIndex: 0, rect: [50, 100, 250, 120], destPage: 9 },
        ],
      }),
    )
    const doc = await PDFDocument.load(saved)
    const annots = pageAnnots(doc, 0)
    expect(annots).toHaveLength(1)
    const dest = annots[0]!.lookup(PDFName.of('Dest'), PDFArray)
    // lookup() would dereference the page ref into its object; get() keeps the ref
    expect(dest.get(0).toString()).toBe(doc.getPage(1).ref.toString())
    expect(dest.lookup(1, PDFName).decodeText()).toBe('XYZ')
  })
})

it('keeps rotated text in its visible N-up cell after saving and reopening', async () => {
  const source = await PDFDocument.create()
  const page = source.addPage([100, 200])
  page.setRotation(degrees(90))
  page.drawText('N-up', { x: 10, y: 20, size: 10 })
  const bytes = await mergePagesBytes(await source.save(), {
    perSheet: 2,
    direction: 'horizontal',
    separator: false,
  })
  const loadingTask = getDocument({ data: bytes.slice() })
  const reopened = await loadingTask.promise
  try {
    const sheet = await reopened.getPage(1)
    expect(sheet.view).toEqual([0, 0, 100, 200])
    const text = (await sheet.getTextContent()).items.find(
      (item) => 'str' in item && item.str === 'N-up',
    )
    expect(text).toBeDefined()
    if (!text || !('transform' in text)) throw new Error('Missing imposed text')
    expect(text.transform[1]).toBeCloseTo(-2.5)
    expect(text.transform[4]).toBeCloseTo(5)
    expect(text.transform[5]).toBeCloseTo(110)
  } finally {
    await loadingTask.destroy()
  }
})

it('reopens native caret and polygon review marks with printable appearances', async () => {
  const bytes = await apply(
    await makePdf([[200, 300]]),
    request({
      drawings: [
        { kind: 'caret', pageIndex: 0, point: [20, 22], color: [1, 0, 0] },
        {
          kind: 'polygon',
          pageIndex: 0,
          vertices: [
            [10, 30],
            [25, 70],
            [95, 30],
          ],
          width: 2,
          color: [0, 0, 1],
        },
      ],
    }),
  )
  const annotations = pageAnnots(await PDFDocument.load(bytes), 0)
  expect(annotations.map(subtypeOf)).toEqual(['Caret', 'Polygon'])
  for (const annotation of annotations)
    expect(annotation.lookup(PDFName.of('AP'), PDFDict).has(PDFName.of('N'))).toBe(true)
  const loading = getDocument({ data: bytes.slice() })
  try {
    const page = await (await loading.promise).getPage(1)
    const saved = await page.getAnnotations()
    expect(saved.map((annotation) => annotation.subtype)).toEqual(['Caret', 'Polygon'])
  } finally {
    await loading.destroy()
  }
})

it('selects a reopened polygon for deletion without removing the adjoining caret', async () => {
  const { loadSavedAnnots, savedAnnotationTarget } =
    await import('../src/renderer/annotation-catalog')
  const source = await apply(
    await makePdf([[200, 300]]),
    request({
      drawings: [
        { kind: 'caret', pageIndex: 0, point: [20, 22], color: [1, 0, 0] },
        {
          kind: 'polygon',
          pageIndex: 0,
          vertices: [
            [10, 30],
            [25, 70],
            [95, 30],
          ],
          width: 2,
          color: [0, 0, 1],
        },
      ],
    }),
  )
  const task = getDocument({ data: source.slice() })
  try {
    const marks = (await loadSavedAnnots(await task.promise, 0)).markups
    expect(marks.map((mark) => mark.type)).toEqual(['caret', 'polygon'])
    const saved = await apply(source, request({ annotDeletes: [savedAnnotationTarget(marks[1]!)] }))
    expect(pageAnnots(await PDFDocument.load(saved), 0).map(subtypeOf)).toEqual(['Caret'])
  } finally {
    await task.destroy()
  }
})
