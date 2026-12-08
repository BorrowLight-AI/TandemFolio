import { readFile } from 'node:fs/promises'
import { expect, test, type Page } from '@playwright/test'
import type { DesktopApi } from '../../apps/docs/src/shared/lite-api'
import { buildBlankDocx, compareDocuments, parseDocx, readSections, saveDocx } from '../../packages/docx-engine/src/index'
import { buildDocx, IMAGE_PARAGRAPH_XML, spanningQuoteTable, TINY_PNG_BASE64 } from '../../packages/docx-engine/tests/helpers/build-docx'

async function docxSession(page: Page) {
  await page.goto('/?format=docx&width=1280&height=900')
  const editor = page.frameLocator('#editor-frame')
  await expect(editor.locator('html')).toHaveAttribute('data-live-editor-connection', 'connected', {
    timeout: 30_000,
  })
  let revision = 0
  async function execute(operation: string, args: Record<string, unknown>, bytes?: Uint8Array) {
    const commandId = 'row-comparison-' + revision
    const staged = bytes && {
      blobId: String(args.blobId),
      base64: Buffer.from(bytes).toString('base64'),
    }
    await page.evaluate(
      ({ command, staged }) => window.__codexVisualHost.enqueueCommand(command, staged),
      { command: { commandId, baseRevision: revision, operation, arguments: args }, staged },
    )
    const result = () =>
      page.evaluate(
        (id) => window.__codexVisualHost.acknowledgements.find((ack) => ack.commandId === id),
        commandId,
      )
    await expect.poll(result).toBeDefined()
    const ack = await result()
    expect(ack, JSON.stringify(ack)).toMatchObject({ ok: true, revision: ++revision })
    return ack!
  }
  async function load(blobId: string, bytes: Uint8Array) {
    await execute(
      'docx.document.load_staged',
      { blobId, name: blobId + '.docx', size: bytes.byteLength },
      bytes,
    )
  }
  return { editor, execute, load }
}

test('Word opens a queued file after its initial document is available', async ({ page }) => {
  await page.addInitScript(() => {
    Object.defineProperty(window, 'desktop', {
      configurable: true,
      set(api: DesktopApi) {
        Object.defineProperty(window, 'desktop', { configurable: true, writable: true, value: api })
        const initialFile = api.consumePendingOpenDocx.bind(api)
        api.consumePendingOpenDocx = async () => {
          document.documentElement.dataset.initialDocx = 'pending'
          await new Promise<void>((resolve) => {
            window.addEventListener('release-initial-docx', () => resolve(), { once: true })
          })
          return initialFile()
        }
      },
    })
  })
  const bytes = await buildDocx({ bodyXml: '<w:p><w:r><w:t>Queued review copy</w:t></w:r></w:p>' })
  await page.goto('/?format=docx&width=1280&height=900')
  const frame = page.frameLocator('#editor-frame')
  await expect(frame.locator('html')).toHaveAttribute('data-initial-docx', 'pending')
  await page.evaluate(({ base64, size }) => window.__codexVisualHost.enqueueCommand(
    {
      commandId: 'load-before-initial-docx',
      baseRevision: 0,
      operation: 'docx.document.load_staged',
      arguments: { blobId: 'queued', name: 'queued.docx', size },
    },
    { blobId: 'queued', base64 },
  ), { base64: Buffer.from(bytes).toString('base64'), size: bytes.length })
  await frame.locator('html').evaluate(() => new Promise<void>((resolve) => {
    requestAnimationFrame(() => requestAnimationFrame(() => resolve()))
  }))
  expect(await page.evaluate(() => window.__codexVisualHost.polls)).toBe(0)

  await frame.locator('html').evaluate(() => window.dispatchEvent(new Event('release-initial-docx')))
  await expect.poll(() => page.evaluate(() =>
    window.__codexVisualHost.acknowledgements.find((ack) => ack.commandId === 'load-before-initial-docx'),
  )).toMatchObject({ ok: true, revision: 1 })
  await expect(frame.locator('.ProseMirror').first()).toHaveText('Queued review copy')
})

test('DOCX inserts a picture from the header menu and from MCP, undoes each change and reopens the Word file', async ({ page }) => {
  const original = await buildDocx({ bodyXml: '<w:p><w:r><w:t>Annual report</w:t></w:r></w:p>' })
  const png = Buffer.from(TINY_PNG_BASE64, 'base64')
  const { editor, execute, load } = await docxSession(page)
  await load('annual', original)
  await editor.getByRole('button', { name: '插入', exact: true }).click()
  await editor.getByRole('button', { name: '页眉', exact: true }).click()
  const menu = editor.locator('.hf-menu')
  const choosing = page.waitForEvent('filechooser')
  await menu.getByRole('button', { name: '插入图片', exact: true }).click()
  await (await choosing).setFiles({ name: 'company.png', mimeType: 'image/png', buffer: png })
  const pictures = editor.locator('.page-wrap > .page-hf-header .page-hf-images img')
  await expect(pictures).toHaveCount(1)
  await execute('docx.history.undo', {})
  await expect(pictures).toHaveCount(0)
  await execute('docx.history.redo', {})
  await expect(pictures).toHaveCount(1)
  await execute('docx.header_footer.insert_image_staged', {
    blobId: 'seal', name: 'seal.png', size: png.length, sectionIndex: 0, kind: 'header',
    variant: 'default', alignment: 'right', widthPx: 64, heightPx: 32,
  }, png)
  await expect(pictures).toHaveCount(2)
  const rows = editor.locator('.page-wrap > .page-hf-header .page-hf-images')
  await expect(rows).toHaveCount(2)
  await expect(rows.nth(1)).toHaveCSS('justify-content', 'flex-end')
  await execute('docx.history.undo', {})
  await expect(pictures).toHaveCount(1)
  await execute('docx.history.redo', {})
  const download = page.waitForEvent('download')
  await execute('docx.document.save', {})
  const saved = await readFile((await (await download).path())!)
  const doc = await parseDocx(saved)
  expect(doc.headerImages?.map(im => [im.widthPx, im.heightPx])).toEqual([[1, 1], [64, 32]])
  expect(doc.headerImages?.[1]?.align).toBe('right')
  await load('annual-with-pictures', saved)
  await expect(pictures).toHaveCount(2)
  await expect(rows.nth(1)).toHaveCSS('justify-content', 'flex-end')
  await expect(editor.locator('.ProseMirror')).toContainText('Annual report')
})

test('the packaged DOCX editor decodes a Deflate TIFF inside a compressed Word file', async ({
  page,
}) => {
  const document = await buildDocx({
    bodyXml: IMAGE_PARAGRAPH_XML,
    extraRels:
      '<Relationship Id="rId10" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.tiff"/>',
    binaryParts: [
      {
        path: 'word/media/logo.tiff',
        extension: 'tiff',
        contentType: 'image/tiff',
        // 2 × 2 RGB pixels, TIFF tag 259=8 (Adobe Deflate).
        base64:
          'SUkqABYAAAB4nBMPny4OQwAYjgQVAAoAAAEDAAEAAAACAAAAAQEDAAEAAAACAAAAAgEDAAMAAACUAAAAAwEDAAEAAAAIAAAABgEDAAEAAAACAAAAEQEEAAEAAAAIAAAAFQEDAAEAAAADAAAAFgEDAAEAAAACAAAAFwEEAAEAAAANAAAAHAEDAAEAAAABAAAAAAAAAAgACAAIAA==',
      },
    ],
  })
  const { editor, load } = await docxSession(page)
  await load('with-logo', document)
  const picture = editor.locator('.ProseMirror img[src^="data:image/png"]').first()
  await expect(picture).toBeVisible()
  const pixel = await picture.evaluate(async (element) => {
    const img = element as HTMLImageElement
    await img.decode()
    const canvas = window.document.createElement('canvas')
    const ctx = canvas.getContext('2d')!
    ctx.drawImage(img, 0, 0)
    return Array.from(ctx.getImageData(0, 0, 1, 1).data)
  })
  expect(pixel).toEqual([23, 87, 151, 255])
})

test('DOCX reviews a changed column across a merge with both original grids preserved', async ({ page }) => {
  const file = (tax: boolean) => buildDocx({ bodyXml: spanningQuoteTable(tax) + '<w:p><w:r><w:t>End</w:t></w:r></w:p>' })
  const [original, revised] = await Promise.all([file(false), file(true)])
  const { editor, execute, load } = await docxSession(page)
  await load('quote', original)
  const download = page.waitForEvent('download')
  await execute('docx.document.compare_staged', { blobId: 'revised', name: 'with-tax.docx', size: revised.length, exportRedline: true }, revised)
  const marked = await readFile((await (await download).path())!)
  await load('review-quote', marked)
  const tables = editor.locator('.ProseMirror .doc-table')
  await expect(tables).toHaveCount(2)
  for (const decision of ['reject', 'accept'] as const) {
    if (decision === 'reject') {
      await editor.getByRole('button', { name: '审阅', exact: true }).click()
      await editor.getByRole('button', { name: '拒绝', exact: true }).click()
      await editor.getByText('拒绝所有修订', { exact: true }).click()
    } else await execute('docx.revision.apply_decision', { scope: 'all', decision })
    await expect(tables).toHaveCount(1)
    await expect(tables.locator(decision === 'accept' ? '[colspan="3"]' : '[colspan="2"]')).toContainText('Travel')
    await execute('docx.history.undo', {})
    await expect(tables).toHaveCount(2)
    await execute('docx.history.redo', {})
    const download = page.waitForEvent('download')
    await execute('docx.document.save', {})
    const bytes = await readFile((await (await download).path())!)
    const doc = await parseDocx(bytes)
    expect(doc.blocks.filter(b => b.table).map(b => b.originalXml)).toEqual([spanningQuoteTable(decision === 'accept')])
    await load(decision === 'accept' ? 'accepted' : 'review-again', decision === 'accept' ? bytes : marked)
  }
  await expect(tables).toHaveCount(1)
})

test('DOCX uses the selected comparison options for the ribbon and the staged MCP operation', async ({ page }) => {
  const version = (heading: string, text: string) => buildDocx({
    bodyXml: [heading, text].map(t => '<w:p><w:r><w:t xml:space="preserve">' + t + '</w:t></w:r></w:p>').join(''),
  })
  const original = await version('DRAFT  PLAN', 'Set item ABC-123 now')
  const revised = await version('Draft plan', 'Set item ABC-124 now')
  const { editor, load, execute } = await docxSession(page)
  await load('original', original)
  const options = { granularity: 'char', ignore: ['case', 'whitespace'] }
  const args = { blobId: 'other', name: 'other.docx', size: revised.length, ...options }
  await execute('docx.document.compare_staged', args, revised)
  await expect(editor.locator('.compare-card')).toHaveCount(1)
  await expect(editor.locator('.compare-left')).toHaveText('Set item ABC-123 now')

  const root = editor.locator('html')
  await root.evaluate((_, base64) => {
    const file = new File([Uint8Array.from(atob(base64), ch => ch.charCodeAt(0))], 'other.docx')
    Object.defineProperty(window, 'showOpenFilePicker', {
      configurable: true, value: async () => [{ getFile: async () => file }],
    })
  }, Buffer.from(revised).toString('base64'))
  await editor.getByRole('button', { name: '审阅', exact: true }).click()
  const settings = editor.getByRole('button', { name: '比较设置' })
  await settings.click()
  await editor.getByLabel('字符级别').check()
  await editor.getByLabel('大小写更改').uncheck()
  await editor.getByLabel('空白区域').uncheck()
  await settings.click()
  for (const route of ['ribbon', 'MCP']) {
    const download = page.waitForEvent('download')
    if (route === 'ribbon') await editor.getByRole('button', { name: '导出比较修订稿' }).click()
    else await execute('docx.document.compare_staged', { ...args, exportRedline: true }, revised)
    const bytes = await readFile((await (await download).path())!)
    const runs = (await parseDocx(bytes)).blocks.flatMap(b => b.runs ?? [])
    expect(runs.filter(r => r.ins).map(r => r.text)).toEqual(['4'])
    expect(runs.filter(r => r.del).map(r => r.text)).toEqual(['3'])
  }
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

const narrow = [
  ['Item', 'Price'],
  ['Widget', '20'],
]
test('DOCX identifies a moved passage in the preview and accepts or rejects both locations together', async ({ page }) => {
  const passage = 'follow the published review schedule'
  const opening = 'Team members confirm the final draft with all local reviewers'
  const closing = 'Office staff distribute all agreed changes to the local office'
  const version = (lines: string[]) => buildDocx({ bodyXml: lines.map(s => '<w:p><w:r><w:t>' + s + '</w:t></w:r></w:p>').join('') })
  const before = [opening + ' ' + passage, closing], after = [opening, closing + ' ' + passage]
  const original = await version(before), revised = await version(after)
  const { editor, execute, load } = await docxSession(page)
  await load('original', original)
  const args = { blobId: 'other', size: revised.length, name: 'other.docx' }
  const off = await execute('docx.document.compare_staged', { ...args, detectMoves: false }, revised)
  expect(off.output).toMatchObject({ moved: 0, changed: 2 })
  const on = await execute('docx.document.compare_staged', args, revised)
  expect(on.output).toMatchObject({ moved: 1, changed: 2 })
  await expect(editor.locator('.compare-moved')).toContainText(passage)
  await expect(editor.locator('.compare-moved')).toContainText(/1.*→.*2/)
  const output = page.waitForEvent('download')
  const exported = await execute('docx.document.compare_staged', { ...args, exportRedline: true }, revised)
  expect(exported.output).toMatchObject({ moved: 1, identical: false })
  const marked = await readFile((await (await output).path())!)
  await load('marked', marked)
  for (const [decision, paragraphs] of [['accept', after], ['reject', before]] as const) {
    await execute('docx.revision.apply_decision', { decision, scope: 'current' })
    await expect(editor.locator('.editor-scroll .ProseMirror > p[data-idx]')).toHaveText([...paragraphs])
    const saved = page.waitForEvent('download')
    await execute('docx.document.save', {})
    const doc = await parseDocx(await readFile((await (await saved).path())!))
    expect(doc.blocks.filter(b => !b.hidden).map(b => b.runs!.map(r => r.text).join(''))).toEqual(paragraphs)
    await load('marked', marked)
  }
})
test('DOCX compares footnote and endnote bodies and reviews the independent copy through Undo and Save', async ({ page }) => {
  const blank = await parseDocx(await buildBlankDocx())
  const version = (label: string) => saveDocx(blank, [
    { kind: 'generated', block: { type: 'paragraph', runs: [
      { text: 'See sources' }, { text: '1', noteRef: { kind: 'footnote', id: '2' } },
      { text: ' and evidence' }, { text: '1', noteRef: { kind: 'endnote', id: '2' } },
    ] } },
  ], { footnotes: [{ id: '2', text: 'Source ' + label }], endnotes: [{ id: '2', text: 'Evidence ' + label }] })
  const [original, revised] = await Promise.all([version('draft'), version('final')])
  const { editor, execute, load } = await docxSession(page)
  await load('original', original)
  const args = { blobId: 'other', size: revised.length, name: 'other.docx' }
  await execute('docx.document.compare_staged', args, revised)
  await expect(editor.locator('.compare-left')).toHaveText(['Source draft', 'Evidence draft'])
  await expect(editor.locator('.compare-card small')).toHaveText([/脚注.*1/, /尾注.*1/])
  const output = page.waitForEvent('download')
  await execute('docx.document.compare_staged', { ...args, exportRedline: true }, revised)
  const marked = await readFile((await (await output).path())!)
  await load('marked', marked)
  await execute('docx.revision.apply_decision', { decision: 'reject', scope: 'all' })
  await expect(editor.locator('body')).toContainText('Source draft')
  await expect(editor.locator('body')).toContainText('Evidence draft')
  const saveNotes = async () => {
    const saved = page.waitForEvent('download')
    await execute('docx.document.save', {})
    const reopened = await parseDocx(await readFile((await (await saved).path())!))
    return [reopened.footnotes.map(n => n.text), reopened.endnotes.map(n => n.text)]
  }
  await execute('docx.history.undo', {})
  await execute('docx.revision.apply_decision', { decision: 'accept', scope: 'all' })
  await expect(editor.locator('body')).toContainText('Source final')
  await expect(editor.locator('body')).toContainText('Evidence final')
  expect(await saveNotes()).toEqual([['Source final'], ['Evidence final']])
  await load('marked', marked)
  await execute('docx.revision.apply_decision', { decision: 'reject', scope: 'all' })
  expect(await saveNotes()).toEqual([['Source draft'], ['Evidence draft']])
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})
test('DOCX reviews a section header link even when the inherited and explicit text are identical', async ({ page }) => {
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const reference = '<w:headerReference w:type="default" r:id="title"/>'
  const fixture = (local: boolean) => buildDocx({
    bodyXml: '<w:p><w:pPr><w:sectPr>' + reference + '</w:sectPr></w:pPr><w:r><w:t>First</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>Second</w:t></w:r></w:p>',
    sectPrExtra: local ? reference : '',
    extraRels: '<Relationship Id="title" Type="' + rel + '/header" Target="header1.xml"/>',
    extraParts: [{ path: 'word/header1.xml', contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
      xml: '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Edition</w:t></w:r></w:p></w:hdr>' }],
  })
  const [original, revised] = await Promise.all([fixture(false), fixture(true)])
  const { editor, execute, load } = await docxSession(page)
  await load('original', original)
  const args = { blobId: 'other', name: 'other.docx', size: revised.length }
  const preview = await execute('docx.document.compare_staged', args, revised)
  expect(preview.output).toMatchObject({ identical: false, changed: 1, added: 0, removed: 0 })
  await expect(editor.locator('.compare-card .compare-left')).toHaveText('续前节')
  await expect(editor.locator('.compare-card .compare-right')).toHaveText('第 2 节')
  const download = page.waitForEvent('download')
  const exported = await execute('docx.document.compare_staged', { ...args, exportRedline: true }, revised)
  expect(exported.output).toMatchObject({ identical: false })
  const marked = await readFile((await (await download).path())!)
  await load('marked', marked)
  const savedSections = async () => {
    const save = page.waitForEvent('download')
    await execute('docx.document.save', {})
    const reopened = await parseDocx(await readFile((await (await save).path())!))
    return readSections(reopened).map(s => s.headerRefs.default)
  }
  const rejected = await execute('docx.revision.apply_decision', { decision: 'reject', scope: 'current' })
  expect(rejected.output).toMatchObject({ matched: 1, remaining: 0 })
  await execute('docx.history.undo', {})
  await editor.getByRole('button', { name: '审阅', exact: true }).click()
  await editor.getByRole('button', { name: '接受', exact: true }).click()
  await editor.getByText('接受所有修订', { exact: true }).click()
  expect(await savedSections()).toEqual(['title', 'title'])
  await load('marked', marked)
  await execute('docx.revision.apply_decision', { decision: 'reject', scope: 'all' })
  expect(await savedSections()).toEqual(['title', undefined])
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('DOCX removes a newly added picture-only header from the canvas on rejection and restores it on undo', async ({ page }) => {
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const bodyXml = '<w:p><w:r><w:t>Trade report</w:t></w:r></w:p>'
  const original = await parseDocx(await buildDocx({ bodyXml }))
  const revised = await parseDocx(await buildDocx({
    bodyXml,
    sectPrExtra: '<w:headerReference w:type="default" r:id="logo"/>',
    extraRels: '<Relationship Id="logo" Type="' + rel + '/header" Target="art/letterhead.xml"/>',
    extraParts: [
      { path: 'word/art/letterhead.xml', contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
        xml: '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="' + rel +
          '" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' + IMAGE_PARAGRAPH_XML + '</w:hdr>' },
      { path: 'word/art/_rels/letterhead.xml.rels', contentType: 'application/vnd.openxmlformats-package.relationships+xml',
        xml: '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId10" Type="' + rel + '/image" Target="../media/brand.png"/></Relationships>' },
    ],
    binaryParts: [{ path: 'word/media/brand.png', extension: 'png', contentType: 'image/png', base64: TINY_PNG_BASE64 }],
  }))
  const { bytes } = await compareDocuments(original, revised)
  const { editor, load, execute } = await docxSession(page)
  await load('marked', bytes)
  const logo = editor.locator('.page-hf-header img')
  await expect(logo).toHaveAttribute('src', 'data:image/png;base64,' + TINY_PNG_BASE64)
  const result = await execute('docx.revision.apply_decision', { decision: 'reject', scope: 'all' })
  expect(result.output).toMatchObject({ matched: 1, remaining: 0 })
  await expect(logo).toHaveCount(0)
  await execute('docx.history.undo', {})
  await expect(logo).toHaveCount(1)
  await execute('docx.revision.apply_decision', { decision: 'accept', scope: 'all' })
  const download = page.waitForEvent('download')
  await execute('docx.document.save', {})
  await load('accepted', await readFile((await (await download).path())!))
  await expect(logo).toHaveAttribute('src', 'data:image/png;base64,' + TINY_PNG_BASE64)
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('DOCX reviews a multi-paragraph header field on the mounted editor and restores its instruction through Undo', async ({ page }) => {
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const marker = (type: string) => '<w:r><w:fldChar w:fldCharType="' + type + '"/></w:r>'
  const word = (s: string) => '<w:r><w:t>' + s + '</w:t></w:r>'
  const header = (n: number) => '<w:p>' + marker('begin') +
    '<w:r><w:instrText> TOC \\o "1-' + n + '" </w:instrText></w:r>' + marker('separate') + word('Overview') +
    '</w:p><w:p>' + word(n === 2 ? 'Draft heading' : 'Final heading') + marker('end') + '</w:p>'
  const version = (n: number) => buildDocx({
    bodyXml: '<w:p>' + word('Report') + '</w:p>',
    sectPrExtra: '<w:headerReference w:type="default" r:id="running"/>',
    extraRels: '<Relationship Id="running" Type="' + rel + '/header" Target="header1.xml"/>',
    extraParts: [{
      path: 'word/header1.xml',
      contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
      xml: '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' + header(n) + '</w:hdr>',
    }],
  })
  const [original, revised] = await Promise.all([version(2), version(3)])
  const { editor, execute, load } = await docxSession(page)
  await load('original', original)
  const output = page.waitForEvent('download')
  await execute('docx.document.compare_staged', {
    blobId: 'other', name: 'other.docx', size: revised.length, exportRedline: true,
  }, revised)
  const marked = await readFile((await (await output).path())!)
  await load('marked', marked)
  const shown = editor.locator('.page-hf-header').first()
  await execute('docx.revision.apply_decision', { decision: 'reject', scope: 'all' })
  await expect(shown).toContainText('Draft heading')
  await expect(shown).not.toContainText('Final heading')
  await execute('docx.history.undo', {})
  await expect(shown).toContainText('Final heading')
  await editor.getByRole('button', { name: '审阅', exact: true }).click()
  await editor.getByRole('button', { name: '接受', exact: true }).click()
  await editor.getByText('接受所有修订', { exact: true }).click()
  const download = page.waitForEvent('download')
  await execute('docx.document.save', {})
  const accepted = await readFile((await (await download).path())!)
  const doc = await parseDocx(accepted)
  const xml = doc.hfParts!['running']!.source!.xml
  expect(xml).toContain('"1-3"')
  expect(xml).not.toMatch(/Draft heading|<w:(?:ins|del)\b/)
  await load('accepted', accepted)
  await expect(shown).toContainText('Final heading')
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('DOCX reviews a replaced header logo and an added line on the same canvas through undo and save', async ({
  page,
}) => {
  const image = [
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+nmWQAAAAASUVORK5CYII=',
  ]
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
  const version = (i: number) =>
    buildDocx({
      bodyXml: '<w:p><w:r><w:t>Body</w:t></w:r></w:p>',
      extraRels: `<Relationship Id="header" Type="${rel}/header" Target="header1.xml"/>`,
      sectPrExtra: '<w:headerReference w:type="default" r:id="header"/>',
      extraParts: [
        {
          path: 'word/header1.xml',
          contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
          xml: `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${rel}" xmlns:wp="${wp}" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">${IMAGE_PARAGRAPH_XML}<w:p><w:r><w:t>Report</w:t></w:r></w:p>${i ? '<w:p><w:r><w:t>Extra line</w:t></w:r></w:p>' : ''}</w:hdr>`,
        },
        {
          path: 'word/_rels/header1.xml.rels',
          contentType: 'application/vnd.openxmlformats-package.relationships+xml',
          xml: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId10" Type="${rel}/image" Target="media/logo.png"/></Relationships>`,
        },
      ],
      binaryParts: [
        {
          path: 'word/media/logo.png',
          base64: image[i]!,
          extension: 'png',
          contentType: 'image/png',
        },
      ],
    })
  const [a, b] = await Promise.all([version(0), version(1)])
  const { editor, execute, load } = await docxSession(page)
  await load('original', a)
  await execute(
    'docx.document.compare_staged',
    { blobId: 'preview', name: 'revised.docx', size: b.length },
    b,
  )
  const compared = editor.locator('.compare-card img')
  await expect(compared).toHaveCount(2)
  await expect(compared.first()).toHaveAttribute('src', 'data:image/png;base64,' + image[0])
  await expect(compared.last()).toHaveAttribute('src', 'data:image/png;base64,' + image[1])
  const output = page.waitForEvent('download')
  await execute(
    'docx.document.compare_staged',
    { blobId: 'revised', name: 'revised.docx', size: b.length, exportRedline: true },
    b,
  )
  await load('marked', await readFile((await (await output).path())!))
  const header = editor.locator('.page-hf-header').first()
  const logos = header.locator('img')
  await expect(logos).toHaveCount(2)
  await execute('docx.revision.apply_decision', { decision: 'reject', scope: 'all' })
  await expect(logos).toHaveCount(1)
  await expect(logos).toHaveAttribute('src', 'data:image/png;base64,' + image[0])
  await expect(header).not.toContainText('Extra line')
  await execute('docx.history.undo', {})
  await expect(logos).toHaveCount(2)
  await expect(header).toContainText('Extra line')
  await editor.getByRole('button', { name: '审阅', exact: true }).click()
  await editor.getByRole('button', { name: '接受', exact: true }).click()
  await editor.getByText('接受所有修订', { exact: true }).click()
  await expect(logos).toHaveCount(1)
  await expect(logos).toHaveAttribute('src', 'data:image/png;base64,' + image[1])
  const saved = page.waitForEvent('download')
  await execute('docx.document.save', {})
  await load('accepted', await readFile((await (await saved).path())!))
  await expect(logos).toHaveCount(1)
  await expect(header).toContainText('Extra line')
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})
test('DOCX compares running text, reviews it on screen and saves a separate Word copy', async ({
  page,
}) => {
  const blank = await parseDocx(await buildBlankDocx())
  const version = (text: string) =>
    saveDocx(
      blank,
      [{ kind: 'generated', block: { type: 'paragraph', runs: [{ text: 'Report text' }] } }],
      { header: { text } },
    )
  const [original, revised] = await Promise.all([version('Draft report'), version('Final report')])
  const { editor, execute, load } = await docxSession(page)
  await load('report', original)
  const args = { blobId: 'other', name: 'other.docx', size: revised.length }
  await execute('docx.document.compare_staged', args, revised)
  await expect(editor.locator('.compare-card')).toContainText('第 1 节')
  await expect(editor.locator('.compare-left')).toHaveText('Draft report')
  const download = page.waitForEvent('download')
  await execute('docx.document.compare_staged', { ...args, exportRedline: true }, revised)
  const redline = await readFile((await (await download).path())!)
  const header = editor.locator('.page-hf-header .page-hf-para').first()
  await expect(header).toHaveText('Draft report')
  await load('redline', redline)
  await expect(header).toContainText('DraftFinal')
  await execute('docx.revision.apply_decision', { decision: 'reject', scope: 'all' })
  await expect(header).toHaveText('Draft report')
  await execute('docx.history.undo', {})
  await expect(header).toContainText('DraftFinal')
  await execute('docx.history.redo', {})
  await expect(header).toHaveText('Draft report')
  const rejected = page.waitForEvent('download')
  await execute('docx.document.save', {})
  expect((await parseDocx(await readFile((await (await rejected).path())!))).headerText).toBe(
    'Draft report',
  )
  await load('redline', redline)
  await editor.getByRole('button', { name: '审阅', exact: true }).click()
  await editor.getByRole('button', { name: '接受', exact: true }).click()
  await editor.getByText('接受所有修订', { exact: true }).click()
  await expect(header).toHaveText('Final report')
  const accepted = page.waitForEvent('download')
  await editor.getByRole('button', { name: /^保存/ }).click()
  expect((await parseDocx(await readFile((await (await accepted).path())!))).headerText).toBe(
    'Final report',
  )
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('DOCX reviews header table rows and cell text through the comparison pane, native undo and a saved copy', async ({ page }) => {
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const rows = (revised: boolean) => revised ? ['Total 150', 'Issued'] : ['Total 120']
  const fixture = (revised: boolean) => buildDocx({
    bodyXml: '<w:p><w:r><w:t>Body</w:t></w:r></w:p>',
    sectPrExtra: '<w:headerReference w:type="default" r:id="running"/>',
    extraRels: '<Relationship Id="running" Type="' + rel + '/header" Target="header1.xml"/>',
    extraParts: [{
      path: 'word/header1.xml',
      contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
      xml: '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tbl>' +
        rows(revised).map(value => '<w:tr><w:tc><w:p><w:r><w:t>' + value + '</w:t></w:r></w:p></w:tc></w:tr>').join('') +
        '</w:tbl></w:hdr>',
    }],
  })
  const [original, revised] = await Promise.all([fixture(false), fixture(true)])
  const { editor, execute, load } = await docxSession(page)
  await load('original', original)
  const args = { blobId: 'revised', name: 'revised.docx', size: revised.length }
  const preview = await execute('docx.document.compare_staged', args, revised)
  expect(preview.output).toMatchObject({ changed: 1, added: 1 })
  await expect(editor.locator('.compare-card').first()).toContainText('Total 120')
  const download = page.waitForEvent('download')
  await execute('docx.document.compare_staged', { ...args, exportRedline: true }, revised)
  await load('marked', await readFile((await (await download).path())!))
  const header = editor.locator('.page-hf-header').first()
  await execute('docx.revision.apply_decision', { decision: 'reject', scope: 'all' })
  await expect(header).toContainText('Total 120')
  await expect(header).not.toContainText('Issued')
  await execute('docx.history.undo', {})
  await expect(header).toContainText('Issued')
  await editor.getByRole('button', { name: '审阅', exact: true }).click()
  await editor.getByRole('button', { name: '接受', exact: true }).click()
  await editor.getByText('接受所有修订', { exact: true }).click()
  await expect(header).toContainText('Total 150')
  const save = page.waitForEvent('download')
  await execute('docx.document.save', {})
  const saved = await readFile((await (await save).path())!)
  const reopened = await parseDocx(saved)
  expect(reopened.headerParas?.map(p => p.cells?.[0]?.paras[0]?.map(r => r.text).join(''))).toEqual(rows(true))
  await load('accepted', saved)
  await expect(header).toContainText('Issued')
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('DOCX reviews a complete header column in one decision independently of a changed price', async ({ page }) => {
  const para = (text: string) => '<w:p><w:r><w:t>' + text + '</w:t></w:r></w:p>'
  const fixture = (wide: boolean) => {
    const cols = wide ? [2400, 815, 1800] : [2400, 1800]
    const rows = wide ? [['Item', 'Tax', 'Price'], ['Widget', '3', '25']] : [['Item', 'Price'], ['Widget', '20']]
    return buildDocx({
      bodyXml: para('Order'), sectPrExtra: '<w:headerReference w:type="default" r:id="rId42"/>',
      extraRels: '<Relationship Id="rId42" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="head.xml"/>',
      extraParts: [{ path: 'word/head.xml', contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
        xml: '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tbl><w:tblGrid>' +
          cols.map(w => '<w:gridCol w:w="' + w + '"/>').join('') + '</w:tblGrid>' +
          rows.map(row => '<w:tr>' + row.map(val => '<w:tc>' + para(val) + '</w:tc>').join('') + '</w:tr>').join('') +
          '</w:tbl></w:hdr>' }],
    })
  }
  const [original, revised] = await Promise.all([fixture(false), fixture(true)])
  const { editor, execute, load } = await docxSession(page)
  await load('original', original)
  const downloading = page.waitForEvent('download')
  await execute('docx.document.compare_staged', { blobId: 'revised', name: 'revised.docx',
    size: revised.length, exportRedline: true }, revised)
  const bytes = await readFile((await (await downloading).path())!)
  await load('marked', bytes)
  const header = editor.locator('.page-hf-header').first()
  await expect(header).toContainText('Tax')
  const answer = await execute('docx.revision.apply_decision', { decision: 'reject', scope: 'current' })
  expect(answer.output).toMatchObject({ matched: 1, remaining: 2 })
  await expect(header).not.toContainText('Tax')
  await execute('docx.history.undo', {})
  await expect(header).toContainText('Tax')
  await editor.getByRole('button', { name: '审阅', exact: true }).click()
  await editor.getByRole('button', { name: '接受', exact: true }).click()
  await editor.getByText('接受所有修订', { exact: true }).click()
  await expect(header).toContainText('25')
  const saving = page.waitForEvent('download')
  await execute('docx.document.save', {})
  const saved = await readFile((await (await saving).path())!)
  const xml = (await parseDocx(saved)).hfParts!.rId42!.source!.xml
  expect(xml.match(/<w:gridCol\b/g)).toHaveLength(3)
  expect(xml).not.toMatch(/<w:(?:ins|del|cellIns|cellDel)\b/)
  await load('saved', saved)
  await expect(header).toContainText('Tax')
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('DOCX preserves merged geometry in both the header and body after UI review, native Undo and Save', async ({ page }) => {
  const table = (merged: boolean) => {
    const cell = (pr: string, text: string) => '<w:tc><w:tcPr>' + pr + '</w:tcPr><w:p><w:r><w:t>' + text + '</w:t></w:r></w:p></w:tc>'
    const row = (...cells: string[]) => '<w:tr>' + cells.join('') + '</w:tr>'
    return '<w:tbl><w:tblGrid><w:gridCol w:w="1605"/><w:gridCol w:w="1905"/></w:tblGrid>' + (merged
      ? row(cell('<w:gridSpan w:val="2"/>', 'Expenses')) + row(cell('<w:vMerge w:val="restart"/>', 'Travel'), cell('', 'Train')) + row(cell('<w:vMerge/>', ''), cell('', 'Hotel'))
      : row(cell('', 'Expenses'), cell('', 'EUR')) + row(cell('', 'Team A'), cell('', 'Train')) + row(cell('', 'Team B'), cell('', 'Hotel'))) + '</w:tbl>'
  }
  const fixture = (merged: boolean) => buildDocx({
    bodyXml: table(merged),
    sectPrExtra: '<w:headerReference w:type="default" r:id="rId42"/>',
    extraRels: '<Relationship Id="rId42" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="head.xml"/>',
    extraParts: [{ path: 'word/head.xml', contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
      xml: '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' + table(merged) + '</w:hdr>' }],
  })
  const [original, revised] = await Promise.all([fixture(false), fixture(true)])
  const { editor, execute, load } = await docxSession(page)
  await load('original', original)
  const download = page.waitForEvent('download')
  await execute('docx.document.compare_staged', { blobId: 'revised', name: 'revised.docx',
    size: revised.length, exportRedline: true }, revised)
  const marked = await readFile((await (await download).path())!)
  await load('marked', marked)
  const body = editor.locator('.ProseMirror .doc-table').first(), header = editor.locator('.page-hf-header').first()
  for (const decision of ['reject', 'accept'] as const) {
    if (decision === 'reject') {
      await editor.getByRole('button', { name: '审阅', exact: true }).click()
      await editor.getByRole('button', { name: '拒绝', exact: true }).click()
      await editor.getByText('拒绝所有修订', { exact: true }).click()
    } else await execute('docx.revision.apply_decision', { scope: 'all', decision })
    const merged = decision === 'accept'
    await expect(body.locator('[colspan="2"]')).toHaveCount(merged ? 1 : 0)
    await expect(body.locator('[rowspan="2"]')).toHaveCount(merged ? 1 : 0)
    await expect(header).toContainText(merged ? 'Travel' : 'Team B')
    await execute('docx.history.undo', {})
    await expect(body.locator('.row-rev-ins').first()).toBeVisible()
    await execute('docx.history.redo', {})
    const saved = page.waitForEvent('download')
    await execute('docx.document.save', {})
    const bytes = await readFile((await (await saved).path())!)
    const doc = await parseDocx(bytes)
    expect(doc.hfParts!.rId42!.source!.xml).toContain(table(merged))
    expect(doc.internal.documentXml).not.toMatch(/<w:(?:ins|del)\b/)
    if (!merged) {
      await load('marked-again', marked)
    } else {
      await load('accepted', bytes)
      await expect(body.locator('[rowspan="2"]')).toHaveCount(1)
    }
  }
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('DOCX reviews an individual change inside a nested table and reopens both decisions with its merged parent intact', async ({ page }) => {
  const para = (text: string) => '<w:p><w:r><w:t>' + text + '</w:t></w:r></w:p>'
  const version = (amount: string) => buildDocx({
    bodyXml: '<w:tbl><w:tblGrid><w:gridCol w:w="1800"/><w:gridCol w:w="1800"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>' + para('Expenses') +
      '<w:tbl><w:tblGrid><w:gridCol w:w="2600"/></w:tblGrid><w:tr><w:tc>' +
      para('Total ' + amount) + '</w:tc></w:tr></w:tbl>' + para('Approved') + '</w:tc></w:tr></w:tbl>',
  })
  const [original, revised] = await Promise.all([version('120'), version('150')])
  const { editor, load, execute } = await docxSession(page)
  await load('original', original)
  const args = { blobId: 'revised', name: 'revised.docx', size: revised.length }
  const preview = await execute('docx.document.compare_staged', args, revised)
  expect(preview.output).toMatchObject({ changed: 1 })
  await expect(editor.locator('.compare-right')).toContainText('Total 150')
  const downloaded = page.waitForEvent('download')
  await execute('docx.document.compare_staged', { ...args, exportRedline: true }, revised)
  const copy = await downloaded
  expect(copy.suggestedFilename()).toBe('original-redline.docx')
  const bytes = await readFile((await copy.path())!)
  await load('marked', bytes)
  const atom = editor.locator('.ProseMirror .doc-nested-table').first()
  const deleted = atom.locator('.doc-del')
  const inserted = atom.locator('.doc-ins')
  await expect(deleted).toHaveText('120')
  await expect(inserted).toHaveText('150')
  await atom.locator('td').click()
  await editor.getByRole('button', { name: '审阅', exact: true }).click()
  const saveCopy = async () => {
    const pending = page.waitForEvent('download')
    await execute('docx.document.save', {})
    return readFile((await (await pending).path())!)
  }
  const individual = await execute('docx.revision.apply_decision', { decision: 'accept', scope: 'current' })
  expect(individual.output).toMatchObject({ matched: 1, remaining: 1 })
  const partial = await parseDocx(await saveCopy())
  expect(partial.internal.documentXml.match(/<w:(?:ins|del)\b/g)).toHaveLength(1)
  await execute('docx.history.undo', {})
  await expect(deleted).toHaveText('120')
  await expect(inserted).toHaveText('150')
  await editor.getByRole('button', { name: '拒绝', exact: true }).click()
  await editor.getByText('拒绝所有修订', { exact: true }).click()
  for (const amount of ['120', '150']) {
    if (amount === '150') {
      await load('marked', bytes)
      await execute('docx.revision.apply_decision', { decision: 'accept', scope: 'all' })
    }
    const saved = await saveCopy()
    const checked = await parseDocx(saved)
    const outer = checked.blocks[0]!.table!.rows[0]![0]!
    expect(outer.colSpan).toBe(2)
    expect(outer.paras).toEqual(['Expenses', 'Approved'])
    expect(outer.nestedTables![0]!.rows[0]![0]!.paras).toEqual(['Total ' + amount])
    expect(checked.internal.documentXml).not.toMatch(/<w:(?:ins|del)\b/)
    await load('resolved', saved)
    await expect(atom).toHaveText('Total ' + amount)
  }
  const staged = await page.evaluate(() => window.__codexVisualHost.stagedFiles)
  expect(staged.original).toBe(Buffer.from(original).toString('base64'))
  expect(staged.revised).toBe(Buffer.from(revised).toString('base64'))
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('DOCX reviews whole nested cell paragraphs without moving a deeper table on save and reopen', async ({ page }) => {
  const p = (text: string) => '<w:p><w:r><w:t>' + text + '</w:t></w:r></w:p>'
  const t = (content: string) => '<w:tbl><w:tblGrid><w:gridCol w:w="2600"/></w:tblGrid><w:tr><w:tc>' + content + '</w:tc></w:tr></w:tbl>'
  const version = (revised: boolean) => buildDocx({ bodyXml: t(p('Report') + t(
    p('Stable') + (revised ? p('New terms') : '') + t(p('Subtotal')) + (revised ? '' : p('Old terms')) + p('Signed'),
  ) + p('End')) })
  const [original, revised] = await Promise.all([version(false), version(true)])
  const { editor, load, execute } = await docxSession(page)
  await load('report', original)
  const exporting = page.waitForEvent('download')
  await execute('docx.document.compare_staged', {
    blobId: 'proposal', name: 'proposal.docx', size: revised.length, exportRedline: true,
  }, revised)
  const marked = await readFile((await (await exporting).path())!)
  const atom = editor.locator('.ProseMirror .doc-nested-table').first()
  for (const decision of ['reject', 'accept'] as const) {
    await load('marked', marked)
    const outcome = await execute('docx.revision.apply_decision', { decision, scope: 'all' })
    expect(outcome.output).toMatchObject({ matched: 2, remaining: 0 })
    const expected = decision === 'accept' ? 'StableNew termsSubtotalSigned' : 'StableSubtotalOld termsSigned'
    await expect(atom).toHaveText(expected)
    await execute('docx.history.undo', {})
    await expect(atom).toContainText('New terms')
    await expect(atom).toContainText('Old terms')
    await execute('docx.history.redo', {})
    const saving = page.waitForEvent('download')
    await execute('docx.document.save', {})
    const bytes = await readFile((await (await saving).path())!)
    const { blocks, internal } = await parseDocx(bytes)
    const cell = blocks[0]!.table!.rows[0]![0]!.nestedTables![0]!.rows[0]![0]!
    expect(cell.paras).toEqual(['Stable', decision === 'accept' ? 'New terms' : 'Old terms', 'Signed'])
    expect(cell.nestedTableAnchors).toEqual([decision === 'accept' ? 2 : 1])
    expect(internal.documentXml).not.toMatch(/<w:(?:ins|del)\b/)
    await load('resolved', bytes)
    await expect(atom).toHaveText(expected)
  }
})

const wide = [
  ['Item', 'Tax', 'Price'],
  ['Widget', '2', '20'],
]
for (const [axis, originalRows, revisedRows, markedRows] of [
  [
    'rows',
    [['Old line'], ['Subtotal'], ['Total']],
    [['Subtotal'], ['Total'], ['Added line']],
    [['Old line'], ['Subtotal'], ['Total'], ['Added line']],
  ],
  ['inserted columns', narrow, wide, wide],
  ['deleted columns', wide, narrow, wide],
  ['added row, added column and revised price', narrow,
    [['Item', 'Tax', 'Price'], ['Widget', '2', '25'], ['Part', '1', '8']],
    [['Item', 'Tax', 'Price'], ['Widget', '2', '2025'], ['Part', '1', '8']]],
] as const) {
  test(`DOCX compares table ${axis} and saves accepted or rejected copies from the mounted review session`, async ({
    page,
  }) => {
    const fixture = (rows: readonly (readonly string[])[]) =>
      buildDocx({
        bodyXml:
          '<w:tbl><w:tblPr/><w:tblGrid>' +
          rows[0]!.map(() => '<w:gridCol w:w="2401"/>').join('') +
          '</w:tblGrid>' +
          rows
            .map(
              (row) =>
                '<w:tr>' +
                row
                  .map((label) => `<w:tc><w:p><w:r><w:t>${label}</w:t></w:r></w:p></w:tc>`)
                  .join('') +
                '</w:tr>',
            )
            .join('') +
          '</w:tbl>',
      })
    const before = originalRows.flat()
    const after = revisedRows.flat()
    const source = await fixture(originalRows)
    const revised = await fixture(revisedRows)
    const { editor, execute, load } = await docxSession(page)
    const cells = editor.locator('.editor-scroll .doc-page.ProseMirror td')
    await load('original', source)
    await expect(cells).toHaveText(before)
    const exported = page.waitForEvent('download')
    await execute(
      'docx.document.compare_staged',
      { blobId: 'revised', name: 'revised.docx', size: revised.byteLength, exportRedline: true },
      revised,
    )
    const copy = await exported
    expect(copy.suggestedFilename()).toBe('original-redline.docx')
    const comparison = await readFile((await copy.path())!)
    const native = await parseDocx(comparison)
    if (axis === 'rows') {
      expect(native.blocks[0]!.table!.rowRevisions?.map((r) => r?.kind ?? null)).toEqual([
        'del',
        null,
        null,
        'ins',
      ])
    } else {
      const kind = originalRows[0].length < revisedRows[0].length ? 'ins' : 'del'
      expect(native.blocks[0]!.table!.rows.map((row) => row[1]!.cellRevision?.kind)).toEqual(markedRows.map(() => kind))
    }
    await expect(cells).toHaveText(before)
    await load('row-review', comparison)
    await expect(cells).toHaveText(markedRows.flat())
    for (const decision of ['accept', 'reject'] as const) {
      if (decision === 'reject') await load('row-review', comparison)
      if (axis === 'added row, added column and revised price' && decision === 'accept') {
        await editor.getByRole('button', { name: '审阅', exact: true }).click()
        await editor.getByRole('button', { name: '接受', exact: true }).click()
        await editor.getByText('接受所有修订', { exact: true }).click()
      } else await execute('docx.revision.apply_decision', { decision, scope: 'all' })
      const expected = decision === 'accept' ? after : before
      await expect(cells).toHaveText(expected)
      await execute('docx.history.undo', {})
      await expect(cells).toHaveText(markedRows.flat())
      await execute('docx.history.redo', {})
      await expect(cells).toHaveText(expected)
      const download = page.waitForEvent('download')
      await execute('docx.document.save', {})
      const resolved = await parseDocx(await readFile((await (await download).path())!))
      expect(
        resolved.blocks[0]!.table!.rows.flatMap((row) => row.map((cell) => cell.paras[0])),
      ).toEqual(expected)
      expect(resolved.internal.documentXml).not.toMatch(/<w:(ins|del|cellIns|cellDel)\b/)
      const expectedWidths = decision === 'accept' ? revisedRows[0] : originalRows[0]
      expect(resolved.blocks[0]!.table!.colWidthsTwips).toEqual(expectedWidths.map(() => 2401))
    }
    const staged = await page.evaluate(() => window.__codexVisualHost.stagedFiles)
    expect(staged.original).toBe(Buffer.from(source).toString('base64'))
    expect(staged.revised).toBe(Buffer.from(revised).toString('base64'))
  })
}
