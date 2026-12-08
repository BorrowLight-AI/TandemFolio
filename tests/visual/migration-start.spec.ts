// Modified by TandemFolio contributors. See docs/migration/provenance.md.
import { expect, test, type Page } from '@playwright/test'
import { readFile } from 'node:fs/promises'
import { PDFDocument } from 'pdf-lib'
import { nativeDiagramFixture } from '../../packages/pptx-engine/tests/fixtures/native-diagram'
import { inspectNativeDiagram, openPptx } from '../../packages/pptx-engine/src/index'
import { buildTextboxParagraphXml, parseDocx } from '../../packages/docx-engine/src/index'
import { buildDocx } from '../../packages/docx-engine/tests/helpers/build-docx'

async function mounted(page: Page, format: string) {
  await page.goto('/?format=' + format + '&width=1332&height=900')
  await page.waitForFunction(
    () => window.__codexVisualHost?.initialized && window.__codexVisualHost.polls > 0,
  )
  const frame = page.frameLocator('#editor-frame')
  let revision = 0,
    seq = 0
  async function run(operation: string, args: Record<string, unknown> = {}, bytes?: Uint8Array) {
    const commandId = 'migration-' + ++seq
    const staged = bytes && {
      blobId: String(args.blobId),
      base64: Buffer.from(bytes).toString('base64'),
    }
    await page.evaluate(
      ({ command, staged }) => window.__codexVisualHost.enqueueCommand(command, staged),
      { command: { commandId, baseRevision: revision, operation, arguments: args }, staged },
    )
    const read = () =>
      page.evaluate(
        (id) => window.__codexVisualHost.acknowledgements.find((a) => a.commandId === id),
        commandId,
      )
    await expect.poll(read, { timeout: 30000 }).toBeDefined()
    const answer = (await read())!
    expect(answer, JSON.stringify(answer)).toMatchObject({ ok: true })
    revision = Number(answer.revision)
    return answer.output as Record<string, unknown>
  }
  async function save(operation = format + '.document.save') {
    const [file] = await Promise.all([page.waitForEvent('download'), run(operation)])
    return readFile((await file.path())!)
  }
  return { frame, run, save }
}

test('migration-start Markdown saves reusable block links and restores the local paper palette', async ({
  page,
}) => {
  const { frame, run, save } = await mounted(page, 'markdown')
  const load = async (text: string, blobId: string) => {
    const bytes = Buffer.from(text)
    await run(
      'markdown.document.load_staged',
      { name: 'Notes.md', blobId, size: bytes.length },
      bytes,
    )
  }
  await load('First block\n\nOther', 'original')
  const rich = frame.locator('.ProseMirror')
  await expect(rich).toContainText('First block')
  await rich.getByText('First block', { exact: true }).click()
  const link = (await run('markdown.block.copy_link')).link as string
  expect(link).toMatch(/^\[\[Notes#\^[a-z0-9]{6}\]\]$/)
  await expect(rich.locator('.md-block-id')).toHaveText(link.match(/\^[a-z0-9]+/)![0])
  const source = (await save()).toString()
  expect(source).toContain(link.slice(8, -2))
  await run('markdown.history.undo')
  await expect(rich.locator('.md-block-id')).toHaveCount(0)
  await load(source + '\n\n' + link, 'reopened')
  await expect(rich.locator('.md-block-link')).toHaveText(link)
  await rich.locator('.md-block-link').click()
  expect((await run('markdown.block.copy_link')).link).toBe(link)
  const paper = frame.getByRole('combobox', { name: '文档主题' })
  await paper.selectOption('nord')
  const nord = await frame
    .locator('.doc-page')
    .evaluate((el) => getComputedStyle(el).backgroundColor)
  await run('markdown.view.set_theme', { theme: 'newsprint' })
  await expect(paper).toHaveValue('newsprint')
  expect(
    await frame.locator('.doc-page').evaluate((el) => getComputedStyle(el).backgroundColor),
  ).not.toBe(nord)
  await page.reload()
  await expect(
    page.frameLocator('#editor-frame').getByRole('combobox', { name: '文档主题' }),
  ).toHaveValue('newsprint')
})

test('migration-start PDF detects printed fields, duplicates and arranges with one undo each, and reopens AcroForm', async ({
  page,
}) => {
  const { frame, run, save } = await mounted(page, 'pdf')
  const fixture = await PDFDocument.create(),
    sheet = fixture.addPage([420, 300])
  sheet.drawText('Name: __________', { x: 22, y: 244, size: 12 })
  sheet.drawRectangle({ x: 30, y: 160, width: 12, height: 12, borderWidth: 1 })
  sheet.drawText('Consent', { x: 48, y: 160, size: 11 })
  const input = frame.locator('input[type=file][accept*=".pdf"]')
  const open = async (buffer: Buffer) => {
    await input.setInputFiles({ name: 'Printed.pdf', mimeType: 'application/pdf', buffer })
    await expect(frame.locator('.pdf-page-content canvas').first()).toBeVisible()
  }
  await open(Buffer.from(await fixture.save()))
  await frame.getByRole('button', { name: '表单设计', exact: true }).click()
  await frame.getByRole('button', { name: '自动识别', exact: true }).click()
  type Row = { id: string; name: string; kind: string; rect: number[] }
  const widgets = async () => (await run('pdf.form.list_widgets')).widgets as Row[]
  await expect.poll(async () => (await widgets()).length).toBe(2)
  const initial = await widgets()
  expect(initial.map((f) => f.kind).sort()).toEqual(['checkbox', 'text'])
  expect((await run('pdf.form.detect_fields', { pageIndex: 0 })).ids).toEqual([])
  await frame.getByRole('button', { name: '创建副本' }).click()
  await expect.poll(async () => (await widgets()).length).toBe(4)
  await run('pdf.history.undo')
  expect(await widgets()).toEqual(initial)
  const copies = (await run('pdf.form.duplicate_fields', { ids: initial.map((f) => f.id) }))
    .ids as string[]
  expect(copies).toHaveLength(2)
  const before = await widgets()
  await frame.getByRole('combobox', { name: '排列' }).selectOption('left')
  expect(
    new Set((await widgets()).filter((f) => copies.includes(f.id)).map((f) => f.rect[0])).size,
  ).toBe(1)
  await run('pdf.history.undo')
  expect(await widgets()).toEqual(before)
  await run('pdf.form.arrange_fields', { ids: copies, mode: 'sameWidth' })
  const bytes = await save()
  const stored = await PDFDocument.load(bytes)
  expect(stored.getForm().getFields()).toHaveLength(4)
  await open(bytes)
  await expect.poll(async () => (await widgets()).length).toBe(4)
  const duplicates = (await widgets()).filter((f) => f.name.endsWith('_1'))
  expect(new Set(duplicates.map((f) => f.rect[2]! - f.rect[0]!)).size).toBe(1)
})

test('migration-start PowerPoint design panel and MCP edit the same native diagram', async ({
  page,
}) => {
  const { frame, run, save } = await mounted(page, 'pptx')
  const original = await nativeDiagramFixture()
  await run(
    'pptx.document.load_staged',
    { name: 'Process.pptx', blobId: 'process', size: original.byteLength },
    original,
  )
  const currentId = () =>
    frame.locator('body').evaluate(
      async () =>
        (
          await (
            window as unknown as {
              slidesApi: {
                getRenderSlides(): Promise<{ nodes: { sourceId: string }[] }[]>
              }
            }
          ).slidesApi.getRenderSlides()
        )[0]!.nodes.at(-1)!.sourceId,
    )
  const id = await currentId()
  const target = { slideIndex: 0, objectId: id }
  await run('pptx.selection.set', { slideIndex: 0, objectIds: [id] })
  await frame
    .getByRole('button', { name: /SmartArt.*设计|设计.*SmartArt/ })
    .last()
    .click()
  const panel = frame.getByRole('dialog')
  await panel.locator('textarea').fill('Design')
  await panel.getByRole('button', { name: '应用', exact: true }).click()
  await expect
    .poll(
      async () =>
        ((await run('pptx.smartart.inspect', target)).nodes as { text: string }[])[0]?.text,
    )
    .toBe('Design')
  await run('pptx.smartart.edit', { ...target, action: 'addBelow', path: [0], text: 'Review' })
  await run('pptx.history.undo')
  target.objectId = await currentId()
  expect((await run('pptx.smartart.inspect', target)).total).toBe(2)
  await run('pptx.smartart.edit', { ...target, action: 'setColors', colors: 'colorful' })
  const deck = await openPptx(await save())
  const frameId = deck.deck.slides[0]!.elements.find(
    (e) => e.type === 'passthrough' && e.kind === 'smartart',
  )!.id
  expect(inspectNativeDiagram(deck, 0, frameId)).toMatchObject({
    colors: 'colorful',
    items: [{ text: 'Design' }, { text: 'Ship' }],
  })
})

test('migration-start Word selectively compares the two textbox representations and reviews an indexed change', async ({
  page,
}) => {
  const { frame, run, save } = await mounted(page, 'docx')
  const make = async (text: string) =>
    buildDocx({
      bodyXml: buildTextboxParagraphXml().replace(
        /<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g,
        '<w:txbxContent><w:p><w:r><w:t>' + text + '</w:t></w:r></w:p></w:txbxContent>',
      ),
    })
  const left = await make('Draft'),
    right = await make('Final')
  await run(
    'docx.document.load_staged',
    { name: 'First.docx', blobId: 'first', size: left.length },
    left,
  )
  const args = {
    name: 'Second.docx',
    blobId: 'second',
    size: right.length,
    exportRedline: true,
    compareTextBoxes: true,
    compareComments: false,
    compareFields: true,
  }
  const [download] = await Promise.all([
    page.waitForEvent('download'),
    run('docx.document.compare_staged', args, right),
  ])
  const redline = await readFile((await download.path())!)
  expect((await parseDocx(redline)).internal.documentXml).toContain('<w:delText')
  await run(
    'docx.document.load_staged',
    { name: 'Review.docx', blobId: 'review', size: redline.length },
    redline,
  )
  await expect(frame.locator('.ProseMirror').first()).toBeVisible()
  const list = await run('docx.revision.list')
  expect(list.total).toBe(2)
  await frame.getByRole('button', { name: '审阅', exact: true }).click()
  await frame.getByRole('button', { name: '审阅窗格', exact: true }).click()
  const pane = frame.getByRole('group', { name: '审阅窗格' })
  await pane.getByRole('combobox').selectOption('1')
  await pane.getByRole('button').first().click()
  expect((await run('docx.revision.list')).total).toBe(1)
  await run('docx.history.undo')

  await run('docx.revision.apply_decision', { scope: 'index', index: 0, decision: 'accept' })
  expect((await run('docx.revision.list')).total).toBe(1)
  await run('docx.history.undo')
  expect((await run('docx.revision.list')).total).toBe(2)
  await run('docx.revision.apply_decision', { scope: 'all', decision: 'reject' })
  const reopened = await parseDocx(await save())
  expect(reopened.internal.documentXml).toContain('Draft')
  expect(reopened.internal.documentXml).not.toContain('Final')
  const files = await page.evaluate(() => window.__codexVisualHost.stagedFiles)
  expect(files.first).toBe(Buffer.from(left).toString('base64'))
  expect(files.second).toBe(Buffer.from(right).toString('base64'))
})
