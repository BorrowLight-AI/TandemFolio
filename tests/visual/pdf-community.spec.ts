import { expect, test } from '@playwright/test'
import type { Page } from '@playwright/test'
import { readFile } from 'node:fs/promises'
import { PDFArray, PDFDict, PDFDocument, PDFHexString, PDFName, StandardFonts, rgb } from 'pdf-lib'
import { loadPdfJsForNodeEvidence } from './pdfjs-node-bootstrap'

const { getDocument, OPS } = await loadPdfJsForNodeEvidence()

const NARROW = { width: 420, height: 900 }
const SPLIT = { width: 720, height: 900 }
const FULLSCREEN = { width: 1332, height: 1280 }

test('PDF exposes file, save, and fullscreen as accessible icon-only controls', async ({
  page,
}) => {
  await page.goto('/?format=pdf&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"][accept*=".pdf"]').setInputFiles({
    name: 'toolbar-contract.pdf',
    mimeType: 'application/pdf',
    buffer: await fixture(),
  })
  await expect(editor.locator('.ribbon')).toBeVisible()
  const controls = [
    editor.getByRole('button', { name: '打开 PDF', exact: true }),
    editor.getByRole('button', { name: /^保存/ }),
    editor.getByRole('button', { name: '全屏', exact: true }),
  ]

  for (const control of controls) {
    await expect(control).toBeVisible()
    await expect(control.locator('svg')).toHaveCount(1)
    await expect(control).toHaveText('')
  }
})

/** 1x1 red pixel PNG. */
const TINY_PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='

function hostUrl(dimensions: { width: number; height: number }, acceptFullscreen = false): string {
  const params = new URLSearchParams({
    format: 'pdf',
    width: String(dimensions.width),
    height: String(dimensions.height),
  })
  if (acceptFullscreen) {
    params.set('acceptFullscreen', 'true')
    params.set('fullscreenWidth', String(FULLSCREEN.width))
    params.set('fullscreenHeight', String(FULLSCREEN.height))
  }
  return `/?${params}`
}

async function fixture(text = 'Original community PDF content'): Promise<Buffer> {
  const document = await PDFDocument.create()
  document.setTitle('Community PDF renderer')
  const font = await document.embedFont(StandardFonts.Helvetica)
  const page = document.addPage([420, 300])
  page.drawText(text, { x: 30, y: 250, size: 18, font })
  return Buffer.from(await document.save())
}

async function annotatedFixture(comment?: string): Promise<{
  buffer: Buffer
  deletion: { pageIndex: number; objNum: number; subtype: string; rect: number[] }
}> {
  const document = await PDFDocument.create()
  const page = document.addPage([420, 300])
  const annotations = document.context.obj([]) as PDFArray
  page.node.set(PDFName.of('Annots'), annotations)
  const add = (subtype: 'Highlight' | 'Underline', rect: [number, number, number, number]) => {
    const reference = document.context.register(
      document.context.obj({
        Type: 'Annot',
        Subtype: subtype,
        Rect: rect,
        QuadPoints: [rect[0], rect[3], rect[2], rect[3], rect[0], rect[1], rect[2], rect[1]],
        C: [1, 0.87, 0.35],
        F: 4,
        P: page.ref,
      }),
    )
    annotations.push(reference)
    return reference
  }
  const highlight = add('Highlight', [40, 220, 180, 242])
  if (comment !== undefined) document.context.lookup(highlight, PDFDict).set(PDFName.of('Contents'), PDFHexString.fromText(comment))
  add('Underline', [40, 180, 180, 202])
  return {
    buffer: Buffer.from(await document.save({ useObjectStreams: false })),
    deletion: {
      pageIndex: 0,
      objNum: highlight.objectNumber,
      subtype: 'highlight',
      rect: [40, 220, 180, 242],
    },
  }
}

async function openFixture(page: Page): Promise<void> {
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"][accept*=".pdf"]').setInputFiles({
    name: 'community.pdf',
    mimeType: 'application/pdf',
    buffer: await fixture(),
  })
  await expect(editor.locator('.pdf-page-content canvas').first()).toBeVisible()
}

async function executePdfCommand(
  page: Page,
  command: {
    commandId: string
    baseRevision: number
    operation: string
    arguments: Record<string, unknown>
  },
): Promise<Record<string, unknown>> {
  await page.evaluate((next) => window.__codexVisualHost.commands.push(next), command)
  await expect
    .poll(() =>
      page.evaluate((commandId) => {
        return window.__codexVisualHost.acknowledgements.find(
          (acknowledgement) => acknowledgement.commandId === commandId,
        )
      }, command.commandId),
    )
    .not.toBeUndefined()
  const acknowledgement = await page.evaluate((commandId) => {
    return window.__codexVisualHost.acknowledgements.find(
      (candidate) => candidate.commandId === commandId,
    )!
  }, command.commandId)
  if (acknowledgement.ok !== true) {
    throw new Error(`Unexpected acknowledgement: ${JSON.stringify(acknowledgement)}`)
  }
  return acknowledgement
}

async function savePdfCommand(
  page: Page,
  commandId: string,
  baseRevision: number,
): Promise<Buffer> {
  const downloadPromise = page.waitForEvent('download')
  const acknowledgementPromise = executePdfCommand(page, {
    commandId,
    baseRevision,
    operation: 'pdf.document.save',
    arguments: {},
  })
  const download = await downloadPromise
  const acknowledgement = await acknowledgementPromise
  expect(acknowledgement).toMatchObject({ ok: true, dirty: false })
  const savedPath = await download.path()
  expect(savedPath).not.toBeNull()
  return readFile(savedPath!)
}

async function pdfPageEvidence(bytes: Uint8Array): Promise<{
  text: string
  imageCount: number
  fillColors: string[]
  annotationSubtypes: string[]
}> {
  const loadingTask = getDocument({ data: Uint8Array.from(bytes) })
  try {
    const document = await loadingTask.promise
    const page = await document.getPage(1)
    const content = await page.getTextContent()
    const operators = await page.getOperatorList()
    const annotations = await page.getAnnotations()
    const fillColors = operators.fnArray.flatMap((operator, index) => {
      if (operator !== OPS.setFillRGBColor) return []
      const color = operators.argsArray[index]?.[0] as ArrayLike<number> | string | undefined
      if (typeof color === 'string' && /^#[\da-f]{6}$/i.test(color)) {
        return [
          [color.slice(1, 3), color.slice(3, 5), color.slice(5, 7)]
            .map((component) => Number.parseInt(component, 16))
            .join(','),
        ]
      }
      return color ? [Array.from(color).join(',')] : []
    })
    return {
      text: content.items.map((item) => ('str' in item ? item.str : '')).join(' '),
      imageCount: operators.fnArray.filter((operator) =>
        [OPS.paintImageXObject, OPS.paintInlineImageXObject, OPS.paintImageMaskXObject].includes(
          operator,
        ),
      ).length,
      fillColors: [...new Set(fillColors)],
      annotationSubtypes: annotations.map((annotation) => annotation.subtype),
    }
  } finally {
    await loadingTask.destroy()
  }
}

test('a user opens a PDF in the retained community renderer', async ({ page }) => {
  await page.goto('/?format=pdf&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"][accept*=".pdf"]').setInputFiles({
    name: 'community.pdf',
    mimeType: 'application/pdf',
    buffer: await fixture(),
  })

  await expect(editor.locator('.ribbon-tabs')).toBeVisible()
  await expect(editor.locator('.pdf-body')).toBeVisible()
  await expect(editor.locator('.pdf-page-content canvas').first()).toBeVisible()
})

test('PDF attachments share the panel, typed operations and native history, and save exact file bytes', async ({
  page,
}) => {
  await page.goto(hostUrl(FULLSCREEN))
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  const source = await PDFDocument.create()
  source.addPage([300, 400])
  await source.attach(Uint8Array.of(4, 0, 255), '原件.txt', { description: '签收记录' })
  const open = async (bytes: Buffer) => {
    await editor
      .locator('input[type="file"][accept*=".pdf"]')
      .setInputFiles({ name: 'attachments.pdf', mimeType: 'application/pdf', buffer: bytes })
    await expect(editor.locator('.pdf-page-content canvas').first()).toBeVisible()
  }
  await open(Buffer.from(await source.save()))
  let revision = 0,
    sequence = 0
  const run = async (operation: string, args: Record<string, unknown> = {}) => {
    const ack = await executePdfCommand(page, {
      commandId: 'attachments-' + ++sequence,
      baseRevision: revision,
      operation,
      arguments: args,
    })
    revision = Number(ack.revision)
    return ack.output
  }
  expect(await run('pdf.attachment.list')).toMatchObject({
    total: 1,
    attachments: [{ name: '原件.txt', description: '签收记录', size: 3 }],
  })
  await editor.getByRole('button', { name: '视图', exact: true }).click()
  await editor.getByRole('button', { name: '附件', exact: true }).click()
  const panel = editor.getByRole('region', { name: '附件' })
  await expect(panel.getByText('原件.txt', { exact: true })).toBeVisible()
  const payload = Buffer.from([0, 1, 2, 17, 254, 255])
  await panel
    .locator('input[type=file]')
    .setInputFiles({ name: '采样.bin', mimeType: 'application/octet-stream', buffer: payload })
  await expect(panel.getByText('采样.bin', { exact: true })).toBeVisible()
  expect(await run('pdf.attachment.list', { limit: 1 })).toMatchObject({ total: 2, nextOffset: 1 })
  await run('pdf.attachment.remove', { name: '原件.txt' })
  await run('pdf.history.undo')
  const [original] = await Promise.all([
    page.waitForEvent('download'),
    run('pdf.attachment.export', { name: '原件.txt' }),
  ])
  expect(await readFile((await original.path())!)).toEqual(Buffer.from([4, 0, 255]))
  await page.evaluate(() => {
    window.__codexVisualHost.stagedFiles['attachment-from-broker'] = 'AP8B'
  })
  await run('pdf.attachment.add_staged', {
    name: 'from-agent.csv',
    size: 3,
    blobId: 'attachment-from-broker',
    description: 'from MCP',
  })
  const agentRow = panel.getByRole('listitem').filter({ hasText: 'from-agent.csv' })
  await agentRow.getByRole('button', { name: '移除' }).click()
  await expect(agentRow).toHaveCount(0)
  await run('pdf.history.undo')
  await expect(agentRow).toBeVisible()
  const [download] = await Promise.all([page.waitForEvent('download'), run('pdf.document.save')])
  const saved = await readFile((await download.path())!)
  const task = getDocument({ data: new Uint8Array(saved) })
  await download.saveAs(test.info().outputPath('embedded-files.pdf'))
  const doc = await task.promise
  const attachments = await doc.getAttachments()
  expect(attachments?.size).toBe(3)
  expect(
    Buffer.from(
      attachments?.get('采样.bin')?.content ?? (await doc.getAttachmentContent('采样.bin')) ?? [],
    ),
  ).toEqual(payload)
  expect(Buffer.from((await doc.getAttachmentContent('from-agent.csv')) ?? [])).toEqual(
    Buffer.from([0, 255, 1]),
  )
  await task.destroy()
  await open(saved)
  expect(await run('pdf.attachment.list')).toMatchObject({ total: 3 })
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('an edited PDF saves through the session-bound local persistence protocol', async ({
  page,
}) => {
  await page.goto(hostUrl(SPLIT))
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  await openFixture(page)

  await executePdfCommand(page, {
    commandId: 'pdf-host-save-rotation',
    baseRevision: 0,
    operation: 'pdf.page.set_rotation',
    arguments: { pageIndex: 0, rotation: 90 },
  })
  const downloadPromise = page.waitForEvent('download', { timeout: 5_000 })
  const acknowledgement = await executePdfCommand(page, {
    commandId: 'pdf-host-save',
    baseRevision: 1,
    operation: 'pdf.document.save',
    arguments: {},
  })
  const download = await downloadPromise

  expect(acknowledgement).toMatchObject({ ok: true, dirty: false })
  expect(download.suggestedFilename()).toBe('community.pdf')
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.downloads.at(-1)))
    .toMatchObject({
      fileName: 'community.pdf',
      mimeType: 'application/pdf',
      size: expect.any(Number),
    })
  expect(await page.evaluate(() => window.__codexVisualHost.events)).toEqual(
    expect.arrayContaining([
      'tool:office_editor_begin_document_save',
      'tool:office_editor_commit_document_save',
    ]),
  )
})

test('a staged PDF page replacement hydrates in the mounted host and can be undone', async ({
  page,
}) => {
  await page.goto(hostUrl(FULLSCREEN))
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  await openFixture(page)
  const bytes = await fixture('Replacement page')
  await page.evaluate((base64) => {
    window.__codexVisualHost.stagedFiles.replacement = base64
  }, bytes.toString('base64'))
  const replaced = await executePdfCommand(page, {
    commandId: 'replace-page-bytes',
    baseRevision: 0,
    operation: 'pdf.page.replace_staged',
    arguments: { name: 'replacement.pdf', blobId: 'replacement', size: bytes.length, pages: [0] },
  })
  const editor = page.frameLocator('#editor-frame')
  await expect(
    editor.locator('.textLayer').getByText('Replacement page', { exact: true }),
  ).toBeAttached()
  await executePdfCommand(page, {
    commandId: 'undo-page-bytes',
    baseRevision: Number(replaced.revision),
    operation: 'pdf.history.undo',
    arguments: {},
  })
  await expect(
    editor.locator('.textLayer').getByText('Original community PDF content', { exact: true }),
  ).toBeAttached()
})

test('AcroForm design shares new and saved widgets between the visual editor, MCP, undo and the reopened file', async ({
  page,
}) => {
  await page.goto(hostUrl(FULLSCREEN))
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  const fixture = await PDFDocument.create()
  const p = fixture.addPage([400, 300])
  fixture.getForm().createCheckBox('Approval').addToPage(p, { x: 20, y: 25, width: 18, height: 18 })
  const open = async (bytes: Buffer) => {
    await editor
      .locator('input[type=file][accept*=".pdf"]')
      .setInputFiles({ name: 'design.pdf', mimeType: 'application/pdf', buffer: bytes })
    await expect(editor.locator('.pdf-page-content canvas').first()).toBeVisible()
  }
  await open(Buffer.from(await fixture.save()))
  let revision = 0,
    seq = 0
  const run = async (operation: string, args: Record<string, unknown> = {}) => {
    const a = await executePdfCommand(page, {
      commandId: 'widget-' + ++seq,
      baseRevision: revision,
      operation,
      arguments: args,
    })
    revision = Number(a.revision)
    return a.output as {
      widgets: Array<{ id: string; name: string; rect: number[]; kind: string }>
      id: string
    }
  }
  const existing = (await run('pdf.form.list_widgets')).widgets[0]!
  await editor.getByRole('button', { name: '表单设计', exact: true }).click()
  await editor.getByRole('button', { name: '文本框', exact: true }).click()
  const layer = editor.locator('.pdf-formdesign-layer').first()
  await layer.click({ position: { x: 100, y: 70 } })
  const draft = (await run('pdf.form.list_widgets')).widgets.find((w) => w.kind === 'text')!
  expect(draft).toBeDefined()
  const properties = editor.locator('.pdf-formdesign-props')
  await expect(properties.getByRole('button', { name: '取消', exact: true })).toBeVisible()
  await properties.getByRole('button', { name: '完成', exact: true }).click()
  await layer.getByTitle(draft.name, { exact: true }).click()
  await expect(properties).toBeVisible()
  await expect(properties.getByRole('button', { name: '取消', exact: true })).toHaveCount(0)
  await run('pdf.form.update_field', {
    id: draft.id,
    changes: { name: 'Recipient', required: true, value: 'Taylor' },
  })
  const box = [40, 45, 65, 70]
  await run('pdf.form.update_field', { id: existing.id, changes: { rect: box } })
  await run('pdf.form.remove_field', { id: existing.id })
  await editor.getByRole('button', { name: /^撤销/ }).click()
  expect((await run('pdf.form.list_widgets')).widgets).toEqual(
    expect.arrayContaining([expect.objectContaining({ name: 'Approval', rect: box })]),
  )
  await run('pdf.form.add_field', {
    kind: 'choice',
    name: 'Team',
    rect: [30, 100, 190, 120],
    pageIndex: 0,
    options: ['North', 'South'],
    value: 'South',
  })
  await run('pdf.form.add_field', {
    kind: 'text',
    name: 'SignedOn',
    rect: [200, 220, 370, 246],
    pageIndex: 0,
    dateFormat: 'yyyy-mm-dd',
  })
  const [file] = await Promise.all([page.waitForEvent('download'), run('pdf.document.save')])
  const bytes = await readFile((await file.path())!)
  const doc = await PDFDocument.load(bytes)
  expect(doc.getForm().getTextField('Recipient').isRequired()).toBe(true)
  expect(doc.getForm().getTextField('Recipient').getText()).toBe('Taylor')
  expect(doc.getForm().getDropdown('Team').getSelected()).toEqual(['South'])
  expect(doc.getForm().getCheckBox('Approval').acroField.getWidgets()[0]!.getRectangle()).toEqual({
    x: 40,
    y: 45,
    width: 25,
    height: 25,
  })
  await open(bytes)
  const saved = (await run('pdf.form.list_widgets')).widgets
  expect(saved).toHaveLength(4)
  await editor.getByRole('button', { name: '填写表单', exact: true }).click()
  const date = editor.getByPlaceholder('yyyy-mm-dd')
  await expect(date).toBeVisible()
  await date.fill('2024-02-29')
  await date.press('Enter')
  await expect(date).toHaveValue('2024-02-29')
  await expect(editor.getByRole('button', { name: '选择日期' })).toBeVisible()
  await expect(
    run('pdf.form.set_value', { kind: 'text', name: 'SignedOn', value: '2024-02-31' }),
  ).rejects.toThrow(/yyyy-mm-dd/)
  await run('pdf.form.set_value', { kind: 'text', name: 'Recipient', value: 'Reviewed' })
  const [filled] = await Promise.all([page.waitForEvent('download'), run('pdf.document.save')])
  const result = await PDFDocument.load(await readFile((await filled.path())!))
  expect(result.getForm().getTextField('Recipient').getText()).toBe('Reviewed')
  expect(result.getForm().getTextField('SignedOn').getText()).toBe('2024-02-29')
  await filled.saveAs(test.info().outputPath('interactive-form.pdf'))
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('Bates numbering follows visible page order and writes searchable text to the requested range', async ({
  page,
}) => {
  await page.goto(hostUrl(FULLSCREEN))
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  const fixture = await PDFDocument.create()
  const names = ['First', 'Second', 'Third']
  for (const name of names) {
    const p = fixture.addPage([400, 300])
    p.drawText(name, { x: 60, y: 150, size: 12 })
    if (name === 'Third') {
      p.setCropBox(10, 20, 360, 240)
      p.node.set(PDFName.of('UserUnit'), fixture.context.obj(2))
      p.node.set(PDFName.of('Rotate'), fixture.context.obj(90))
    }
  }
  await editor
    .locator('input[type=file][accept*=".pdf"]')
    .setInputFiles({
      name: 'numbering.pdf',
      mimeType: 'application/pdf',
      buffer: Buffer.from(await fixture.save()),
    })
  await expect(editor.locator('.pdf-page-content canvas').first()).toBeVisible()
  const reorder = await executePdfCommand(page, {
    commandId: 'bates-order',
    baseRevision: 0,
    operation: 'pdf.page.reorder',
    arguments: { pageOrder: [2, 0, 1] },
  })
  await editor.getByRole('button', { name: '页面', exact: true }).click()
  await editor.getByRole('button', { name: 'Bates 编号', exact: true }).click()
  const dialog = editor.getByRole('dialog', { name: 'Bates 编号' })
  await dialog.getByRole('textbox', { name: '前缀' }).fill('DRAFT-')
  await dialog.getByRole('button', { name: '应用编号' }).click()
  await expect(editor.getByText('DRAFT-000001', { exact: true }).first()).toBeVisible()
  const undo = await executePdfCommand(page, {
    commandId: 'bates-undo',
    baseRevision: Number(reorder.revision),
    operation: 'pdf.history.undo',
    arguments: {},
  })
  await expect(editor.getByText('DRAFT-000001', { exact: true })).toHaveCount(0)
  const applied = await executePdfCommand(page, {
    commandId: 'bates-final',
    baseRevision: Number(undo.revision),
    operation: 'pdf.document.apply_bates',
    arguments: {
      prefix: 'CASE-',
      start: 98,
      digits: 3,
      firstPage: 1,
      lastPage: 2,
      position: 'bottom-left',
      fontSize: 10,
      color: [1, 0, 0],
    },
  })
  expect(applied.output).toMatchObject({ count: 2 })
  const [download] = await Promise.all([
    page.waitForEvent('download'),
    editor.getByRole('button', { name: '保存', exact: true }).click(),
  ])
  const bytes = await readFile((await download.path())!)
  await download.saveAs(test.info().outputPath('bates-pages.pdf'))
  const task = getDocument({ data: Uint8Array.from(bytes) })
  try {
    const doc = await task.promise
    for (let i = 0; i < 3; i++) {
      const p = await doc.getPage(i + 1)
      const content = (await p.getTextContent()).items.filter((item) => 'str' in item)
      expect(content.map((item) => item.str).join('')).toContain(['Third', 'First', 'Second'][i]!)
      const number = content.find((item) => item.str.startsWith('CASE-'))
      if (i === 2) expect(number).toBeUndefined()
      else expect(number?.str).toBe(['CASE-098', 'CASE-099'][i])
      if (i === 0) {
        const viewport = p.getViewport({ scale: 1 })
        const xy = viewport.convertToViewportPoint(number!.transform[4]!, number!.transform[5]!)
        expect(xy[0]).toBeCloseTo(28, 0)
        expect(viewport.height - xy[1]!).toBeCloseTo(28, 0)
      }
      expect(content.some((item) => item.str.includes('DRAFT-'))).toBe(false)
    }
  } finally {
    await task.destroy()
  }
})

test('calibrated PDF distances from a drag and MCP share history and reopen as native labelled lines', async ({
  page,
}) => {
  await page.goto(hostUrl(FULLSCREEN))
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  await openFixture(page)
  const editor = page.frameLocator('#editor-frame')
  await editor.getByRole('button', { name: '注释', exact: true }).click()
  await editor.getByRole('button', { name: '测量', exact: true }).click()
  const layer = editor.locator('.pdf-draw-layer').first()
  const box = (await layer.boundingBox())!
  const x = box.x + box.width * 0.15,
    y = box.y + box.height * 0.55
  await page.mouse.move(x, y)
  await page.mouse.down()
  await page.mouse.move(x + box.width / 4, y, { steps: 8 })
  await page.mouse.up()
  const dialog = editor.getByRole('dialog')
  await dialog.locator('input[type=number]').fill('5')
  await dialog.locator('input[type=text]').fill('m')
  await dialog.getByRole('button').last().click()
  await expect(layer.getByText('5.00 m')).toBeVisible()
  const ack = await executePdfCommand(page, {
    commandId: 'measure-line',
    baseRevision: 0,
    operation: 'pdf.measure.add',
    arguments: {
      pageIndex: 0,
      from: [15, 30],
      to: [115, 30],
      calibration: { length: 2.5, unit: 'm' },
    },
  })
  expect(ack.output).toMatchObject({ label: '2.50 m' })
  await editor.getByRole('button', { name: /^撤销/ }).click()
  await expect(layer.getByText('2.50 m')).toHaveCount(0)
  const redo = await executePdfCommand(page, {
    commandId: 'measure-redo',
    baseRevision: Number(ack.revision),
    operation: 'pdf.history.redo',
    arguments: {},
  })
  await expect(layer.getByText('2.50 m')).toBeVisible()
  const metric = await executePdfCommand(page, {
    commandId: 'measure-unicode',
    baseRevision: Number(redo.revision),
    operation: 'pdf.measure.add',
    arguments: {
      pageIndex: 0,
      from: [30, 85],
      to: [80, 85],
      calibration: { length: 3, unit: '米' },
    },
  })
  const resized = await executePdfCommand(page, {
    commandId: 'resize-measure-unicode',
    baseRevision: Number(metric.revision),
    operation: 'pdf.measure.update',
    arguments: {
      id: (metric.output as { id: string }).id,
      pageIndex: 0,
      from: [30, 85],
      to: [130, 85],
    },
  })
  expect(resized.output).toMatchObject({ label: '6.00 米' })
  const [download] = await Promise.all([
    page.waitForEvent('download'),
    editor.getByRole('button', { name: '保存', exact: true }).click(),
  ])
  const bytes = await readFile((await download.path())!)
  const task = getDocument({ data: Uint8Array.from(bytes) })
  try {
    const p = await (await task.promise).getPage(1)
    const lines = (await p.getAnnotations()).filter((a) => a.subtype === 'Line')
    expect(lines.map((a) => a.contentsObj.str)).toEqual(['5.00 m', '2.50 m', '6.00 米'])
    expect(lines[1].lineCoordinates).toEqual([15, 30, 115, 30])
    expect(lines[2].lineCoordinates).toEqual([30, 85, 130, 85])
    expect(lines[2].hasAppearance).toBe(true)
  } finally {
    await task.destroy()
  }
  await download.saveAs(test.info().outputPath('measured-lines.pdf'))
})

test('an offscreen PDF releases page canvases and resumes the same document', async ({ page }) => {
  await page.goto(hostUrl(SPLIT))
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  await openFixture(page)

  const editor = page.frameLocator('#editor-frame')
  await editor.locator('#root').evaluate((root) => {
    root.dispatchEvent(
      Object.assign(new Event('contentvisibilityautostatechange'), { skipped: true }),
    )
  })
  await expect(editor.locator('.pdf-page-content canvas')).toHaveCount(0)

  await editor.locator('#root').evaluate((root) => {
    root.dispatchEvent(
      Object.assign(new Event('contentvisibilityautostatechange'), { skipped: false }),
    )
  })
  await expect(editor.locator('.pdf-page-content canvas').first()).toBeVisible()

  const state = await page.evaluate(() => window.__codexVisualHost)
  expect(state.editorLoads).toBe(1)
  expect(state.errors).toEqual([])
})

test('PDF stores each dirty edit version only once', async ({ page }) => {
  await page.goto(hostUrl(SPLIT))
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  await openFixture(page)

  // Browser import checkpoints the clean document for exact continuation (ADR 0012).
  // Observe it before editing so it cannot satisfy the first dirty-version assertion.
  await expect.poll(() => page.evaluate(() => window.__codexVisualHost.recoveryCommits)).toBe(1)

  await page.evaluate(() => {
    window.__codexVisualHost.enqueueCommand({
      commandId: 'pdf-recovery-v1',
      baseRevision: 0,
      operation: 'pdf.page.set_rotation',
      arguments: { pageIndex: 0, rotation: 90 },
    })
  })
  await expect.poll(() => page.evaluate(() => window.__codexVisualHost.recoveryCommits)).toBe(2)

  await page.waitForTimeout(2_300)
  expect(await page.evaluate(() => window.__codexVisualHost.recoveryCommits)).toBe(2)

  await page.evaluate(() => {
    window.__codexVisualHost.enqueueCommand({
      commandId: 'pdf-recovery-v2',
      baseRevision: 1,
      operation: 'pdf.page.set_rotation',
      arguments: { pageIndex: 0, rotation: 180 },
    })
  })
  await expect.poll(() => page.evaluate(() => window.__codexVisualHost.recoveryCommits)).toBe(3)
})

test('an MCP staged PDF opens in the same retained community renderer', async ({ page }) => {
  const bytes = await fixture()
  await page.goto('/?format=pdf&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  await page.evaluate(
    ({ data, size }) => {
      const state = window.__codexVisualHost
      state.stagedFiles['pdf-fixture'] = data
      state.commands.push({
        commandId: 'open-pdf',
        baseRevision: 0,
        operation: 'pdf.document.load_staged',
        arguments: {
          blobId: 'pdf-fixture',
          name: 'community.pdf',
          size,
        },
      })
    },
    { data: bytes.toString('base64'), size: bytes.length },
  )

  const editor = page.frameLocator('#editor-frame')
  await expect(editor.locator('.ribbon-tabs')).toBeVisible()
  await expect(editor.locator('.pdf-page-content canvas').first()).toBeVisible()
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (acknowledgement) => acknowledgement.commandId === 'open-pdf',
        ),
      ),
    )
    .toMatchObject({ ok: true, fileName: 'community.pdf' })
})

test('a positive staged-open acknowledgement makes the next PDF mutation immediately safe', async ({
  page,
}) => {
  const bytes = await fixture()
  await page.goto('/?format=pdf&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  await page.evaluate(
    ({ data, size }) => {
      window.__codexVisualHost.enqueueCommand(
        {
          commandId: 'open-before-immediate-rotation',
          baseRevision: 0,
          operation: 'pdf.document.load_staged',
          arguments: {
            blobId: 'pdf-immediate-rotation-fixture',
            name: 'immediate.pdf',
            size,
          },
        },
        { blobId: 'pdf-immediate-rotation-fixture', base64: data },
      )
    },
    { data: bytes.toString('base64'), size: bytes.length },
  )
  await page.waitForFunction(() =>
    window.__codexVisualHost.acknowledgements.some(
      (entry) => entry.commandId === 'open-before-immediate-rotation' && entry.ok === true,
    ),
  )

  await page.evaluate(() => {
    window.__codexVisualHost.enqueueCommand({
      commandId: 'immediate-rotation',
      baseRevision: 1,
      operation: 'pdf.page.set_rotation',
      arguments: { pageIndex: 0, rotation: 90 },
    })
  })
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (entry) => entry.commandId === 'immediate-rotation',
        ),
      ),
    )
    .toMatchObject({ ok: true, revision: 2 })
})

test('user undo and typed MCP delete share state through save and reopen', async ({ page }) => {
  const fixture = await annotatedFixture()
  await page.goto('/?format=pdf&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  const fileInput = editor.locator('input[type="file"][accept*=".pdf"]')
  await fileInput.setInputFiles({
    name: 'review.pdf',
    mimeType: 'application/pdf',
    buffer: fixture.buffer,
  })
  const renderedPage = editor.locator('.pdf-page').first()
  await expect(renderedPage.locator('.pdf-page-content canvas')).toBeVisible()

  const pageBox = await renderedPage.boundingBox()
  expect(pageBox).not.toBeNull()
  const scale = pageBox!.width / 420
  const highlightPosition = { x: 100 * scale, y: 69 * scale }
  await renderedPage.click({ position: highlightPosition })
  await editor.locator('.pdf-del-popup-danger').click()

  const undo = editor.locator('button[aria-label^="撤销"]')
  await expect(undo).toBeEnabled()
  await undo.click()
  await renderedPage.click({ position: highlightPosition })
  await expect(editor.locator('.pdf-del-popup-danger')).toBeVisible()
  await page.keyboard.press('Escape')

  await page.evaluate((deletion) => {
    window.__codexVisualHost.commands.push({
      commandId: 'delete-saved-annotation',
      baseRevision: 0,
      operation: 'pdf.annotation.delete_saved',
      arguments: deletion,
    })
  }, fixture.deletion)
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (acknowledgement) => acknowledgement.commandId === 'delete-saved-annotation',
        ),
      ),
    )
    .toMatchObject({ ok: true, dirty: true })

  const downloadPromise = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'save-pdf',
      baseRevision: 1,
      operation: 'pdf.document.save',
      arguments: {},
    })
  })
  const download = await downloadPromise
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (acknowledgement) => acknowledgement.commandId === 'save-pdf',
        ),
      ),
    )
    .toMatchObject({ ok: true, dirty: false })

  const savedPath = await download.path()
  expect(savedPath).not.toBeNull()
  const savedBytes = await readFile(savedPath!)
  const reopened = await PDFDocument.load(savedBytes)
  const subtypes = reopened
    .getPage(0)
    .node.lookup(PDFName.of('Annots'), PDFArray)
    .asArray()
    .map((reference) =>
      reopened.context
        .lookup(reference, PDFDict)
        .lookup(PDFName.of('Subtype'), PDFName)
        .decodeText(),
    )
  expect(subtypes).toEqual(['Underline'])

  await fileInput.setInputFiles({
    name: 'review-reopened.pdf',
    mimeType: 'application/pdf',
    buffer: savedBytes,
  })
  await expect(editor.locator('.pdf-page-content canvas').first()).toBeVisible()
  await renderedPage.click({ position: highlightPosition })
  await expect(editor.locator('.pdf-del-popup-danger')).toBeHidden()
})

test('typed MCP text and image content-stream edits survive browser save and reopen', async ({
  page,
}) => {
  await page.goto('/?format=pdf&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  const fileInput = editor.locator('input[type="file"][accept*=".pdf"]')
  await fileInput.setInputFiles({
    name: 'content-stream.pdf',
    mimeType: 'application/pdf',
    buffer: await fixture(),
  })
  await expect(editor.locator('.pdf-page-content canvas').first()).toBeVisible()

  await page.evaluate((image) => {
    window.__codexVisualHost.commands.push(
      {
        commandId: 'insert-searchable-text',
        baseRevision: 0,
        operation: 'pdf.text.insert',
        arguments: {
          pageIndex: 0,
          origin: [30, 190],
          text: 'Inserted through typed MCP',
          fontSize: 14,
          color: [20, 40, 60],
          font: 'arial',
        },
      },
      {
        commandId: 'insert-content-image',
        baseRevision: 1,
        operation: 'pdf.image.insert',
        arguments: {
          pageIndex: 0,
          rect: [250, 170, 300, 220],
          image,
          layer: 'aboveText',
        },
      },
    )
  }, TINY_PNG)

  for (const commandId of ['insert-searchable-text', 'insert-content-image']) {
    await expect
      .poll(() =>
        page.evaluate((id) => {
          return window.__codexVisualHost.acknowledgements.find(
            (acknowledgement) => acknowledgement.commandId === id,
          )
        }, commandId),
      )
      .not.toBeUndefined()
    const acknowledgement = await page.evaluate((id) => {
      return window.__codexVisualHost.acknowledgements.find(
        (candidate) => candidate.commandId === id,
      )
    }, commandId)
    if (acknowledgement?.ok !== true) {
      throw new Error(`Unexpected acknowledgement: ${JSON.stringify(acknowledgement)}`)
    }
    expect(acknowledgement).toMatchObject({ ok: true, dirty: true })
  }

  const downloadPromise = page.waitForEvent('download')
  await page.evaluate(() => {
    window.__codexVisualHost.commands.push({
      commandId: 'save-content-stream',
      baseRevision: 2,
      operation: 'pdf.document.save',
      arguments: {},
    })
  })
  const download = await downloadPromise
  await expect
    .poll(() =>
      page.evaluate(() =>
        window.__codexVisualHost.acknowledgements.find(
          (acknowledgement) => acknowledgement.commandId === 'save-content-stream',
        ),
      ),
    )
    .toMatchObject({ ok: true, dirty: false })

  const savedPath = await download.path()
  expect(savedPath).not.toBeNull()
  const savedBytes = await readFile(savedPath!)
  const loadingTask = getDocument({ data: new Uint8Array(savedBytes) })
  try {
    const reopened = await loadingTask.promise
    const reopenedPage = await reopened.getPage(1)
    const content = await reopenedPage.getTextContent()
    expect(content.items.map((item) => ('str' in item ? item.str : '')).join(' ')).toContain(
      'Inserted through typed MCP',
    )
    const operators = await reopenedPage.getOperatorList()
    expect(
      operators.fnArray.filter((operator) =>
        [OPS.paintImageXObject, OPS.paintInlineImageXObject, OPS.paintImageMaskXObject].includes(
          operator,
        ),
      ),
    ).not.toEqual([])
  } finally {
    await loadingTask.destroy()
  }

  await fileInput.setInputFiles({
    name: 'content-stream-reopened.pdf',
    mimeType: 'application/pdf',
    buffer: savedBytes,
  })
  await expect(editor.locator('.pdf-page-content canvas').first()).toBeVisible()
})

test('typed MCP replaces text and transforms, replaces, then deletes an existing image', async ({
  page,
}) => {
  await page.goto('/?format=pdf&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  const fileInput = editor.locator('input[type="file"][accept*=".pdf"]')
  await fileInput.setInputFiles({
    name: 'existing-content.pdf',
    mimeType: 'application/pdf',
    buffer: await fixture(),
  })
  await expect(editor.locator('.pdf-page-content canvas').first()).toBeVisible()

  await executePdfCommand(page, {
    commandId: 'replace-existing-text',
    baseRevision: 0,
    operation: 'pdf.text.replace',
    arguments: {
      pageIndex: 0,
      rect: [0, 230, 420, 280],
      oldText: 'Original community PDF content',
      newText: 'Replaced through typed MCP',
      fontSize: 18,
    },
  })
  await executePdfCommand(page, {
    commandId: 'seed-existing-image',
    baseRevision: 1,
    operation: 'pdf.image.insert',
    arguments: {
      pageIndex: 0,
      rect: [250, 170, 300, 220],
      image: TINY_PNG,
      layer: 'aboveText',
    },
  })
  const seeded = await savePdfCommand(page, 'save-replaced-content', 2)
  await expect(pdfPageEvidence(seeded)).resolves.toMatchObject({
    text: expect.stringContaining('Replaced through typed MCP'),
    imageCount: 1,
  })

  await executePdfCommand(page, {
    commandId: 'transform-existing-image',
    baseRevision: 3,
    operation: 'pdf.image.transform',
    arguments: {
      pageIndex: 0,
      oldRect: [250, 170, 300, 220],
      rect: [240, 140, 320, 220],
      layer: 'belowText',
      quarterTurns: 1,
    },
  })
  const transformed = await savePdfCommand(page, 'save-transformed-image', 4)
  await expect(pdfPageEvidence(transformed)).resolves.toMatchObject({ imageCount: 1 })

  await executePdfCommand(page, {
    commandId: 'replace-existing-image',
    baseRevision: 5,
    operation: 'pdf.image.replace',
    arguments: {
      pageIndex: 0,
      oldRect: [240, 140, 320, 220],
      rect: [240, 140, 320, 220],
      image: TINY_PNG,
      layer: 'aboveText',
    },
  })
  const replaced = await savePdfCommand(page, 'save-replaced-image', 6)
  await expect(pdfPageEvidence(replaced)).resolves.toMatchObject({ imageCount: 1 })

  await executePdfCommand(page, {
    commandId: 'delete-existing-image',
    baseRevision: 7,
    operation: 'pdf.image.delete',
    arguments: { pageIndex: 0, oldRect: [240, 140, 320, 220] },
  })
  const deleted = await savePdfCommand(page, 'save-deleted-image', 8)
  await expect(pdfPageEvidence(deleted)).resolves.toMatchObject({
    text: expect.stringContaining('Replaced through typed MCP'),
    imageCount: 0,
  })

  await fileInput.setInputFiles({
    name: 'existing-content-reopened.pdf',
    mimeType: 'application/pdf',
    buffer: deleted,
  })
  await expect(editor.locator('.pdf-page-content canvas').first()).toBeVisible()
})

test('typed MCP embeds CJK text and preserves bounded selection-level colors', async ({ page }) => {
  await page.goto('/?format=pdf&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"][accept*=".pdf"]').setInputFiles({
    name: 'font-parity.pdf',
    mimeType: 'application/pdf',
    buffer: await fixture(),
  })
  await expect(editor.locator('.pdf-page-content canvas').first()).toBeVisible()

  await executePdfCommand(page, {
    commandId: 'insert-cjk-text',
    baseRevision: 0,
    operation: 'pdf.text.insert',
    arguments: {
      pageIndex: 0,
      origin: [30, 190],
      text: '中文可搜索\n한국어 검색\nنص عربي',
      fontSize: 14,
      color: [10, 20, 30],
      lineLeading: 20,
    },
  })
  await executePdfCommand(page, {
    commandId: 'replace-with-mixed-colors',
    baseRevision: 1,
    operation: 'pdf.text.replace',
    arguments: {
      pageIndex: 0,
      rect: [0, 230, 420, 280],
      oldText: 'Original community PDF content',
      newText: 'Color split',
      fontSize: 18,
      colorRuns: [
        { start: 0, end: 5, color: [255, 0, 0] },
        { start: 6, end: 11, color: [0, 0, 255] },
      ],
    },
  })
  const saved = await savePdfCommand(page, 'save-font-parity', 2)
  const evidence = await pdfPageEvidence(saved)
  expect(evidence.text).toContain('中文可搜索')
  expect(evidence.text.replaceAll(' ', '')).toContain('한국어검색')
  expect(evidence.text.normalize('NFKC').replaceAll(' ', '')).toContain('نصعربي')
  expect(evidence.text).toContain('Color split')
  expect(evidence.fillColors).toEqual(expect.arrayContaining(['255,0,0', '0,0,255']))
})

test('typed MCP replaces and explicitly clears generated PDF stamps', async ({ page }) => {
  await page.goto('/?format=pdf&width=720&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"][accept*=".pdf"]').setInputFiles({
    name: 'stamp-final-state.pdf',
    mimeType: 'application/pdf',
    buffer: await fixture(),
  })
  await expect(editor.locator('.pdf-page-content canvas').first()).toBeVisible()

  await executePdfCommand(page, {
    commandId: 'set-generated-stamp',
    baseRevision: 0,
    operation: 'pdf.stamp.set',
    arguments: {
      watermark: {
        text: 'DRAFT',
        angle: -30,
        opacity: 0.2,
        color: '#cc0000',
        sizeRatio: 0.2,
      },
      headerFooter: null,
    },
  })
  const stamped = await savePdfCommand(page, 'save-generated-stamp', 1)
  await expect(pdfPageEvidence(stamped)).resolves.toMatchObject({
    annotationSubtypes: ['Stamp'],
  })

  await executePdfCommand(page, {
    commandId: 'clear-generated-stamp',
    baseRevision: 2,
    operation: 'pdf.stamp.set',
    arguments: { watermark: null, headerFooter: null },
  })
  const cleared = await savePdfCommand(page, 'save-cleared-stamp', 3)
  await expect(pdfPageEvidence(cleared)).resolves.toMatchObject({
    annotationSubtypes: [],
  })
})

test('PDF community renderer remains visible in the 420px Codex narrow sidebar', async ({
  page,
}) => {
  await page.goto(hostUrl(NARROW))
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  await openFixture(page)

  const editor = page.frameLocator('#editor-frame')
  await expect(editor.locator('.app')).toBeVisible()
  await expect(editor.locator('.pdf-body')).toBeVisible()
  await expect(editor.locator('.status-bar')).toBeVisible()
  await expect(editor.locator('.host-fullscreen[aria-pressed]')).toBeVisible()
  await expect(page.locator('#editor-frame')).toHaveScreenshot('pdf-narrow-sidebar.png')

  const state = await page.evaluate(() => window.__codexVisualHost)
  expect(state.editorLoads).toBe(1)
  expect(state.errors).toEqual([])
})

test('PDF community renderer remains mounted in the 720px Codex split view', async ({ page }) => {
  await page.goto(hostUrl(SPLIT))
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  await openFixture(page)

  const editor = page.frameLocator('#editor-frame')
  await expect(editor.locator('.app')).toBeVisible()
  await expect(editor.locator('.pdf-body')).toBeVisible()
  await expect(editor.locator('.host-fullscreen[aria-pressed]')).toBeInViewport()
  await expect(page.locator('#editor-frame')).toHaveScreenshot('pdf-split-view.png')

  const state = await page.evaluate(() => window.__codexVisualHost)
  expect(state.editorLoads).toBe(1)
  expect(state.errors).toEqual([])
})

test('PDF community renderer first fullscreen follows host mount readiness', async ({ page }) => {
  await page.goto(hostUrl(SPLIT, true))
  await page.waitForFunction(
    ({ fullscreenWidth }) => {
      const state = window.__codexVisualHost
      return (
        state?.displayMode === 'fullscreen' &&
        state.polls > 0 &&
        state.sizeNotifications.some((size) => size.width === fullscreenWidth)
      )
    },
    { fullscreenWidth: FULLSCREEN.width },
  )
  await openFixture(page)

  const editor = page.frameLocator('#editor-frame')
  await expect(editor.locator('.pdf-page-content canvas').first()).toBeVisible()
  await expect(editor.locator('.host-fullscreen[aria-pressed]')).toHaveAttribute(
    'aria-pressed',
    'true',
  )
  await expect(page.locator('#editor-frame')).toHaveCSS('width', `${FULLSCREEN.width}px`)
  await expect(page.locator('#editor-frame')).toHaveScreenshot('pdf-first-fullscreen.png')

  const state = await page.evaluate(() => window.__codexVisualHost)
  const firstSize = state.events.findIndex((event) => event.startsWith('size:'))
  const firstPoll = state.events.indexOf('tool:office_editor_poll')
  const fullscreenRequest = state.events.indexOf('display-request:fullscreen')
  expect(firstSize).toBeGreaterThanOrEqual(0)
  expect(firstSize).toBeLessThan(firstPoll)
  expect(firstPoll).toBeLessThan(fullscreenRequest)
  expect(state.editorLoads).toBe(1)
  expect(state.errors).toEqual([])
})

test('PDF community renderer exits fullscreen without remounting its iframe', async ({ page }) => {
  await page.goto(hostUrl(SPLIT, true))
  await page.waitForFunction(() => window.__codexVisualHost?.displayMode === 'fullscreen')
  await openFixture(page)

  const editor = page.frameLocator('#editor-frame')
  await editor.locator('.host-fullscreen[aria-pressed]').click()
  await page.waitForFunction(() => window.__codexVisualHost?.displayMode === 'inline')

  await expect(page.locator('#editor-frame')).toHaveCSS('width', `${SPLIT.width}px`)
  await expect(editor.locator('.app')).toBeVisible()
  await expect(editor.locator('.pdf-page-content canvas').first()).toBeVisible()
  await expect(editor.locator('.host-fullscreen[aria-pressed]')).toHaveAttribute(
    'aria-pressed',
    'false',
  )
  await expect(page.locator('#editor-frame')).toHaveScreenshot('pdf-exit-fullscreen.png')

  const state = await page.evaluate(() => window.__codexVisualHost)
  expect(state.events).toContain('display-request:inline')
  expect(state.editorLoads).toBe(1)
  expect(state.polls).toBeGreaterThan(0)
  expect(state.errors).toEqual([])
})

test('a saved highlight comment shares its editable thread with the mounted MCP route', async ({page}) => {
  const source = await annotatedFixture('Review the invoice')
  await page.goto(hostUrl(FULLSCREEN))
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  const file = editor.locator('input[type="file"][accept*=".pdf"]')
  await file.setInputFiles({ name: 'comments.pdf', mimeType: 'application/pdf', buffer: source.buffer })
  const sheet = editor.locator('.pdf-page').first()
  const card = editor.locator('.pdf-note-card')
  await expect(card).toHaveText(/Review the invoice/)
  const scale = (await sheet.boundingBox())!.width / 420
  await sheet.click({position: { x: 100 * scale, y: 69 * scale }})
  await expect(editor.locator('.pdf-note-card-active')).toBeVisible()
  await executePdfCommand(page, { commandId: 'markup-comment-edit', baseRevision: 0, operation: 'pdf.note.update_saved',
    arguments: { ...source.deletion, quadPoints: [40,242,180,242,40,220,180,220], oldContents: 'Review the invoice', contents: 'Checked totals' } })
  await expect(card.locator('.pdf-note-comment-body')).toHaveText('Checked totals')
  await editor.locator('button[aria-label^="撤销"]').click()
  await expect(card.locator('.pdf-note-comment-body')).toHaveText('Review the invoice')
  await card.click()
  await card.locator('.pdf-note-reply-box textarea').fill('Approved')
  await card.locator('.pdf-note-reply-send').click()
  const saved = await savePdfCommand(page, 'markup-comment-save', 1)
  await file.setInputFiles({ name: 'reopened.pdf', mimeType: 'application/pdf', buffer: saved })
  await expect(card).toHaveCount(1)
  await expect(card.locator('.pdf-note-comment-body')).toHaveText(['Review the invoice', 'Approved'])
  await editor.getByRole('button', { name: '视图', exact: true }).click()
  await editor.getByRole('button', { name: '批注', exact: true }).click()
  const filter = editor.getByRole('searchbox', { name: '按内容或作者筛选批注' })
  await filter.fill('missing')
  await expect(editor.locator('.pdf-comment-row')).toHaveCount(0)
  await filter.fill('approved')
  const thread = editor.locator('.pdf-comment-row')
  await expect(thread).toContainText('Review the invoice')
  await thread.click()
  await expect(editor.locator('.pdf-note-card-active')).toContainText('Approved')
})

test('a user adds a PDF bookmark and can undo an MCP rename before saving and reopening', async ({ page }) => {
  await page.goto(hostUrl(FULLSCREEN))
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  await openFixture(page)
  const editor = page.frameLocator('#editor-frame')
  await editor.getByRole('button', { name:'视图', exact:true }).click()
  await editor.getByRole('button', { name:'大纲', exact:true }).click()
  await editor.getByRole('button', {name:'添加书签'}).click()
  await editor.locator('.pdf-bookmark-form input').fill('Invoice')
  await editor.locator('.pdf-bookmark-form input').press('Enter')
  const item = editor.locator('.pdf-outline-item')
  await expect(item).toHaveText('Invoice')
  await executePdfCommand(page, { commandId:'bookmark-rename', baseRevision:0, operation:'pdf.bookmark.rename',
    arguments:{path:[0], title:'Reviewed invoice', expectedTitle:'Invoice'} })
  await expect(item).toHaveText('Reviewed invoice')
  await editor.locator('button[aria-label^="撤销"]').click()
  await expect(item).toHaveText('Invoice')
  const saved = await savePdfCommand(page, 'save-bookmarks', 1)
  const loading = getDocument({data:Uint8Array.from(saved)})
  try {
    const doc = await loading.promise
    expect(await doc.getOutline()).toMatchObject([{title:'Invoice'}])
  } finally { await loading.destroy() }
  await editor.locator('input[type="file"][accept*=".pdf"]').setInputFiles({
    name:'saved-bookmarks.pdf', mimeType:'application/pdf', buffer:saved,
  })
  await expect(item).toHaveText('Invoice')
  await executePdfCommand(page, {commandId:'delete-bookmark',baseRevision:2,operation:'pdf.bookmark.delete',arguments:{path:[0]}})
  await expect(item).toHaveCount(0)
})

test('PDF search filters matches in the mounted editor by letter case and whole word', async ({ page }) => {
  await page.goto(hostUrl(NARROW))
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"][accept*=".pdf"]').setInputFiles({
    name: 'find.pdf', mimeType: 'application/pdf', buffer: await fixture('Cat cat category.'),
  })
  await expect(editor.locator('.pdf-page').first()).toBeVisible()
  await editor.getByRole('button', { name: '视图', exact: true }).click()
  await editor.getByRole('button', { name: '搜索', exact: true }).click()
  const query = editor.locator('.pdf-search-input')
  await query.fill('cat')
  const count = editor.locator('.pdf-search-count')
  await expect(count).toHaveText('1 / 3')
  const matchCase = editor.getByRole('button', { name: '区分大小写', exact: true })
  const wholeWord = editor.getByRole('button', { name: '全词匹配', exact: true })
  await matchCase.click()
  await expect(matchCase).toHaveAttribute('aria-pressed', 'true')
  await expect(count).toHaveText('1 / 2')
  await wholeWord.click()
  await expect(count).toHaveText('1 / 1')
  await matchCase.click()
  await expect(count).toHaveText('1 / 2')
  await query.press('Enter')
  await expect(count).toHaveText('2 / 2')
})

test('PDF links drawn in the editor and added by MCP share Undo and reopen as native links', async ({
  page,
}) => {
  await page.goto(hostUrl(FULLSCREEN))
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  await openFixture(page)
  const editor = page.frameLocator('#editor-frame')
  await editor.getByRole('button', { name: '编辑', exact: true }).click()
  await editor.getByRole('button', { name: '链接', exact: true }).click()
  const drawing = editor.locator('.pdf-draw-layer.pdf-draw-active').first()
  const bounds = (await drawing.boundingBox())!
  const x = bounds.x + bounds.width * 0.2
  const y = bounds.y + bounds.height * 0.3
  await page.mouse.move(x, y)
  await page.mouse.down()
  await page.mouse.move(x + 60, y + 24, { steps: 4 })
  await page.mouse.up()
  const dialog = editor.getByRole('dialog', { name: '添加链接' })
  await dialog.getByLabel('网址').fill('https://example.com/manual')
  await dialog.getByRole('button', { name: '确定' }).click()
  const boxes = editor.locator('.pdf-page > .pdf-draw-layer rect[stroke="#3b82f6"]')
  await expect(boxes).toHaveCount(1)
  await executePdfCommand(page, {
    commandId: 'undo-link',
    baseRevision: 0,
    operation: 'pdf.history.undo',
    arguments: {},
  })
  await expect(boxes).toHaveCount(0)
  await executePdfCommand(page, {
    commandId: 'add-link',
    baseRevision: 1,
    operation: 'pdf.drawing.add',
    arguments: {
      kind: 'link',
      pageIndex: 0,
      rect: [20, 20, 160, 55],
      url: 'https://example.com/review',
    },
  })
  await expect(boxes).toHaveCount(1)
  const saved = await savePdfCommand(page, 'save-link', 2)
  await editor.locator('input[type="file"][accept*=".pdf"]').setInputFiles({
    name: 'links.pdf',
    mimeType: 'application/pdf',
    buffer: saved,
  })
  await expect(editor.locator('.pdf-link')).toHaveAttribute('href', 'https://example.com/review')
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('exports a displayed PDF page to a decodable JPEG with its page number', async ({ page }) => {
  await page.goto(hostUrl(FULLSCREEN))
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  await openFixture(page)
  const editor = page.frameLocator('#editor-frame')
  const download = page.waitForEvent('download')
  await editor.getByRole('button', { name: '导出为 JPG', exact: true }).click()
  const delivered = await download
  expect(delivered.suggestedFilename()).toBe('community-1.jpg')
  const jpg = await readFile((await delivered.path())!)
  expect([...jpg.subarray(0, 2)]).toEqual([255, 216])
  const size = await page.evaluate(async (encoded) => {
    const decoded = Uint8Array.from(atob(encoded), (ch) => ch.charCodeAt(0))
    const image = await createImageBitmap(new Blob([decoded], { type: 'image/jpeg' }))
    const size = [image.width, image.height]
    image.close()
    return size
  }, jpg.toString('base64'))
  expect(size.every((value) => value > 0)).toBe(true)
})

test('PDF caret and polygon use the annotation ribbon, drawing command and file history', async ({
  page,
}) => {
  await page.goto(hostUrl(FULLSCREEN))
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  await openFixture(page)
  const editor = page.frameLocator('#editor-frame')
  await editor.getByRole('button', { name: '注释', exact: true }).click()
  await editor.getByRole('button', { name: '插入符', exact: true }).click()
  await editor.locator('.pdf-page > .pdf-draw-active').click({ position: { x: 40, y: 60 } })
  const shapes = editor.locator('.pdf-page > .pdf-draw-layer .pdf-draw-shape')
  await expect(shapes).toHaveCount(1)
  await executePdfCommand(page, {
    commandId: 'undo-caret',
    baseRevision: 0,
    operation: 'pdf.history.undo',
    arguments: {},
  })
  await expect(shapes).toHaveCount(0)
  await executePdfCommand(page, {
    commandId: 'redo-caret',
    baseRevision: 1,
    operation: 'pdf.history.redo',
    arguments: {},
  })
  await executePdfCommand(page, {
    commandId: 'add-polygon',
    baseRevision: 2,
    operation: 'pdf.drawing.add',
    arguments: {
      kind: 'polygon',
      pageIndex: 0,
      vertices: [
        [30, 40],
        [90, 50],
        [70, 100],
      ],
      width: 2,
      color: [1, 0, 0],
    },
  })
  await expect(shapes).toHaveCount(2)
  const output = await PDFDocument.load(await savePdfCommand(page, 'save-shapes', 3))
  const annotations = output.getPage(0).node.lookup(PDFName.of('Annots'), PDFArray)
  const types = Array.from({ length: annotations.size() }, (_, i) =>
    annotations.lookup(i, PDFDict).lookup(PDFName.of('Subtype'), PDFName).decodeText(),
  )
  expect(types).toEqual(expect.arrayContaining(['Caret', 'Polygon']))
})

test('enlarged scan pixels have a smooth transition on the mounted PDF page', async ({ page }) => {
  await page.goto(hostUrl(SPLIT))
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const fixture = await PDFDocument.create()
  const png = await page.evaluate(() => {
    const canvas = document.createElement('canvas')
    canvas.width = 16
    canvas.height = 8
    const context = canvas.getContext('2d')!
    context.fillStyle = '#000'
    context.fillRect(0, 0, 8, 8)
    context.fillStyle = '#fff'
    context.fillRect(8, 0, 8, 8)
    return canvas.toDataURL('image/png')
  })
  const image = await fixture.embedPng(png)
  fixture.addPage([160, 80]).drawImage(image, { x: 0, y: 0, width: 160, height: 80 })
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"][accept*=".pdf"]').setInputFiles({
    name: 'scanned-page.pdf',
    mimeType: 'application/pdf',
    buffer: Buffer.from(await fixture.save()),
  })
  const canvas = editor.locator('.pdf-page-content canvas').first()
  await expect(canvas).toBeVisible()
  const pixels = await canvas.evaluate((node: HTMLCanvasElement) => {
    const { width, height } = node
    const row = node.getContext('2d')!.getImageData(0, Math.floor(height / 2), width, 1).data
    return Array.from(row).filter((_, index) => index % 4 === 0)
  })
  expect(pixels[Math.floor(pixels.length / 4)]).toBe(0)
  expect(pixels[Math.floor((3 * pixels.length) / 4)]).toBe(255)
  expect(new Set(pixels.filter((value) => value > 0 && value < 255)).size).toBeGreaterThan(2)
})

test('PDF zooms the page to 800 percent within the page bitmap budget', async ({ page }) => {
  await page.goto(hostUrl(FULLSCREEN))
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const doc = await PDFDocument.create()
  const sheet = doc.addPage([900, 900])
  sheet.drawText('Zoom target', { x: 20, y: 860, size: 18 })
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"][accept*=".pdf"]').setInputFiles({
    name: 'zoom.pdf',
    mimeType: 'application/pdf',
    buffer: Buffer.from(await doc.save()),
  })
  const slider = editor.locator('.zoom-slider')
  await slider.press('End')
  expect(await slider.inputValue()).toBe('800')
  const canvas = editor.locator('.pdf-page-content canvas').first()
  await expect
    .poll(() => canvas.evaluate((c: HTMLCanvasElement) => parseFloat(c.style.width)))
    .toBe(7200)
  const pixels = await canvas.evaluate((c: HTMLCanvasElement) => c.width * c.height)
  expect(pixels).toBeLessThanOrEqual(48_000_000)
  expect(pixels).toBeGreaterThan(47_900_000)
  await expect(editor.locator('.pdf-page-content .textLayer')).toContainText('Zoom target')
})

test('long PDF drawings remain visible at 800 percent zoom', async ({ page }) => {
  await page.goto(hostUrl(FULLSCREEN))
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)
  const doc = await PDFDocument.create()
  doc.addPage([12_000, 50]).drawRectangle({ width: 12_000, height: 50, color: rgb(1, 0, 0) })
  const editor = page.frameLocator('#editor-frame')
  await editor.locator('input[type="file"][accept*=".pdf"]').setInputFiles({
    name: 'long-drawing.pdf', mimeType: 'application/pdf', buffer: Buffer.from(await doc.save()),
  })
  const canvas = editor.locator('.pdf-page-content canvas').first()
  await expect(canvas).toBeVisible()
  await editor.locator('.zoom-slider').press('End')
  await expect.poll(() => canvas.evaluate((node: HTMLCanvasElement) => node.style.width)).toBe('96000px')
  const pixel = await canvas.evaluate((node: HTMLCanvasElement) =>
    Array.from(node.getContext('2d')!.getImageData(4, 4, 1, 1).data))
  expect(pixel).toEqual([255, 0, 0, 255])
})
