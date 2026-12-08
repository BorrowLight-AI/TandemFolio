import { readFile } from 'node:fs/promises'
import { expect, test } from '@playwright/test'
import JSZip from 'jszip'

test('PPTX master and layout artwork share the drawing canvas, Agent commands and native save', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  const editor = page.frameLocator('#editor-frame')
  await expect(editor.locator('html')).toHaveAttribute('data-live-editor-connection', 'connected')
  await editor.getByRole('button', { name: '视图', exact: true }).click()
  await editor.getByRole('button', { name: '幻灯片母版', exact: true }).click()
  const view = editor.locator('.master-view')
  await expect(view).toBeVisible()
  const canvas = view.locator('.master-stage .konvajs-content').first()
  await view.getByRole('button', { name: '插入文本框' }).click()
  await canvas.click({ position: { x: 230, y: 165 } })
  const text = view.locator('[contenteditable=true]')
  await expect(text).toBeVisible()
  await text.fill('Master branding')
  await text.press('Control+Enter')
  await expect(text).toHaveCount(0)
  const layout = view.locator('.master-thumb-layout').first()
  await layout.click()
  await view.getByRole('button', { name: '形状' }).click()
  await view.locator('[data-prst="lineArrow"]').click()
  await canvas.click({ position: { x: 260, y: 140 } })
  const command = async (
    id: string,
    revision: number,
    operation: string,
    args: Record<string, unknown>,
  ) => {
    await page.evaluate((c) => window.__codexVisualHost.enqueueCommand(c), {
      commandId: id,
      baseRevision: revision,
      operation,
      arguments: args,
    })
    const result = () =>
      page.evaluate(
        (id) => window.__codexVisualHost.acknowledgements.find((a) => a.commandId === id),
        id,
      )
    await expect.poll(result).toBeDefined()
    const ack = await result()
    expect(ack, JSON.stringify(ack)).toMatchObject({ ok: true })
  }
  const layoutPath = 'ppt/slideLayouts/slideLayout1.xml'
  await command('layout-shape', 0, 'pptx.master.object.add', {
    partPath: layoutPath,
    kind: 'ellipse',
    xEmu: 100000,
    yEmu: 200000,
    widthEmu: 900000,
    heightEmu: 400000,
    fillColor: '#00CCAA',
  })
  await command('undo-master', 1, 'pptx.history.undo', {})
  await command('redo-master', 2, 'pptx.history.redo', {})
  await view.getByRole('button', { name: '关闭母版视图' }).click()
  const download = page.waitForEvent('download')
  await command('save-master', 3, 'pptx.document.save', {})
  const bytes = await readFile((await (await download).path())!)
  const zip = await JSZip.loadAsync(bytes)
  expect(await zip.file('ppt/slideMasters/slideMaster1.xml')!.async('string')).toContain(
    'Master branding',
  )
  const layoutXml = await zip.file(layoutPath)!.async('string')
  expect(layoutXml).toContain('<p:cxnSp>')
  expect(layoutXml).toContain('prst="ellipse"')
  expect(layoutXml).toContain('val="00CCAA"')
  await editor.getByRole('button', { name: '文件', exact: true }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'artwork.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: bytes,
  })
  await expect(editor.locator('.status-bar')).toContainText('artwork.pptx')
  await expect
    .poll(() =>
      editor.locator('body').evaluate(async () => {
        const slides = await window.slidesApi.getRenderSlides()
        return slides?.[0]?.nodes.flatMap((n) =>
          n.type === 'text' || n.type === 'shape'
            ? (n.text?.lines
                .map((line) => line.runs.map((run) => run.text).join(''))
                .join('')
                .replace(/\s/g, '') ?? '')
            : '',
        )
      }),
    )
    .toContain('Masterbranding')
})
