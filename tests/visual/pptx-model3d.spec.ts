import { readFile } from 'node:fs/promises'
import { expect, test } from '@playwright/test'
import JSZip from 'jszip'
import { wedgeGlb } from '../../packages/pptx-engine/tests/fixtures/model3d-data'

test('the Insert ribbon opens a local 3D model and a cancelled turn leaves its view intact', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  const editor = page.frameLocator('#editor-frame')
  await expect(editor.locator('.stage-rel')).toBeVisible()
  await editor.getByRole('button', { name: '插入', exact: true }).click()
  const pick = page.waitForEvent('filechooser')
  await editor.getByRole('button', { name: '3D 模型', exact: true }).click()
  await (
    await pick
  ).setFiles({ name: 'Local.glb', mimeType: 'model/gltf-binary', buffer: wedgeGlb() })
  const handle = editor.getByRole('button', { name: '拖动以旋转 3D 模型' })
  await expect(handle).toBeVisible()
  const box = (await handle.boundingBox())!
  const x = box.x + box.width / 2,
    y = box.y + box.height / 2
  await page.mouse.move(x, y)
  await page.mouse.down()
  await page.mouse.move(x + 30, y + 10, { steps: 4 })
  await handle.dispatchEvent('pointercancel')
  await page.mouse.up()
  const state = () =>
    editor.locator('body').evaluate(async () => {
      const slide = (await window.slidesApi.getRenderSlides())![0]!
      const pic = slide.nodes.find((n) => n.type === 'picture' && n.name === 'Local.glb')
      return pic?.type === 'picture' ? pic.model3d : null
    })
  expect(await state()).toEqual({ ax: 0, ay: 0, az: 0 })
  await editor.getByRole('button', { name: '撤销', exact: true }).click()
  await expect.poll(state).toBeNull()
})

test('a native 3D model turns on the canvas and through MCP, with shared undo and a saved rendering', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  const editor = page.frameLocator('#editor-frame')
  await expect(editor.locator('.stage-rel')).toBeVisible()
  await page.waitForFunction(() => window.__codexVisualHost?.polls > 0)
  let revision = 0
  let sequence = 0
  async function execute<T = Record<string, unknown>>(
    operation: string,
    args: Record<string, unknown> = {},
  ) {
    const commandId = 'model-' + ++sequence
    await page.evaluate((command) => window.__codexVisualHost.enqueueCommand(command), {
      commandId,
      baseRevision: revision,
      operation,
      arguments: args,
    })
    const result = () =>
      page.evaluate(
        (id) => window.__codexVisualHost.acknowledgements.find((entry) => entry.commandId === id),
        commandId,
      )
    await expect.poll(result).toMatchObject({ ok: true })
    const ack = (await result())!
    revision = Number(ack.revision)
    return ack.output as T
  }
  const model = () =>
    editor.locator('body').evaluate(async () => {
      const slide = (await window.slidesApi.getRenderSlides())![0]!
      const pic = slide.nodes.find((n) => n.type === 'picture' && n.name === 'Two faces')
      if (pic?.type !== 'picture') return null
      return { id: pic.sourceId, rot: pic.model3d, poster: pic.dataUrl }
    })
  const bytes = wedgeGlb()
  await execute('pptx.model3d.add_bytes', {
    slideIndex: 0,
    extension: 'glb',
    name: 'Two faces',
    data: bytes.toString('base64'),
    xEmu: 2300000,
    yEmu: 1100000,
    widthEmu: 4500000,
    heightEmu: 3000000,
  })
  const front = { ax: 0, ay: 0, az: 0 }
  await expect.poll(() => model().then((m) => m?.rot), { timeout: 3000 }).toEqual(front)
  const initial = (await model())!
  const hasModelPixels = (poster: string) =>
    page.evaluate(async (url) => {
      const image = new Image()
      image.src = url
      await image.decode()
      const canvas = document.createElement('canvas')
      canvas.width = image.naturalWidth
      canvas.height = image.naturalHeight
      const ctx = canvas.getContext('2d')!
      ctx.drawImage(image, 0, 0)
      const pixels = ctx.getImageData(0, 0, canvas.width, canvas.height).data
      let red = 0,
        transparent = 0
      for (let i = 0; i < pixels.length; i += 4) {
        if (pixels[i + 3] === 0) transparent++
        else if (pixels[i]! > 1.5 * pixels[i + 2]!) red++
      }
      return red > 100 && transparent > 100
    }, poster)
  expect(await hasModelPixels(initial.poster!)).toBe(true)
  await execute('pptx.selection.set', { slideIndex: 0, objectIds: [initial.id] })
  const handle = editor.getByRole('button', { name: '拖动以旋转 3D 模型' })
  await expect(handle).toBeVisible()
  const bounds = (await handle.boundingBox())!
  const x = bounds.x + bounds.width / 2,
    y = bounds.y + bounds.height / 2
  await page.mouse.move(x, y)
  await page.mouse.down()
  await page.mouse.move(x + 48, y - 26, { steps: 12 })
  await page.mouse.up()
  await expect.poll(() => model().then((m) => m?.rot)).toEqual({ ax: -780000, ay: 1440000, az: 0 })
  const dragged = (await model())!
  expect(dragged.poster).not.toEqual(initial.poster)
  await execute('pptx.history.undo')
  await expect.poll(() => model().then((m) => m?.poster)).toBe(initial.poster)
  await expect.poll(() => model().then((m) => m?.rot)).toEqual(front)
  await execute('pptx.history.redo')
  await expect.poll(() => model().then((m) => m?.poster)).toBe(dragged.poster)
  const target = { slideIndex: 0, objectId: (await model())!.id }
  expect(await execute('pptx.model3d.get_rotation', target)).toEqual({
    xDegrees: -13,
    yDegrees: 24,
    zDegrees: 0,
  })
  await execute('pptx.model3d.set_rotation', {
    ...target,
    xDegrees: 30,
    yDegrees: -50,
    zDegrees: 10,
  })
  const final = (await model())!
  expect(final.rot).toEqual({ ax: 1800000, ay: -3000000, az: 600000 })
  expect(final.poster).not.toBe(dragged.poster)
  expect(await hasModelPixels(final.poster!)).toBe(true)
  await editor.getByRole('button', { name: '3D 模型', exact: true }).click()
  await editor.getByRole('button', { name: '左前上方' }).click()
  await expect.poll(() => model().then((m) => m?.rot)).toEqual({ ax: 1800000, ay: 2700000, az: 0 })
  expect(await execute('pptx.model3d.get_rotation', target)).toEqual({
    xDegrees: 30,
    yDegrees: 45,
    zDegrees: 0,
  })
  expect(
    await execute('pptx.model3d.set_rotation', {
      ...target,
      xDegrees: 30,
      yDegrees: 45,
      zDegrees: 0,
    }),
  ).toEqual({ changed: false })
  await execute('pptx.history.undo')
  await expect.poll(() => model().then((m) => m?.poster)).toBe(final.poster)
  const download = page.waitForEvent('download')
  await editor.getByRole('button', { name: /^保存/ }).click()
  const saved = await readFile((await (await download).path())!)
  const mimeType = 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
  await test.info().attach('turned-model.pptx', { body: saved, contentType: mimeType })
  const zip = await JSZip.loadAsync(saved)
  const slide = await zip.file('ppt/slides/slide1.xml')!.async('string')
  expect(slide).toContain('<am3d:rot ax="1800000" ay="-3000000" az="600000"/>')
  expect(
    await zip
      .file(Object.keys(zip.files).find((path) => path.endsWith('.glb'))!)!
      .async('nodebuffer'),
  ).toEqual(bytes)
  await editor.getByRole('button', { name: '文件', exact: true }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor
    .locator('input[type=file][accept=".pptx"]')
    .setInputFiles({ name: 'turned-model.pptx', mimeType, buffer: saved })
  await expect(editor.locator('.status-bar')).toContainText('turned-model.pptx')
  await expect.poll(() => model().then((m) => m?.rot)).toEqual(final.rot)
  expect((await model())?.poster).toBe(final.poster)
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})
