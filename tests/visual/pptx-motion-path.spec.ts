import { readFile } from 'node:fs/promises'
import { expect, test } from '@playwright/test'
import JSZip from 'jszip'

test('a motion path endpoint shares native history with MCP and survives reopening the slide', async ({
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
    const commandId = 'motion-' + ++sequence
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
  const { objectId } = await execute<{ objectId: string }>('pptx.object.add', {
    slideIndex: 0,
    kind: 'rect',
    xEmu: 1400000,
    yEmu: 1500000,
    widthEmu: 1200000,
    heightEmu: 600000,
  })
  const oldPath = 'M 0 0 L 0.24 0.1'
  const following = { effect: 'fade', trigger: 'afterPrev', durationMs: 500, delayMs: 150 }
  await execute('pptx.animation.set', {
    slideIndex: 0,
    animations: [
      {
        objectId,
        effect: 'motionPath',
        trigger: 'onClick',
        durationMs: 700,
        delayMs: 0,
        motionPath: oldPath,
      },
      { objectId, ...following },
    ],
  })
  const animations = () => editor.locator('body').evaluate(() => window.slidesApi.getAnimations(0))
  const path = () => animations().then(([item]) => item?.motionPath)
  await expect.poll(path).toBe(oldPath)
  await editor.getByRole('button', { name: '动画', exact: true }).click()
  await editor.getByRole('button', { name: '动画窗格', exact: true }).click()
  await editor.locator('.anim-row').first().click()
  const editPoints = editor.getByRole('button', { name: '编辑顶点', exact: true })
  await expect(editPoints).toBeVisible({ timeout: 2500 })
  await editPoints.click()
  const origin = await editor.locator('body').evaluate(async (_, id) => {
    const slide = (await window.slidesApi.getRenderSlides())![0]!
    const { box } = slide.nodes.find((n) => n.sourceId === id)!
    return { x: (box.x + box.w / 2) / slide.widthPx, y: (box.y + box.h / 2) / slide.heightPx }
  }, objectId)
  const box = (await editor.locator('.stage-rel').boundingBox())!
  const x = box.x + (origin.x + 0.24) * box.width
  const y = box.y + (origin.y + 0.1) * box.height
  await page.mouse.move(x, y)
  await page.mouse.down()
  await page.mouse.move(x + 0.09 * box.width, y + 0.13 * box.height, { steps: 10 })
  await page.mouse.up()
  await expect.poll(path).not.toBe(oldPath)
  const changed = (await path())!
  const numbers = changed.split(' ')
  expect(numbers.slice(0, 4)).toEqual(['M', '0', '0', 'L'])
  expect(Number(numbers[4])).toBeCloseTo(0.33, 2)
  expect(Number(numbers[5])).toBeCloseTo(0.23, 2)
  await execute('pptx.history.undo')
  await expect.poll(path).toBe(oldPath)
  await execute('pptx.history.redo')
  await expect.poll(path).toBe(changed)
  const effects = await execute<{
    items: { index: number; objectId: string; motionPath: string }[]
    total: number
    nextOffset: number
  }>('pptx.animation.list', { slideIndex: 0, limit: 1 })
  expect(effects).toMatchObject({
    items: [{ index: 0, motionPath: changed }],
    total: 2,
    nextOffset: 1,
  })
  const curve = 'M 0 0 C 0.08 0 0.24 0.1 0.33 0.23'
  const target = effects.items[0]!
  await execute('pptx.animation.set_motion_path', {
    slideIndex: 0,
    index: target.index,
    objectId: target.objectId,
    expectedPath: target.motionPath,
    motionPath: curve,
  })
  await expect.poll(path).toBe(curve)
  const first = editor.locator('.anim-row').first()
  if (!(await first.evaluate((row) => row.classList.contains('selected')))) await first.click()
  if ((await editPoints.getAttribute('aria-pressed')) !== 'true') await editPoints.click()
  const position = (dx: number, dy: number) => ({
    x: box.x + (origin.x + dx) * box.width,
    y: box.y + (origin.y + dy) * box.height,
  })
  const drag = async (a: { x: number; y: number }, b: { x: number; y: number }) => {
    await page.mouse.move(a.x, a.y)
    await page.mouse.down()
    await page.mouse.move(b.x, b.y, { steps: 10 })
    await page.mouse.up()
  }
  const end = position(0.33, 0.23)
  await page.mouse.click(end.x, end.y)
  await drag(position(0.24, 0.1), position(0.27, 0.18))
  await expect.poll(path).not.toBe(curve)
  const controls = (await path())!.split(' ').slice(4).map(Number)
  expect(controls[2]).toBeCloseTo(0.27, 2)
  expect(controls[3]).toBeCloseTo(0.18, 2)
  expect(controls.slice(-2)).toEqual([0.33, 0.23])
  const midpoint = position(
    (3 * controls[0]! + 3 * controls[2]! + controls[4]!) / 8,
    (3 * controls[1]! + 3 * controls[3]! + controls[5]!) / 8,
  )
  await page.mouse.dblclick(midpoint.x, midpoint.y)
  await expect.poll(() => path().then((p) => p?.match(/C/g)?.length)).toBe(2)
  const split = (await path())!
  await page.keyboard.press('Escape')
  await expect(editPoints).toHaveAttribute('aria-pressed', 'false')
  await drag(midpoint, { x: midpoint.x + 0.04 * box.width, y: midpoint.y - 0.04 * box.height })
  await expect.poll(path).not.toBe(split)
  const finalPath = (await path())!
  expect(Number(finalPath.split(' ')[1])).toBeCloseTo(0.04, 2)
  expect(Number(finalPath.split(' ')[2])).toBeCloseTo(-0.04, 2)
  const download = page.waitForEvent('download')
  await editor.getByRole('button', { name: /^保存/ }).click()
  const bytes = await readFile((await (await download).path())!)
  const mimeType = 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
  await test.info().attach('reshaped-path.pptx', { body: bytes, contentType: mimeType })
  const zip = await JSZip.loadAsync(bytes)
  expect(await zip.file('ppt/slides/slide1.xml')!.async('string')).toContain(
    'path="' + finalPath + ' E"',
  )
  await editor.getByRole('button', { name: '文件', exact: true }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor
    .locator('input[type=file][accept=".pptx"]')
    .setInputFiles({ name: 'reshaped-path.pptx', mimeType, buffer: bytes })
  await expect(editor.locator('.status-bar')).toContainText('reshaped-path.pptx')
  await expect.poll(animations).toMatchObject([{ motionPath: finalPath }, following])
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})
