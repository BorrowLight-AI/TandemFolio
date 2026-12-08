import { readFile } from 'node:fs/promises'
import { test, expect } from '@playwright/test'
import JSZip from 'jszip'
import { createBlankPptx } from '../../packages/pptx-engine/src/index'
import { EQUATION_INLINE_SLIDE } from '../../packages/pptx-engine/tests/fixtures/powerpoint-equations'

test('native slide equations share Ribbon, typed edits, undo and reopened PowerPoint math', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  const editor = page.frameLocator('#editor-frame')
  await expect(editor.locator('.stage-rel')).toBeVisible()
  await editor.getByRole('button', { name: '插入', exact: true }).click()
  const equation = editor.getByRole('button', { name: '公式', exact: true })
  await equation.click()
  const dialog = editor.locator('.modal-backdrop .modal')
  const input = dialog.getByRole('textbox')
  await input.fill('\\frac{12}{5}')
  await dialog.locator('button.primary').click()
  await expect(dialog).toHaveCount(0)
  // Sample the mounted slide canvas: the horizontal fraction rule has ink on both sides.
  const fractionIsPainted = () =>
    editor.locator('.stage-rel').evaluate(async (stage) => {
      const slide = (await window.slidesApi.getRenderSlides())![0]!
      for (const node of slide.nodes) {
        if (node.type !== 'text' && node.type !== 'shape') continue
        const text = node.text
        if (!text) continue
        const run = text.lines.flatMap((line) => line.runs).find((r) => r.equation)
        if (!run?.equation || !run.ascentPx) continue
        for (const canvas of stage.querySelectorAll('canvas')) {
          const cssWidth = parseFloat(canvas.style.width)
          const bleed = (cssWidth - slide.widthPx) / 2
          const scale = canvas.width / cssWidth
          const left = Math.floor((bleed + node.box.x + text.insets.l + run.x) * scale)
          const top = Math.floor(
            (bleed + node.box.y + text.insets.t + run.baselineY - run.ascentPx) * scale,
          )
          const w = Math.ceil(run.widthPx * scale)
          const h = Math.ceil((run.ascentPx + run.equation.descentPx) * scale)
          const data = canvas.getContext('2d')!.getImageData(left, top, w, h).data
          const rows = Array.from({ length: h }, (_, y) => {
            let longest = 0,
              streak = 0
            for (let x = 0; x < w; x++) {
              const i = (y * w + x) * 4
              streak =
                data[i + 3]! > 127 && Math.max(data[i]!, data[i + 1]!, data[i + 2]!) < 128
                  ? streak + 1
                  : 0
              longest = Math.max(longest, streak)
            }
            return longest
          })
          if (
            rows.some(
              (n, y) =>
                n > w * 0.75 &&
                rows.slice(0, y - 2).some((v) => v > 1) &&
                rows.slice(y + 3).some((v) => v > 1),
            )
          )
            return true
        }
      }
      return false
    })
  await expect.poll(fractionIsPainted).toBe(true)
  let revision = 0,
    count = 0
  async function execute(operation: string, args: Record<string, unknown>) {
    const commandId = 'math-' + ++count
    await page.evaluate((command) => window.__codexVisualHost.enqueueCommand(command), {
      commandId,
      baseRevision: revision,
      operation,
      arguments: args,
    })
    const result = () =>
      page.evaluate(
        (id) => window.__codexVisualHost.acknowledgements.find((a) => a.commandId === id),
        commandId,
      )
    await expect.poll(result).toBeDefined()
    const ack = (await result())!
    expect(ack, JSON.stringify(ack)).toMatchObject({ ok: true })
    revision = Number(ack.revision)
    return ack.output
  }
  const items = async () => editor.locator('body').evaluate(() => window.slidesApi.listEquations(0))
  const list = await execute('pptx.equation.list', { slideIndex: 0 })
  expect(list).toMatchObject({ total: 1, items: [{ latex: '\\frac{12}{5}' }] })
  await equation.click()
  await expect(input).toHaveValue('\\frac{12}{5}')
  await input.fill('\\sqrt{49}')
  await dialog.locator('button.primary').click()
  await expect.poll(items).toMatchObject([{ latex: '\\sqrt{49}' }])
  await execute('pptx.history.undo', {})
  await expect.poll(items).toMatchObject([{ latex: '\\frac{12}{5}' }])
  await execute('pptx.history.redo', {})
  const target = (await items())![0]!
  await execute('pptx.equation.update', {
    slideIndex: 0,
    objectId: target.objectId,
    paragraph: target.paragraph,
    run: target.run,
    expectedLatex: target.latex,
    latex: '\\frac{81}{9}',
  })
  await expect.poll(items).toMatchObject([{ latex: '\\frac{81}{9}' }])
  const download = page.waitForEvent('download')
  await editor.getByRole('button', { name: /^保存/ }).click()
  const bytes = await readFile((await (await download).path())!)
  const mimeType = 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
  await test.info().attach('native-equation.pptx', { body: bytes, contentType: mimeType })
  const deck = await JSZip.loadAsync(bytes)
  const xml = await deck.file('ppt/slides/slide1.xml')!.async('string')
  expect(xml).toMatch(/<m:num>[\s\S]*?<m:t>81<\/m:t>/)
  expect(xml).toMatch(/<m:den>[\s\S]*?<m:t>9<\/m:t>/)
  await editor.getByRole('button', { name: '文件', exact: true }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor
    .locator('input[type=file][accept=".pptx"]')
    .setInputFiles({ name: 'math-reopened.pptx', mimeType, buffer: bytes })
  await expect(editor.locator('.status-bar')).toContainText('math-reopened.pptx')
  await expect.poll(items).toMatchObject([{ latex: '\\frac{81}{9}' }])
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
  await editor.getByRole('button', { name: '插入', exact: true }).click()
  await equation.click()
  await input.fill('x+1')
  await editor.locator('body').evaluate(() => window.slidesApi.newBlank(960))
  await expect(dialog).toHaveCount(0)
  expect(await items()).toEqual([])
})

test('inserts at the active rich text caret and keeps the PowerPoint equation beside it', async ({
  page,
}) => {
  const zip = await JSZip.loadAsync(await createBlankPptx())
  zip.file('ppt/slides/slide1.xml', EQUATION_INLINE_SLIDE)
  await page.goto('/?format=pptx&width=1332&height=900')
  const editor = page.frameLocator('#editor-frame')
  const stage = editor.locator('.stage-rel')
  await expect(stage).toBeVisible()
  await editor.getByRole('button', { name: '文件', exact: true }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type=file][accept=".pptx"]').setInputFiles({
    name: 'inline.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await zip.generateAsync({ type: 'nodebuffer' }),
  })
  await expect(editor.locator('.status-bar')).toContainText('inline.pptx')
  const point = await stage.evaluate(async (el) => {
    const slide = (await window.slidesApi.getRenderSlides())![0]!
    const [eq] = (await window.slidesApi.listEquations(0))!
    const box = slide.nodes.find((n) => n.sourceId === eq!.objectId)!.box
    const rect = el.getBoundingClientRect()
    return {
      x: ((box.x + box.w / 2) * rect.width) / slide.widthPx,
      y: ((box.y + box.h / 2) * rect.height) / slide.heightPx,
    }
  })
  await stage.dblclick({ position: point })
  const text = editor.locator('[contenteditable=true]').first()
  await expect(text).toBeVisible()
  await expect(text.locator('img[alt]')).toHaveCount(1)
  await text.evaluate((el) => {
    const start = el.querySelector('[data-src-run="0"] [data-layout-fragment]')!.firstChild!
    const range = document.createRange()
    range.setStart(start, 2)
    range.collapse(true)
    const selection = window.getSelection()!
    selection.removeAllRanges()
    selection.addRange(range)
  })
  await editor.getByRole('button', { name: '插入', exact: true }).click()
  await editor.getByRole('button', { name: '公式', exact: true }).click()
  const dialog = editor.locator('.modal-backdrop .modal')
  await dialog.getByRole('textbox').fill('\\sqrt{9}')
  await dialog.locator('button.primary').click()
  await expect(dialog).toHaveCount(0)
  await expect
    .poll(() =>
      stage.evaluate(async () => {
        const entries = (await window.slidesApi.listEquations(0))!
        return entries.map((e) => ({ id: e.objectId, latex: e.latex, run: e.run }))
      }),
    )
    .toMatchObject([{ latex: '\\sqrt{9}', run: 1 }, { run: 3 }])
  const download = page.waitForEvent('download')
  await editor.getByRole('button', { name: /^保存/ }).click()
  const saved = await JSZip.loadAsync(await readFile((await (await download).path())!))
  const xml = await saved.file('ppt/slides/slide1.xml')!.async('string')
  expect(xml).toMatch(/<a:t>be<\/a:t>[\s\S]*?<m:rad>[\s\S]*?<a:t>fore <\/a:t>[\s\S]*?<a14:m>/)
})
