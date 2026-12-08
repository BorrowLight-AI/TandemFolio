import { readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { expect, test, type Page } from '@playwright/test'
import { addTable, createBlankPptx, openPptx, savePptx } from '../../packages/pptx-engine/src/index'

const fixturePath = fileURLToPath(
  new URL('../../packages/pptx-engine/tests/fixtures/01_standard_business.pptx', import.meta.url),
)

const NARROW = { width: 420, height: 900 }
const SPLIT = { width: 720, height: 900 }
const FULLSCREEN = { width: 1332, height: 1280 }

function hostUrl(dimensions: { width: number; height: number }, acceptFullscreen = false): string {
  const params = new URLSearchParams({
    format: 'pptx',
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

async function waitForCommunityRenderer(page: Page): Promise<void> {
  await page.waitForFunction(() => {
    const state = window.__codexVisualHost
    return state?.initialized && state.polls > 0 && state.sizeNotifications.length > 0
  })
  await expect(
    page.frameLocator('#editor-frame').locator('.stage-wrap .konvajs-content canvas').first(),
  ).toBeVisible()
}

async function thumbnailPixels(page: Page, slideIndex: number): Promise<string> {
  return page
    .frameLocator('#editor-frame')
    .locator('.thumb')
    .nth(slideIndex)
    .locator('.konvajs-content canvas')
    .first()
    .evaluate((canvas) => (canvas as HTMLCanvasElement).toDataURL())
}

test('PPTX Table Design applies a native style ID, shares undo with MCP and saves the chosen style', async ({
  page,
}) => {
  const deck = await openPptx(await createBlankPptx())
  addTable(deck, 0, { rows: 2, cols: 2, offset: { x: 0, y: 0, cx: 6_000_000, cy: 3_000_000 } })
  await page.goto('/?format=pptx&width=1332&height=900')
  await waitForCommunityRenderer(page)
  const editor = page.frameLocator('#editor-frame')
  await editor.getByRole('button', { name: '文件', exact: true }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type=file][accept=".pptx"]').setInputFiles({
    name: 'table.pptx',
    buffer: Buffer.from(await savePptx(deck)),
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  })
  await expect(editor.locator('.status-bar')).toContainText('table.pptx')
  const box = (await editor.locator('.stage-rel').boundingBox())!
  await page.mouse.click(box.x + box.width / 5, box.y + box.height / 4)
  await editor.getByRole('button', { name: '表格设计', exact: true }).click()
  const field = editor.getByRole('textbox', { name: '表格样式 ID' })
  await expect(field).toHaveValue('{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}', { timeout: 4000 })
  const chosen = '{3C2FFA5D-87B4-456A-9821-1D502468CF0F}'
  await field.fill(chosen)
  await field.press('Enter')
  const table = () =>
    editor
      .locator('body')
      .evaluate(
        async () =>
          (await (window as ClipboardTestWindow).slidesApi.getRenderSlides())![0]!.nodes.find(
            (n) => n.type === 'table',
          )?.styleId,
      )
  await expect.poll(table).toBe(chosen)
  for (const [index, action] of ['undo', 'redo'].entries()) {
    await page.evaluate(
      ({ index, action }) =>
        window.__codexVisualHost.enqueueCommand({
          commandId: action,
          baseRevision: index,
          operation: 'pptx.history.' + action,
          arguments: {},
        }),
      { index, action },
    )
    await expect
      .poll(() =>
        page.evaluate(
          (id) => window.__codexVisualHost.acknowledgements.find((a) => a.commandId === id)?.ok,
          action,
        ),
      )
      .toBe(true)
    await expect.poll(table).toBe(index ? chosen : '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}')
  }
  await page.mouse.click(box.x + box.width / 5, box.y + box.height / 4)
  await editor.getByRole('button', { name: '表格设计', exact: true }).click()
  const lastColumn = editor.getByRole('button', { name: '末列', exact: true })
  await lastColumn.click()
  await expect(lastColumn).toHaveAttribute('aria-pressed', 'true')
  const download = page.waitForEvent('download')
  await editor.getByRole('button', { name: /^保存/ }).click()
  const reopened = await openPptx(await readFile((await (await download).path())!))
  expect(reopened.deck.slides[0]!.elements.find((e) => e.type === 'table')).toMatchObject({
    styleId: chosen,
    styleFlags: { lastCol: true },
  })
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})

test('the product boots the pinned community App and its original Ribbon', async ({ page }) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  await expect(editor.locator('.app')).toBeVisible()
  await expect(editor.locator('.ribbon')).toBeVisible()
  await expect(editor.getByRole('button', { name: '切换' })).toBeVisible()
  await expect(editor.getByRole('button', { name: '动画' })).toBeVisible()
  await expect(editor.locator('.ribbon-body')).toBeVisible()
})

test('PPTX exposes file, save, and fullscreen as accessible icon-only controls', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  const controls = [
    editor.getByRole('button', { name: '文件', exact: true }),
    editor.getByRole('button', { name: /^保存/ }),
    editor.getByRole('button', { name: '全屏', exact: true }),
  ]

  for (const control of controls) {
    await expect(control).toBeVisible()
    await expect(control.locator('svg')).toHaveCount(1)
    await expect(control).toHaveText('')
  }
})

test('PPTX file control starts at the leading edge of the embedded ribbon', async ({ page }) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  const ribbonLeft = await editor
    .locator('.ribbon-tabs')
    .evaluate((element) => element.getBoundingClientRect().left)
  const fileLeft = await editor
    .getByRole('button', { name: '文件', exact: true })
    .evaluate((element) => element.getBoundingClientRect().left)

  expect(fileLeft).toBe(ribbonLeft)
})

test('a generated PPTX saves through the session-bound local persistence protocol', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  await editor.getByRole('button', { name: '新建幻灯片' }).click()
  const downloadPromise = page.waitForEvent('download')
  await editor.getByRole('button', { name: /^保存/ }).click()
  const download = await downloadPromise

  expect(download.suggestedFilename()).toBe('Untitled.pptx')
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.downloads))
    .toEqual([
      {
        fileName: 'Untitled.pptx',
        mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
        size: expect.any(Number),
      },
    ])
  expect(await page.evaluate(() => window.__codexVisualHost.events)).toEqual(
    expect.arrayContaining([
      'tool:office_editor_begin_document_save',
      'tool:office_editor_commit_document_save',
    ]),
  )
})

test('Save As lets the user rename a generated PPTX before local persistence', async ({ page }) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  await editor.getByRole('button', { name: '新建幻灯片' }).click()
  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /另存为/ }).click()

  const dialog = editor.getByRole('dialog', { name: /另存为/ })
  await expect(dialog).toBeVisible()
  await dialog.getByLabel('名称').fill('Renamed Deck')
  const downloadPromise = page.waitForEvent('download')
  await dialog.getByRole('button', { name: '保存' }).click()
  const download = await downloadPromise

  expect(download.suggestedFilename()).toBe('Renamed Deck.pptx')
  await expect
    .poll(() => page.evaluate(() => window.__codexVisualHost.downloads.at(-1)?.fileName))
    .toBe('Renamed Deck.pptx')
})

test('the visible presentation stays painted while the host toggles pinned summary', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  await waitForCommunityRenderer(page)

  const editor = page.frameLocator('#editor-frame')
  await editor.locator('body').evaluate(() => {
    Object.defineProperty(document, 'visibilityState', {
      configurable: true,
      value: 'hidden',
    })
    document.dispatchEvent(new Event('visibilitychange'))
  })

  await expect(editor.locator('.app')).toBeVisible()
  await expect(editor.locator('.stage-wrap')).toBeVisible()
})

test('an offscreen PPTX releases its canvas work and resumes without remounting', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  await waitForCommunityRenderer(page)

  const editor = page.frameLocator('#editor-frame')
  await editor.locator('#root').evaluate((root) => {
    root.dispatchEvent(
      Object.assign(new Event('contentvisibilityautostatechange'), { skipped: true }),
    )
  })
  await expect(editor.locator('.workspace-suspended')).toHaveCount(1)
  await expect(editor.locator('.konvajs-content canvas')).toHaveCount(0)
  await expect
    .poll(() =>
      editor.locator('#root').evaluate((root) => getComputedStyle(root).contentVisibility),
    )
    .toBe('auto')

  await editor.locator('#root').evaluate((root) => {
    root.dispatchEvent(
      Object.assign(new Event('contentvisibilityautostatechange'), { skipped: false }),
    )
  })
  await expect(editor.locator('.stage-wrap .konvajs-content canvas').first()).toBeVisible()

  const state = await page.evaluate(() => window.__codexVisualHost)
  expect(state.editorLoads).toBe(1)
  expect(state.errors).toEqual([])
})

test('a user opens a PPTX and changes slide through the original community renderer', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'community-slides.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(fixturePath),
  })

  const thumbnails = editor.locator('.thumb')
  await expect.poll(() => thumbnails.count()).toBeGreaterThan(1)
  await expect(editor.locator('.stage-wrap .konvajs-content canvas').first()).toBeVisible()

  await thumbnails.nth(1).click()

  await expect(thumbnails.nth(1)).toHaveClass(/active/)
})

test('the original community find and replace survives save and reopen', async ({ page }) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'find-replace-source.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(fixturePath),
  })
  await expect.poll(() => editor.locator('.thumb').count()).toBeGreaterThan(1)

  await editor.getByRole('button', { name: '查找/替换' }).click()
  await editor.getByPlaceholder('查找内容').fill('Q3 Business Review')
  await editor.getByPlaceholder('替换为').fill('Q4 Business Review')
  await editor.getByRole('button', { name: '全部替换' }).click()
  await expect(editor.locator('.find-panel-status')).toHaveText('已替换 1 处')

  const downloadPromise = page.waitForEvent('download')
  await editor.getByRole('button', { name: /^保存/ }).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()

  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'find-replace-saved.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(savedPath!),
  })
  await editor.getByPlaceholder('查找内容').fill('Q4 Business Review')
  await expect(editor.locator('.find-panel-status')).toHaveText('第 0 项，共 1 项')
})

test('the original community text editor preserves a typed title through save and reopen', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'text-edit-source.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(fixturePath),
  })
  await expect.poll(() => editor.locator('.thumb').count()).toBeGreaterThan(1)

  // File-picking may leave focus on a Ribbon control on some hosts.
  await editor.getByRole('button', { name: '文件', exact: true }).focus()
  // The native Tab selection shortcut deliberately applies only on the canvas/body.
  await editor.locator('body').evaluate(() => (document.activeElement as HTMLElement)?.blur())
  await editor.locator('body').press('Tab')
  // Selection is committed through React before the next key starts editing.
  await expect(editor.getByRole('button', { name: '加粗', exact: true })).toBeEnabled()
  await editor.locator('body').press('x')
  const textEditor = editor.locator('[contenteditable="true"]')
  await expect(textEditor).toBeVisible()
  await textEditor.fill('Community Renderer Restored')
  await textEditor.press('Escape')
  await expect(textEditor).toHaveCount(0)

  const downloadPromise = page.waitForEvent('download')
  await editor.getByRole('button', { name: /^保存/ }).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()

  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'text-edit-saved.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(savedPath!),
  })
  await editor.getByRole('button', { name: '查找/替换' }).click()
  await editor.getByPlaceholder('查找内容').fill('Community Renderer Restored')
  await expect(editor.locator('.find-panel-status')).toHaveText('第 0 项，共 1 项')
})

test('the original community canvas preserves a keyboard-moved shape through save and reopen', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'transform-source.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(fixturePath),
  })
  await expect.poll(() => editor.locator('.thumb').count()).toBeGreaterThan(1)

  const before = await thumbnailPixels(page, 0)
  await editor.locator('body').press('Tab')
  await editor.locator('body').press('Shift+ArrowRight')
  await expect.poll(() => thumbnailPixels(page, 0)).not.toBe(before)
  const moved = await thumbnailPixels(page, 0)

  const downloadPromise = page.waitForEvent('download')
  await editor.getByRole('button', { name: /^保存/ }).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()

  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'transform-saved.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(savedPath!),
  })
  await expect.poll(() => thumbnailPixels(page, 0)).toBe(moved)
})

test('the original community ribbon preserves selected-shape bold formatting through save and reopen', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'bold-source.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(fixturePath),
  })
  await expect.poll(() => editor.locator('.thumb').count()).toBeGreaterThan(1)

  const before = await thumbnailPixels(page, 0)
  await editor.locator('body').press('Tab')
  await editor.getByRole('button', { name: '加粗' }).click()
  await expect.poll(() => thumbnailPixels(page, 0)).not.toBe(before)
  const bold = await thumbnailPixels(page, 0)

  const downloadPromise = page.waitForEvent('download')
  await editor.getByRole('button', { name: /^保存/ }).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()

  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'bold-saved.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(savedPath!),
  })
  await expect.poll(() => thumbnailPixels(page, 0)).toBe(bold)
})

test('the original community ribbon preserves paragraph alignment through save and reopen', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'paragraph-alignment-source.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(fixturePath),
  })
  await expect.poll(() => editor.locator('.thumb').count()).toBeGreaterThan(1)

  const before = await thumbnailPixels(page, 0)
  await editor.locator('body').press('Tab')
  await editor.getByRole('button', { name: '段落', exact: true }).click()
  await editor.getByRole('button', { name: '右对齐', exact: true }).click()
  await expect.poll(() => thumbnailPixels(page, 0)).not.toBe(before)
  const aligned = await thumbnailPixels(page, 0)

  const downloadPromise = page.waitForEvent('download')
  await editor.getByRole('button', { name: /^保存/ }).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()

  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'paragraph-alignment-saved.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(savedPath!),
  })
  await expect.poll(() => thumbnailPixels(page, 0)).toBe(aligned)
})

test('the original community canvas deletes a selected object through save and reopen', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'delete-object-source.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(fixturePath),
  })
  await expect.poll(() => editor.locator('.thumb').count()).toBeGreaterThan(1)

  const before = await thumbnailPixels(page, 0)
  await editor.locator('body').press('Tab')
  await editor.locator('body').press('Delete')
  await expect.poll(() => thumbnailPixels(page, 0)).not.toBe(before)
  const deleted = await thumbnailPixels(page, 0)

  const downloadPromise = page.waitForEvent('download')
  await editor.getByRole('button', { name: /^保存/ }).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()

  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'delete-object-saved.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(savedPath!),
  })
  await expect.poll(() => thumbnailPixels(page, 0)).toBe(deleted)
})

test('the original community ribbon adds a slide that survives save and reopen', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'community-slides.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(fixturePath),
  })

  const thumbnails = editor.locator('.thumb')
  await expect.poll(() => thumbnails.count()).toBeGreaterThan(1)
  const initialSlideCount = await thumbnails.count()

  await editor.getByRole('button', { name: '新建幻灯片' }).click()
  await expect(thumbnails).toHaveCount(initialSlideCount + 1)

  const downloadPromise = page.waitForEvent('download')
  await editor.getByRole('button', { name: /^保存/ }).click()
  const download = await downloadPromise
  const savedPath = await download.path()
  expect(savedPath).not.toBeNull()

  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'saved-community-slides.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(savedPath!),
  })
  await expect(thumbnails).toHaveCount(initialSlideCount + 1)
})

test('the original community renderer duplicates a slide through save and reopen', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'duplicate-source.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(fixturePath),
  })

  const thumbnails = editor.locator('.thumb')
  await expect.poll(() => thumbnails.count()).toBeGreaterThan(1)
  const initialSlideCount = await thumbnails.count()
  await thumbnails.nth(1).click({ button: 'right' })
  await editor.getByRole('button', { name: '复制幻灯片' }).click()
  await expect(thumbnails).toHaveCount(initialSlideCount + 1)
  await expect(thumbnails.nth(2)).toHaveClass(/active/)

  const downloadPromise = page.waitForEvent('download')
  await editor.getByRole('button', { name: /^保存/ }).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'duplicated-slides.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(savedPath!),
  })
  await expect(thumbnails).toHaveCount(initialSlideCount + 1)
})

test('the original community renderer deletes a slide through save and reopen', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'delete-source.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(fixturePath),
  })

  const thumbnails = editor.locator('.thumb')
  await expect.poll(() => thumbnails.count()).toBeGreaterThan(1)
  const initialSlideCount = await thumbnails.count()
  await thumbnails.nth(1).click({ button: 'right' })
  await editor.getByRole('button', { name: '删除幻灯片' }).click()
  await expect(thumbnails).toHaveCount(initialSlideCount - 1)
  await expect(thumbnails.nth(1)).toHaveClass(/active/)

  const downloadPromise = page.waitForEvent('download')
  await editor.getByRole('button', { name: /^保存/ }).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'deleted-slide.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(savedPath!),
  })
  await expect(thumbnails).toHaveCount(initialSlideCount - 1)
})

test('the original community renderer reorders slides through save and reopen', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'reorder-source.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(fixturePath),
  })
  const thumbnails = editor.locator('.thumb')
  await expect.poll(() => thumbnails.count()).toBeGreaterThan(1)

  const firstBefore = await thumbnailPixels(page, 0)
  const secondBefore = await thumbnailPixels(page, 1)
  expect(firstBefore).not.toBe(secondBefore)

  await thumbnails.nth(0).evaluate((source) => {
    const transfer = new DataTransfer()
    ;(window as Window & { __pptxDragTransfer?: DataTransfer }).__pptxDragTransfer = transfer
    source.dispatchEvent(new DragEvent('dragstart', { bubbles: true, dataTransfer: transfer }))
  })
  await page.waitForTimeout(50)
  await thumbnails.nth(1).evaluate((target) => {
    const transfer = (window as Window & { __pptxDragTransfer?: DataTransfer }).__pptxDragTransfer
    const rect = target.getBoundingClientRect()
    target.dispatchEvent(
      new DragEvent('dragover', {
        bubbles: true,
        cancelable: true,
        clientX: rect.left + rect.width / 2,
        clientY: rect.bottom - 1,
        dataTransfer: transfer,
      }),
    )
    target.dispatchEvent(
      new DragEvent('drop', {
        bubbles: true,
        cancelable: true,
        clientX: rect.left + rect.width / 2,
        clientY: rect.bottom - 1,
        dataTransfer: transfer,
      }),
    )
  })
  await expect(thumbnails.nth(1)).toHaveClass(/active/)
  await expect.poll(() => thumbnailPixels(page, 0)).toBe(secondBefore)
  await expect.poll(() => thumbnailPixels(page, 1)).toBe(firstBefore)

  const downloadPromise = page.waitForEvent('download')
  await editor.getByRole('button', { name: /^保存/ }).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'reordered-slides.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(savedPath!),
  })
  await expect.poll(() => thumbnailPixels(page, 0)).toBe(secondBefore)
  await expect.poll(() => thumbnailPixels(page, 1)).toBe(firstBefore)
})

test('the original community ribbon undoes a slide lifecycle edit before save and reopen', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  await page.waitForFunction(() => window.__codexVisualHost?.initialized)

  const editor = page.frameLocator('#editor-frame')
  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'undo-source.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(fixturePath),
  })

  const thumbnails = editor.locator('.thumb')
  await expect.poll(() => thumbnails.count()).toBeGreaterThan(1)
  const initialSlideCount = await thumbnails.count()
  await editor.getByRole('button', { name: '新建幻灯片' }).click()
  await expect(thumbnails).toHaveCount(initialSlideCount + 1)
  await editor.getByRole('button', { name: '撤销' }).click()
  await expect(thumbnails).toHaveCount(initialSlideCount)

  const downloadPromise = page.waitForEvent('download')
  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /另存为/ }).click()
  const saveAsDialog = editor.getByRole('dialog', { name: /另存为/ })
  await expect(saveAsDialog).toBeVisible()
  await saveAsDialog.getByRole('button', { name: '保存' }).click()
  const savedPath = await (await downloadPromise).path()
  expect(savedPath).not.toBeNull()
  await editor.getByRole('button', { name: '文件' }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
    name: 'undo-saved.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await readFile(savedPath!),
  })
  await expect(thumbnails).toHaveCount(initialSlideCount)
})

test('PPTX community renderer remains visible in the 420px Codex narrow sidebar', async ({
  page,
}) => {
  await page.goto(hostUrl(NARROW))
  await waitForCommunityRenderer(page)

  const editor = page.frameLocator('#editor-frame')
  await expect(editor.locator('.app')).toBeVisible()
  await expect(editor.locator('.stage-wrap')).toBeVisible()
  await expect(editor.locator('.status-bar')).toBeVisible()
  await expect(editor.locator('.host-fullscreen[aria-pressed]')).toBeVisible()
  await expect(page.locator('#editor-frame')).toHaveScreenshot('pptx-narrow-sidebar.png')

  const state = await page.evaluate(() => window.__codexVisualHost)
  expect(state.editorLoads).toBe(1)
  expect(state.errors).toEqual([])
})

test('PPTX community renderer remains mounted in the 720px Codex split view', async ({ page }) => {
  await page.goto(hostUrl(SPLIT))
  await waitForCommunityRenderer(page)

  const editor = page.frameLocator('#editor-frame')
  await expect(editor.locator('.app')).toBeVisible()
  await expect(editor.locator('.stage-wrap')).toBeVisible()
  await expect(editor.locator('.host-fullscreen[aria-pressed]')).toBeInViewport()
  await expect(page.locator('#editor-frame')).toHaveScreenshot('pptx-split-view.png')

  const state = await page.evaluate(() => window.__codexVisualHost)
  expect(state.editorLoads).toBe(1)
  expect(state.errors).toEqual([])
})

test('PPTX community renderer first fullscreen follows host mount readiness', async ({ page }) => {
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

  const editor = page.frameLocator('#editor-frame')
  await expect(editor.locator('.stage-wrap .konvajs-content canvas').first()).toBeVisible()
  await expect(editor.locator('.host-fullscreen[aria-pressed]')).toHaveAttribute(
    'aria-pressed',
    'true',
  )
  await expect(page.locator('#editor-frame')).toHaveCSS('width', `${FULLSCREEN.width}px`)
  await expect(page.locator('#editor-frame')).toHaveScreenshot('pptx-first-fullscreen.png')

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

test('PPTX community renderer exits fullscreen without remounting its iframe', async ({ page }) => {
  await page.goto(hostUrl(SPLIT, true))
  await page.waitForFunction(() => window.__codexVisualHost?.displayMode === 'fullscreen')

  const editor = page.frameLocator('#editor-frame')
  await editor.locator('.host-fullscreen[aria-pressed]').click()
  await page.waitForFunction(() => window.__codexVisualHost?.displayMode === 'inline')

  await expect(page.locator('#editor-frame')).toHaveCSS('width', `${SPLIT.width}px`)
  await expect(editor.locator('.app')).toBeVisible()
  await expect(editor.locator('.stage-wrap .konvajs-content canvas').first()).toBeVisible()
  await expect(editor.locator('.host-fullscreen[aria-pressed]')).toHaveAttribute(
    'aria-pressed',
    'false',
  )
  await expect(page.locator('#editor-frame')).toHaveScreenshot('pptx-exit-fullscreen.png')

  const state = await page.evaluate(() => window.__codexVisualHost)
  expect(state.events).toContain('display-request:inline')
  expect(state.editorLoads).toBe(1)
  expect(state.polls).toBeGreaterThan(0)
  expect(state.errors).toEqual([])
})

type ClipboardTestWindow = Window & {
  slidesApi: import('../../apps/slides/src/shared/ipc').SlidesApi
}

async function selectionObjects(page: Page) {
  return page
    .frameLocator('#editor-frame')
    .locator('body')
    .evaluate(async () => {
      const slide = (await (window as ClipboardTestWindow).slidesApi.getRenderSlides())![0]!
      return slide.nodes
        .filter((node) => !node.decoration)
        .map((node) => ({ id: node.sourceId, backdrop: !!node.background, type: node.type }))
    })
}

async function copyAsPng(page: Page, commandId: string, objectIds: string[]) {
  await page.evaluate(
    ({ commandId, objectIds }) =>
      window.__codexVisualHost.enqueueCommand({
        commandId,
        baseRevision: 0,
        operation: 'pptx.object.copy_as_image',
        arguments: { slideIndex: 0, objectIds },
      }),
    { commandId, objectIds },
  )
  const ack = () =>
    page.evaluate(
      (id) => window.__codexVisualHost.acknowledgements.find((a) => a.commandId === id),
      commandId,
    )
  await expect.poll(ack).toBeDefined()
  return (await ack())!
}

async function sampleClipboardPng(page: Page) {
  return page.evaluate(async () => {
    const item = (await navigator.clipboard.read()).find((i) => i.types.includes('image/png'))
    if (!item) throw new Error('The clipboard has no PNG image.')
    const image = await createImageBitmap(await item.getType('image/png'))
    const canvas = document.createElement('canvas')
    canvas.width = image.width
    canvas.height = image.height
    const ctx = canvas.getContext('2d')!
    ctx.drawImage(image, 0, 0)
    const pixel = (x: number, y: number) =>
      Array.from(
        ctx.getImageData(Math.floor(canvas.width * x), Math.floor(canvas.height * y), 1, 1).data,
      )
    image.close()
    return {
      width: canvas.width,
      height: canvas.height,
      upperLeft: pixel(0.1, 0.2),
      overlap: pixel(0.6, 0.55),
      upperRight: pixel(0.9, 0.2),
      center: pixel(0.5, 0.5),
    }
  })
}

test.describe('PPTX selection clipboard', () => {
  test.beforeEach(async ({ page, context }) => {
    await context.grantPermissions(['clipboard-read', 'clipboard-write'])
    const { default: PptxGenJS } = await import('pptxgenjs')
    const deck = new PptxGenJS()
    deck.layout = 'LAYOUT_WIDE'
    const slide = deck.addSlide()
    slide.background = { color: 'FF00FF' }
    slide.addShape(deck.ShapeType.rect, {
      objectName: 'Selectable backdrop',
      x: 0,
      y: 0,
      w: 40 / 3,
      h: 7.5,
      fill: { color: 'FFFF00' },
      line: { transparency: 100 },
    })
    for (const [name, x, y, color] of [
      ['Red', 1, 1, 'FF0000'],
      ['Unselected', 1, 1, '00FF00'],
      ['Blue', 2, 1.5, '0000FF'],
    ] as const)
      slide.addShape(deck.ShapeType.rect, {
        objectName: name,
        x,
        y,
        w: 2,
        h: 1,
        fill: { color },
        line: { transparency: 100 },
      })
    slide.addImage({
      objectName: 'Off-slide photo',
      x: -2,
      y: -2,
      w: 2,
      h: 1,
      rotate: 90,
      data: 'image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGNg+M8AAAICAQB7CYF4AAAAAElFTkSuQmCC',
    })
    await page.goto(hostUrl(FULLSCREEN))
    await waitForCommunityRenderer(page)
    const editor = page.frameLocator('#editor-frame')
    await editor.getByRole('button', { name: '文件' }).click()
    await editor.getByRole('button', { name: /打开/ }).click()
    await editor.locator('input[type="file"][accept=".pptx"]').setInputFiles({
      name: 'selection.pptx',
      mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      buffer: Buffer.from((await deck.write({ outputType: 'arraybuffer' })) as ArrayBuffer),
    })
    await expect.poll(() => selectionObjects(page)).toHaveLength(5)
  })

  test('typed MCP captures only the requested objects in slide order, with rotation and off-slide bounds', async ({
    page,
  }) => {
    const objects = await selectionObjects(page)
    const [red, , blue, photo] = objects.filter((n) => !n.backdrop)
    const selected = await copyAsPng(page, 'copy-colors', [blue!.id, red!.id])
    expect(selected).toMatchObject({ ok: true })
    const sample = await sampleClipboardPng(page)
    expect(sample).toMatchObject({
      upperLeft: [255, 0, 0, 255],
      overlap: [0, 0, 255, 255],
      upperRight: [0, 0, 0, 0],
    })
    expect(sample.width / sample.height).toBeCloseTo(2, 1)
    expect(selected.output).toEqual({ width: sample.width, height: sample.height })

    expect(await copyAsPng(page, 'copy-photo', [photo!.id])).toMatchObject({ ok: true })
    const rotated = await sampleClipboardPng(page)
    expect(rotated.center).toEqual([0, 255, 0, 255])
    expect(rotated.height / rotated.width).toBeCloseTo(2, 1)
    expect(await copyAsPng(page, 'missing-photo', [photo!.id, 'missing-object'])).toMatchObject({
      ok: false,
    })
    expect(await sampleClipboardPng(page)).toEqual(rotated)
    expect(
      await copyAsPng(page, 'copy-backdrop', [objects.find((n) => n.backdrop)!.id]),
    ).toMatchObject({ ok: true })
    expect((await sampleClipboardPng(page)).center).toEqual([255, 255, 0, 255])
    const editor = page.frameLocator('#editor-frame')
    expect(
      await editor
        .locator('body')
        .evaluate(() => (window as ClipboardTestWindow).slidesApi.isDirty()),
    ).toBe(false)
    expect(
      await editor
        .locator('body')
        .evaluate(() => (window as ClipboardTestWindow).slidesApi.restoreHistory('undo')),
    ).toBeNull()
  })

  test('Copy as Picture uses the object menu and normal Copy pastes an editable object', async ({
    page,
  }) => {
    const editor = page.frameLocator('#editor-frame')
    await page.evaluate(() => navigator.clipboard.writeText('Existing clipboard text'))
    const stage = editor.locator('.stage-rel')
    // This point is inside the green rectangle and outside the overlapping blue rectangle.
    const point = { x: 1.5 / (40 / 3), y: 1.25 / 7.5 }
    await expect.poll(() => stage.evaluate((slide, at) => {
      const slideRect = slide.getBoundingClientRect()
      const clientX = slideRect.left + slideRect.width * at.x
      const clientY = slideRect.top + slideRect.height * at.y
      return [...slide.querySelectorAll('canvas')].some((canvas) => {
        const layer = canvas.getBoundingClientRect()
        if (!layer.width || !layer.height) return false
        const x = Math.floor((clientX - layer.left) * canvas.width / layer.width)
        const y = Math.floor((clientY - layer.top) * canvas.height / layer.height)
        const pixel = canvas.getContext('2d')?.getImageData(x, y, 1, 1).data
        return pixel?.[0] === 0 && pixel[1] === 255 && pixel[2] === 0 && pixel[3] === 255
      })
    }, point)).toBe(true)
    const bounds = (await stage.boundingBox())!
    await stage.click({
      button: 'right',
      position: { x: bounds.width * point.x, y: bounds.height * point.y },
    })
    await editor.getByRole('button', { name: '复制为图片' }).click()
    await expect(editor.locator('.status-msg')).toContainText('已复制 1 个元素')
    const image = await sampleClipboardPng(page)
    expect(image.width / image.height).toBeCloseTo(2, 1)
    expect(image.center).toEqual([0, 255, 0, 255])
    const body = editor.locator('body')
    await body.press('ControlOrMeta+c')
    await expect
      .poll(() =>
        page.evaluate(async () => {
          for (const item of await navigator.clipboard.read()) {
            if (
              item.types.includes('image/png') &&
              item.types.includes('text/html') &&
              (await (await item.getType('text/html')).text()).includes('data-tandemfolio-copy=')
            )
              return true
          }
          return false
        }),
      )
      .toBe(true)
    const clipboardKind = () =>
      body.evaluate(() => (window as ClipboardTestWindow).slidesApi.clipboardExternal())
    expect(await clipboardKind()).toMatchObject({ kind: 'internal' })
    await body.press('ControlOrMeta+v')
    await expect
      .poll(
        async () =>
          (await selectionObjects(page)).filter((n) => n.type === 'shape' && !n.backdrop).length,
      )
      .toBe(4)
    await page.evaluate(() => navigator.clipboard.writeText('copied in another app'))
    expect(await clipboardKind()).toEqual({ kind: 'text', text: 'copied in another app' })
  })

  test('reports denied browser clipboard writes and preserves ordinary editable copy', async ({
    page,
    context,
  }) => {
    const cdp = await context.newCDPSession(page)
    await cdp.send('Browser.setPermission', {
      permission: { name: 'clipboard-write', allowWithoutGesture: true },
      setting: 'denied',
      browserContextId: (await cdp.send('Target.getTargetInfo')).targetInfo.browserContextId,
      origin: new URL(page.url()).origin,
    })
    const id = (await selectionObjects(page)).find((n) => !n.backdrop)!.id
    expect(await copyAsPng(page, 'denied-copy', [id])).toMatchObject({
      ok: false,
      message: expect.stringMatching(/clipboard.*(host|site).*Copy as Picture/i),
    })
    const body = page.frameLocator('#editor-frame').locator('body')
    await body.press('Tab')
    await body.press('ControlOrMeta+c')
    await expect
      .poll(() =>
        body.evaluate(() => (window as ClipboardTestWindow).slidesApi.clipboardExternal()),
      )
      .toMatchObject({ kind: 'internal' })
    expect(await body.evaluate(() => (window as ClipboardTestWindow).slidesApi.isDirty())).toBe(
      false,
    )
  })
})
