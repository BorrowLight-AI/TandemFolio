import { readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, test } from '@playwright/test'
import JSZip from 'jszip'
import { narrationWav } from '../../packages/pptx-engine/tests/fixtures/narration-audio'

const tone = join(tmpdir(), 'tandemfolio-narration-' + process.pid + '.wav')
test.use({
  launchOptions: {
    args: [
      '--use-fake-ui-for-media-stream',
      '--use-fake-device-for-media-stream',
      '--use-file-for-fake-audio-capture=' + tone,
    ],
  },
})
test.beforeAll(async () => {
  await writeFile(tone, narrationWav(2200))
})
test.afterAll(async () => {
  await rm(tone, { force: true })
})

test('a refused browser microphone leaves the presentation untouched and the presenter can exit by keyboard', async ({
  page,
}) => {
  await page.addInitScript(() => {
    Object.defineProperty(navigator.mediaDevices, 'getUserMedia', {
      value: async () => {
        throw new DOMException('Permission denied', 'NotAllowedError')
      },
    })
  })
  await page.goto('/?format=pptx&width=1332&height=900')
  const editor = page.frameLocator('#editor-frame')
  await expect(editor.locator('.stage-rel')).toBeVisible()
  await editor.getByRole('button', { name: '幻灯片放映', exact: true }).click()
  await editor.getByRole('button', { name: '录制', exact: true }).click()
  await editor.getByRole('button', { name: '从头开始录制', exact: true }).click()
  await expect(editor.locator('.ss-record')).toContainText('没有可用的麦克风')
  await editor.getByRole('button', { name: '结束放映', exact: true }).press('Enter')
  await expect(editor.locator('.slideshow')).toHaveCount(0, { timeout: 3000 })
  await expect(editor.locator('.modal')).toHaveCount(0)
  expect(await editor.locator('body').evaluate(() => window.slidesApi.isDirty())).toBe(false)
})

test('discarding a new take retains the MCP recording and clearing it from the ribbon retains the timing', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  const editor = page.frameLocator('#editor-frame')
  await expect(editor.locator('.stage-rel')).toBeVisible()
  await page.waitForFunction(() => window.__codexVisualHost?.polls > 0)
  const data = narrationWav(320, 780).toString('base64')
  await page.evaluate(
    (data) =>
      window.__codexVisualHost.enqueueCommand({
        commandId: 'set-audio',
        baseRevision: 0,
        operation: 'pptx.narration.set',
        arguments: { slides: [{ slideIndex: 0, data, advanceMs: 1100 }] },
      }),
    data,
  )
  const seen = () => editor.locator('body').evaluate(() => window.slidesApi.getNarration(0))
  await expect.poll(seen).toMatchObject({ recordings: [{ durationMs: 320 }], advanceMs: 1100 })
  await editor.getByRole('button', { name: '幻灯片放映', exact: true }).click()
  const record = editor.getByRole('button', { name: '录制', exact: true })
  await record.click()
  await editor.getByRole('button', { name: '从当前幻灯片开始录制', exact: true }).click()
  await expect(editor.locator('.ss-record-cur')).toHaveText(/^0:0[1-9]$/)
  await expect(editor.locator('audio[data-narration]')).toHaveCount(0)
  await editor.getByRole('button', { name: '结束放映', exact: true }).click()
  await editor.locator('.modal').getByRole('button', { name: '不保存', exact: true }).click()
  expect(await seen()).toMatchObject({ recordings: [{ durationMs: 320 }], advanceMs: 1100 })
  await record.click()
  await editor.getByRole('button', { name: '清除当前幻灯片中的旁白', exact: true }).click()
  await expect.poll(seen).toMatchObject({ recordings: [], advanceMs: 1100 })
  await editor.getByRole('button', { name: '撤销', exact: true }).click()
  await expect.poll(seen).toMatchObject({ recordings: [{ durationMs: 320 }], advanceMs: 1100 })
})

test('records two slides, keeps one undo step, plays the narration and reopens the saved presentation', async ({
  page,
}) => {
  await page.goto('/?format=pptx&width=1332&height=900')
  const editor = page.frameLocator('#editor-frame')
  await expect(editor.locator('.stage-rel')).toBeVisible()
  await page.waitForFunction(() => window.__codexVisualHost?.polls > 0)
  await page.evaluate(() =>
    window.__codexVisualHost.enqueueCommand({
      commandId: 'add-page',
      baseRevision: 0,
      operation: 'pptx.slide.add_blank',
      arguments: { afterSlideIndex: 0 },
    }),
  )
  await expect
    .poll(() =>
      page.evaluate(
        () => window.__codexVisualHost.acknowledgements.find((a) => a.commandId === 'add-page')?.ok,
      ),
    )
    .toBe(true)
  await editor.getByRole('button', { name: '幻灯片放映', exact: true }).click()
  const record = editor.getByRole('button', { name: '录制', exact: true })
  await expect(record).toBeEnabled({ timeout: 3000 })
  await record.click()
  await editor.getByRole('button', { name: '从头开始录制', exact: true }).click()
  const bar = editor.locator('.ss-record')
  await expect(bar.locator('.ss-record-dot.on')).toBeVisible()
  await expect(bar.locator('.ss-record-cur')).toHaveText(/^0:0[1-9]$/)
  await bar.getByRole('button', { name: '暂停', exact: true }).click()
  await expect(bar).toContainText('已暂停')
  await bar.getByRole('button', { name: '继续', exact: true }).click()
  await page.keyboard.press('ArrowRight')
  await expect(editor.locator('.ss-counter')).toHaveText('2 / 2')
  await expect(bar.locator('.ss-record-cur')).toHaveText('0:00')
  await expect(bar.locator('.ss-record-cur')).toHaveText(/^0:0[1-9]$/)
  await bar.getByRole('button', { name: '结束放映', exact: true }).click()
  await editor.locator('.modal').getByRole('button', { name: '保存', exact: true }).click()
  const metadata = () =>
    editor
      .locator('body')
      .evaluate(() => Promise.all([0, 1].map((i) => window.slidesApi.getNarration(i))))
  await expect.poll(metadata).toMatchObject(
    [0, 1].map((slideIndex) => ({
      slideIndex,
      recordings: [{ durationMs: expect.any(Number) }],
    })),
  )
  const durations = (await metadata()).map((m) => m!.recordings[0]!.durationMs!)
  expect(durations.every((ms) => ms > 300)).toBe(true)
  await editor.getByRole('button', { name: '撤销', exact: true }).click()
  await expect.poll(metadata).toMatchObject([{ recordings: [] }, { recordings: [] }])
  await editor.getByRole('button', { name: '恢复', exact: true }).click()
  await expect
    .poll(metadata)
    .toMatchObject(durations.map((durationMs) => ({ recordings: [{ durationMs }] })))
  const download = page.waitForEvent('download')
  await editor.getByRole('button', { name: /^保存/ }).click()
  const saved = await readFile((await (await download).path())!)
  const mimeType = 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
  await test.info().attach('two-slide-narration.pptx', { body: saved, contentType: mimeType })
  const zip = await JSZip.loadAsync(saved)
  const wavs = zip.file(/^ppt\/media\/.*\.wav$/i)
  expect(wavs).toHaveLength(2)
  for (const wav of wavs) {
    const pcm = await wav.async('nodebuffer')
    expect(pcm.readUInt32LE(24)).toBe(24000)
    expect(pcm.subarray(44).some((b) => b !== 0)).toBe(true)
  }
  await editor.getByRole('button', { name: '文件', exact: true }).click()
  await editor.getByRole('button', { name: /打开/ }).click()
  await editor
    .locator('input[type=file][accept=".pptx"]')
    .setInputFiles({ name: 'recorded.pptx', mimeType, buffer: saved })
  await expect(editor.locator('.status-bar')).toContainText('recorded.pptx')
  await expect
    .poll(metadata)
    .toMatchObject(durations.map((durationMs) => ({ recordings: [{ durationMs }] })))
  await page.keyboard.press('F5')
  await expect(editor.locator('audio[data-narration]')).toBeAttached()
  await expect
    .poll(() =>
      editor
        .locator('audio[data-narration]')
        .first()
        .evaluate((a: HTMLAudioElement) => a.currentTime),
    )
    .toBeGreaterThan(0)
  await expect(editor.locator('.ss-counter')).toHaveText('2 / 2')
  await expect(editor.locator('.ss-end')).toBeVisible()
  await page.keyboard.press('Escape')
  expect(await page.evaluate(() => window.__codexVisualHost.editorLoads)).toBe(1)
})
