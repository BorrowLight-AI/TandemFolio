import { expect, test } from '@playwright/test'
import { readFile } from 'node:fs/promises'
import { parseDocx } from '../../packages/docx-engine/src/index'
import { buildDocx } from '../../packages/docx-engine/tests/helpers/build-docx'

type PickerWindow = Window & {
  pickerSnapshot(): Promise<{ writes: string[]; files: string[] }>
}

test('DOCX review keeps the original save handle when two folders contain identically named files', async ({
  page,
}) => {
  const document = (text: string) =>
    buildDocx({ bodyXml: `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>` })
  const source = Buffer.from(await document('Original draft')).toString('base64')
  const other = Buffer.from(await document('Revised draft')).toString('base64')

  await page.goto('/?format=docx&width=1280&height=900')
  const editor = page.frameLocator('#editor-frame')
  const root = editor.locator('html')
  await expect(root).toHaveAttribute('data-live-editor-connection', 'connected', {
    timeout: 30_000,
  })
  await root.evaluate(
    (_, inputs) => {
      const name = 'Report.docx'
      const metadata = {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        lastModified: 1700000000000,
      }
      const files = inputs.map(
        (base64) =>
          new File([Uint8Array.from(atob(base64), (c) => c.charCodeAt(0))], name, metadata),
      )
      const writes: string[] = []
      const handles = ['folder-a', 'folder-b'].map((folder, index) => ({
        kind: 'file',
        name,
        getFile: async () => files[index]!,
        createWritable: async () => {
          let pending: File
          return {
            write: async (data: ArrayBuffer) => {
              pending = new File([data], name, metadata)
            },
            close: async () => {
              files[index] = pending
              writes.push(folder)
            },
          }
        },
      }))
      let next = 0
      Object.defineProperty(window, 'showOpenFilePicker', {
        configurable: true,
        value: async () => {
          if (next >= handles.length) throw new Error('Unexpected third open picker')
          return [handles[next++]]
        },
      })
      ;(window as PickerWindow).pickerSnapshot = async () => ({
        writes: [...writes],
        files: await Promise.all(
          files.map(async (file) =>
            btoa(String.fromCharCode(...new Uint8Array(await file.arrayBuffer()))),
          ),
        ),
      })
    },
    [source, other],
  )
  const snapshot = () => root.evaluate(() => (window as PickerWindow).pickerSnapshot())
  const canvas = editor.locator('.editor-scroll .doc-page.ProseMirror').first()

  await editor.getByRole('button', { name: '文件', exact: true }).click()
  await editor.getByRole('button', { name: /^打开/ }).click()
  await expect(canvas).toContainText('Original draft')
  await editor.getByRole('button', { name: '审阅', exact: true }).click()
  const download = page.waitForEvent('download')
  await editor.getByRole('button', { name: '导出比较修订稿', exact: true }).click()
  const copy = await download
  expect(copy.suggestedFilename()).toBe('Report-redline.docx')
  const redline = await parseDocx(await readFile((await copy.path())!))
  const runs = redline.blocks.flatMap((block) => block.runs ?? [])
  expect(
    runs
      .filter((r) => r.del)
      .map((r) => r.text)
      .join('')
      .trim(),
  ).toBe('Original')
  expect(
    runs
      .filter((r) => r.ins)
      .map((r) => r.text)
      .join('')
      .trim(),
  ).toBe('Revised')
  expect(await snapshot()).toEqual({ writes: [], files: [source, other] })

  await canvas.getByText('Original draft', { exact: true }).click()
  await page.keyboard.press('End')
  await page.keyboard.insertText(' signed')
  await expect(canvas).toContainText('Original draft signed')
  await editor.getByRole('button', { name: /^保存/ }).click()
  await expect.poll(async () => (await snapshot()).writes).toEqual(['folder-a'])
  const saved = await snapshot()
  expect(saved.files[1]).toBe(other)
  const reopened = await parseDocx(Buffer.from(saved.files[0]!, 'base64'))
  expect(
    reopened.blocks
      .flatMap((block) => block.runs ?? [])
      .map((run) => run.text)
      .join(''),
  ).toBe('Original draft signed')
})
