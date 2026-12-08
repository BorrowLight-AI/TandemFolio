import { expect, test } from '@playwright/test'
import { buildBlankDocx, parseDocx, saveDocx } from '../../packages/docx-engine/src/index'
type ClipboardTestWindow = Window & { savedNotes?: string }

test('Word moves a repeated native footnote through the browser clipboard and isolates the next document', async ({
  page,
}) => {
  const blank = await parseDocx(await buildBlankDocx())
  const source = await saveDocx(
    blank,
    [
      {
        kind: 'generated',
        block: {
          type: 'paragraph',
          runs: [
            { text: 'First' },
            {
              text: '1',
              noteRef: { kind: 'footnote', id: '1', bookmark: { id: '9', name: '_RefTFNote1' } },
            },
            { text: ' repeated ' },
            { text: '1', instrField: 'NOTEREF _RefTFNote1 \\h', vertAlign: 'superscript' },
            { text: ' after' },
          ],
        },
      },
    ],
    { footnotes: [{ id: '1', text: 'Evidence' }] },
  )
  const foreign = await saveDocx(blank, [
    { kind: 'generated', block: { type: 'paragraph', runs: [{ text: 'Foreign' }] } },
  ])

  await page.goto('/?format=docx&width=1280&height=900')
  const frame = page.frameLocator('#editor-frame')
  const root = frame.locator('html')
  await expect(root).toHaveAttribute('data-live-editor-connection', 'connected', {
    timeout: 30_000,
  })
  await root.evaluate(
    (_, files) => {
      let index = 0
      Object.defineProperty(window, 'showOpenFilePicker', {
        configurable: true,
        value: async () => [
          {
            kind: 'file',
            name: 'notes.docx',
            createWritable: async () => ({
              write: async (data: ArrayBuffer) => {
                ;(window as ClipboardTestWindow).savedNotes = btoa(
                  String.fromCharCode(...new Uint8Array(data)),
                )
              },
              close: async () => {},
            }),
            getFile: async () =>
              new File(
                [Uint8Array.from(atob(files[index++]!), (c) => c.charCodeAt(0))],
                'notes.docx',
              ),
          },
        ],
      })
    },
    [source, foreign].map((bytes) => Buffer.from(bytes).toString('base64')),
  )

  const open = async () => {
    await frame.getByRole('button', { name: '文件', exact: true }).click()
    await frame.getByRole('button', { name: /^打开/ }).click()
  }
  const canvas = frame.locator('.editor-scroll .doc-page.ProseMirror').first()
  const anchor = canvas.locator('sup[data-note-ref]')
  await open()
  await expect(anchor).toHaveCount(1)
  await anchor.click()
  await expect(anchor).toHaveClass(/ProseMirror-selectednode/)
  const clipboard = (operation: 'cut' | 'copy') =>
    canvas.evaluate((node, type) => {
      const data = new DataTransfer()
      node.dispatchEvent(
        new ClipboardEvent(type, { clipboardData: data, bubbles: true, cancelable: true }),
      )
      return data.getData('text/html')
    }, operation)
  let cut = await clipboard('cut')
  expect(cut).toContain('data-note-token')
  await expect(anchor).toHaveCount(0)
  const paste = async () => {
    await canvas.press('Home')
    await canvas.evaluate((node, html) => {
      const data = new DataTransfer()
      data.setData('text/html', html)
      node.dispatchEvent(
        new ClipboardEvent('paste', { clipboardData: data, bubbles: true, cancelable: true }),
      )
    }, cut)
  }
  await paste()
  await expect(anchor).toHaveCount(1)
  await expect(canvas.locator('p').first()).toHaveText(/^1First/)
  await frame.getByRole('button', { name: /^保存/ }).click()
  const savedBytes = () => root.evaluate(() => (window as ClipboardTestWindow).savedNotes)
  await expect.poll(savedBytes).toBeTruthy()
  const saved = await parseDocx(Buffer.from((await savedBytes())!, 'base64'))
  const xml = saved.internal.documentXml
  expect(xml.match(/<w:footnoteReference\b/g)).toHaveLength(1)
  expect(xml).toMatch(
    /<w:bookmarkStart w:id="(\d+)" w:name="_RefTFNote1"\/><w:r>[^]*?<w:footnoteReference w:id="1"\/><\/w:r><w:bookmarkEnd w:id="\1"\/>/,
  )
  expect(xml).toContain('NOTEREF _RefTFNote1')
  expect(saved.footnotes[0]?.text).toBe('Evidence')

  await anchor.click()
  cut = await clipboard('copy')
  expect(cut).toContain('data-note-token')
  await open()
  await expect(canvas).toContainText('Foreign')
  await canvas.click()
  await paste()
  await expect(anchor).toHaveCount(0)
  await expect(canvas).toHaveText(/^(?:1Foreign|Foreign1)$/)
})
