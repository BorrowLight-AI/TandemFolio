// Modified by TandemFolio contributors. See docs/migration/provenance.md.
import { expect, test, type Page } from '@playwright/test'
import { readFile } from 'node:fs/promises'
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
