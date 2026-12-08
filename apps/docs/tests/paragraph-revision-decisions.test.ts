import { Editor } from '@tiptap/core'
import { compareDocuments, parseDocx, saveDocx } from '@genoffice/docx-engine'
import { afterEach, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { executeDocxOperation } from '../src/renderer/operations/registry'
import { collectRevisions } from '../src/renderer/editor/revisions'

let editor: Editor
afterEach(() => editor?.destroy())

const services = {
  allocateListNumId: () => '42',
  loadStaged: async () => undefined,
  save: async () => ({ fileName: 'review.docx' }),
}

const paragraph = (text: string) => '<w:p><w:r><w:t>' + text + '</w:t></w:r></w:p>'
async function openBody(lines: string[]) {
  return parseDocx(await buildDocx({ bodyXml: lines.map(paragraph).join('') }))
}

it.each(['accept', 'reject'] as const)(
  'reopens the %s result of whole-paragraph comparison edits without pending changes',
  async (decision) => {
    const before = ['Deleted', 'Anchor', 'Before end', 'End']
    const after = ['Anchor', 'Before end', 'End', 'Added']
    const comparison = await compareDocuments(await openBody(before), await openBody(after), {
      author: 'Reviewer',
    })
    const reopened = await parseDocx(comparison.bytes)
    editor = new Editor({
      extensions: editorExtensions,
      content: blocksToPmDoc(reopened.blocks) as never,
    })
    const result = await executeDocxOperation(
      editor,
      {
        operation: 'docx.revision.apply_decision',
        arguments: { decision, scope: 'all' },
      },
      services,
    )
    expect(result).toMatchObject({ ok: true, output: { remaining: 0, changed: true } })
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, reopened.blocks)
    const saved = await parseDocx(await saveDocx(reopened, plan.saveBlocks))
    expect(
      saved.blocks
        .filter((block) => !block.hidden)
        .map((block) => block.runs?.map((run) => run.text).join('') ?? ''),
    ).toEqual(decision === 'accept' ? after : before)
    expect(saved.internal.documentXml).not.toMatch(/<w:(?:ins|del)\b/)
    expect(editor.commands.undo()).toBe(true)
    expect(collectRevisions(editor.state.doc).length).toBeGreaterThan(0)
  },
)

it.each([
  ['ins', 'accept', ['A', 'B']],
  ['del', 'reject', ['A', 'B']],
  ['ins', 'reject', ['AB']],
  ['del', 'accept', ['AB']],
] as const)(
  'resolves just a %s paragraph boundary on %s without deleting unmarked runs',
  async (kind, decision, lines) => {
    const marked =
      '<w:p><w:pPr><w:keepNext/><w:rPr><w:b/><w:' +
      kind +
      ' w:id="9" w:author="Ana"/></w:rPr></w:pPr><w:r><w:t>A</w:t></w:r></w:p>'
    const opened = await parseDocx(await buildDocx({ bodyXml: marked + paragraph('B') }))
    editor = new Editor({
      extensions: editorExtensions,
      content: blocksToPmDoc(opened.blocks) as never,
    })
    expect(
      await executeDocxOperation(
        editor,
        {
          operation: 'docx.revision.apply_decision',
          arguments: { scope: 'current', decision },
        },
        services,
      ),
    ).toMatchObject({ ok: true, output: { remaining: 0, matched: 1 } })
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, opened.blocks)
    const saved = await parseDocx(await saveDocx(opened, plan.saveBlocks))
    expect(
      saved.blocks
        .filter((block) => !block.hidden)
        .map((block) => block.runs?.map((run) => run.text).join('')),
    ).toEqual(lines)
    expect(saved.internal.documentXml).toContain('<w:keepNext/>')
    expect(saved.internal.documentXml).toContain('<w:b/>')
    expect(saved.internal.documentXml).not.toMatch(/<w:(?:ins|del)\b/)
  },
)

it('keeps the next pending boundary when rejecting only the current inserted boundary', async () => {
  const marked = (text: string, author: string, id: number) =>
    '<w:p><w:pPr><w:rPr><w:ins w:id="' +
    id +
    '" w:author="' +
    author +
    '"/></w:rPr></w:pPr><w:r><w:t>' +
    text +
    '</w:t></w:r></w:p>'
  const opened = await parseDocx(
    await buildDocx({ bodyXml: marked('A', 'One', 1) + marked('B', 'Two', 2) + paragraph('C') }),
  )
  editor = new Editor({
    extensions: editorExtensions,
    content: blocksToPmDoc(opened.blocks) as never,
  })
  expect(
    await executeDocxOperation(
      editor,
      {
        operation: 'docx.revision.apply_decision',
        arguments: { scope: 'current', decision: 'reject' },
      },
      services,
    ),
  ).toMatchObject({ ok: true, output: { remaining: 1, matched: 1 } })
  const plan = pmDocToSavePlan(editor.getJSON() as PmNode, opened.blocks)
  const saved = await parseDocx(await saveDocx(opened, plan.saveBlocks))
  expect(saved.blocks[0].paraMarkIns).toEqual({ author: 'Two', id: '2' })
})
