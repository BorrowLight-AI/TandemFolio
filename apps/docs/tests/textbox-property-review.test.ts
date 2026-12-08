// Modified by TandemFolio contributors for mounted review of native textbox paragraph formatting.
import { Editor } from '@tiptap/core'
import { buildTextboxParagraphXml, parseDocx, saveDocx } from '@genoffice/docx-engine'
import { expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { packageXmlProblems } from '../../../packages/docx-engine/tests/helpers/strict-xml'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { collectRevisions } from '../src/renderer/editor/revisions'
import { executeDocxOperation } from '../src/renderer/operations/registry'

const currentProps = '<w:keepNext/><w:jc w:val="right"/>'
const oldProps = '<w:pPr><w:widowControl/><w:jc w:val="center"/></w:pPr>'
const record = (old: string) => `<w:pPrChange w:id="23" w:author="Writer">${old}</w:pPrChange>`
const content =
  '<w:bookmarkStart w:id="14" w:name="BoxMark"/><w:r><w:t>Caption</w:t></w:r><w:bookmarkEnd w:id="14"/>'
async function open(old: string, body = content) {
  const box = buildTextboxParagraphXml().replace(
    /<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g,
    `<w:txbxContent><w:p w:rsidR="00112233"><w:pPr>${currentProps}${record(old)}</w:pPr>${body}</w:p></w:txbxContent>`,
  )
  const parsed = await parseDocx(await buildDocx({ bodyXml: box }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  const save = async () => {
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const bytes = await saveDocx(parsed, plan.saveBlocks)
    expect(await packageXmlProblems(bytes)).toEqual([])
    return parseDocx(bytes)
  }
  return { editor, save }
}
const services = { loadStaged: () => {}, save: async () => ({ fileName: 'test.docx' }) }
it.each([
  ['accept', oldProps],
  ['reject', oldProps],
  ['reject', '<w:pPr/>'],
] as const)(
  'resolves %s with old %s, saves the other native markup, and undoes',
  async (decision, old) => {
    const { editor, save } = await open(old)
    try {
      expect(collectRevisions(editor.state.doc)).toMatchObject([
        { kind: 'pPrChange', author: 'Writer' },
      ])
      const result = await executeDocxOperation(
        editor,
        { operation: 'docx.revision.apply_decision', arguments: { decision, scope: 'all' } },
        services,
      )
      expect(result).toMatchObject({ ok: true, output: { matched: 1, remaining: 0 } })
      const out = await save()
      expect(out.internal.documentXml).toContain(
        decision === 'accept' ? `<w:pPr>${currentProps}</w:pPr>` : old,
      )
      expect(out.internal.documentXml).toContain(content)
      expect(out.internal.documentXml).toContain('w:rsidR="00112233"')
      expect(out.internal.documentXml).not.toContain('<w:pPrChange')
      expect(editor.commands.undo()).toBe(true)
      expect(collectRevisions(editor.state.doc)).toHaveLength(1)
      expect((await save()).internal.documentXml).toContain(record(old))
    } finally {
      editor.destroy()
    }
  },
)

it('keeps a pending textbox property change across a text edit and keeps its rejection across another edit', async () => {
  const { editor, save } = await open(oldProps)
  const edit = async (text: string, align: string) => {
    const answer = await executeDocxOperation(
      editor,
      {
        operation: 'docx.textbox.set_content',
        arguments: {
          objectBlockIndex: 0,
          textboxIndex: 0,
          heightPx: null,
          paragraphs: [{ runs: [{ text }], align }],
        },
      },
      services,
    )
    expect(answer).toMatchObject({ ok: true })
  }
  try {
    await edit('Second caption', 'left')
    expect(collectRevisions(editor.state.doc)).toHaveLength(1)
    const pending = await save()
    expect(pending.internal.documentXml).toContain(record(oldProps))
    expect(pending.internal.documentXml.indexOf('<w:jc w:val="left"/>')).toBeLessThan(
      pending.internal.documentXml.indexOf('<w:pPrChange'),
    )
    await executeDocxOperation(
      editor,
      {
        operation: 'docx.revision.apply_decision',
        arguments: { decision: 'reject', scope: 'all' },
      },
      services,
    )
    await edit('Final caption', 'center')
    const reviewed = await save()
    expect(reviewed.internal.documentXml).toContain(oldProps)
    expect(reviewed.internal.documentXml).toContain('Final caption')
    expect(reviewed.internal.documentXml).not.toContain('<w:pPrChange')
  } finally {
    editor.destroy()
  }
})

it('updates the displayed textbox and saved XML after rejecting one protected insertion', async () => {
  const insertion = '<w:ins w:id="27" w:author="Other"><w:r><w:t>Draft</w:t></w:r></w:ins>'
  const {editor,save} = await open(oldProps,content+insertion)
  try {
    const at = collectRevisions(editor.state.doc).findIndex(r => r.author === 'Other')
    expect(at).toBeGreaterThanOrEqual(0)
    await executeDocxOperation(editor,{operation:'docx.revision.apply_decision',arguments:{scope:'index',index:at,decision:'reject'}},services)
    expect(editor.state.doc.firstChild!.attrs.textboxes[0].paras[0].runs.map((r:{text:string}) => r.text).join('')).toBe('Caption')
    const out = await save()
    expect(out.internal.documentXml).not.toContain('Draft')
    expect(out.internal.documentXml).toContain('BoxMark')
    expect(out.internal.documentXml).toContain(record(oldProps))
    expect(editor.commands.undo()).toBe(true)
    expect((await save()).internal.documentXml).toContain(insertion)
  } finally {editor.destroy()}
})
