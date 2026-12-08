// Modified by TandemFolio contributors for the mounted revision review path.
import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import { expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { acceptAllRevisions, rejectAllRevisions } from '../src/renderer/editor/revisions'

const revision = '<w:del w:id="2" w:author="Reviewer">'
const begin = '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
const instruction =
  '<w:r><w:delInstrText xml:space="preserve"> REF Chapter1 </w:delInstrText></w:r>'
const value =
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:delText>Chapter one</w:delText></w:r>'
const end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'

it.each(['accept', 'reject'] as const)(
  '%s resolves a whole deleted REF field through the mounted revision commands',
  async (choice) => {
    const source = await buildDocx({
      bodyXml:
        '<w:p><w:r><w:t>See: </w:t></w:r>' +
        revision +
        begin +
        instruction +
        value +
        end +
        '</w:del></w:p>',
    })
    const parsed = await parseDocx(source)
    expect(parsed.blocks[0].runs?.find((run) => run.refField === 'Chapter1')).toMatchObject({
      text: 'Chapter one',
      del: { author: 'Reviewer' },
    })
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    try {
      editor.commands.insertContentAt(2, '!')
      const trackedPlan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
      const tracked = await parseDocx(await saveDocx(parsed, trackedPlan.saveBlocks))
      expect(tracked.internal.documentXml).toContain('<w:delInstrText')
      if (choice === 'accept') acceptAllRevisions(editor)
      else rejectAllRevisions(editor)
      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
      const reopened = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
      expect(reopened.internal.documentXml).not.toContain('w:delInstrText')
      expect(reopened.blocks[0]?.runs?.some((run) => run.refField === 'Chapter1')).toBe(
        choice === 'reject',
      )
    } finally {
      editor.destroy()
    }
  },
)

it('preserves a partially deleted field byte-for-byte', async () => {
  const xml = '<w:p>' + revision + begin + instruction + '</w:del>' + value + end + '</w:p>'
  const parsed = await parseDocx(await buildDocx({ bodyXml: xml }))
  expect(parsed.blocks[0].runs).toBeUndefined()
  expect(parsed.blocks[0].originalXml).toBe(xml)
})
