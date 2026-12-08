// Modified by TandemFolio contributors for the mounted comparison and review route.
import { Editor } from '@tiptap/core'
import { compareDocuments, parseDocx, saveDocx } from '@genoffice/docx-engine'
import { expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { collectRevisions } from '../src/renderer/editor/revisions'
import { executeDocxOperation } from '../src/renderer/operations/registry'

const version = async (lines: string[]) => parseDocx(await buildDocx({
  bodyXml: lines.map(text => '<w:p><w:r><w:t>' + text + '</w:t></w:r></w:p>').join(''),
}))

it('reviews both ends of a moved paragraph with one decision and restores them with native Undo', async () => {
  const before = ['Intro', 'Terms and conditions', 'Stable A', 'Stable B', 'Closing']
  const after = ['Intro', 'Stable A', 'Stable B', 'Terms and conditions', 'Closing']
  const [a, b] = await Promise.all([version(before), version(after)])
  const compared = await compareDocuments(a, b, { author: 'Lin' })
  const doc = await parseDocx(compared.bytes)
  const xml = doc.internal.documentXml
  const names = [...xml.matchAll(/<w:move(?:From|To)RangeStart\b[^>]*\bw:name="([^"]+)"/g)].map(m => m[1])
  expect(names).toHaveLength(2)
  expect(names[0]).toBe(names[1])
  expect(xml).toMatch(/<w:moveFrom\b[^>]*><w:r><w:t[^>]*>Terms and conditions<\/w:t>/)
  expect(compared.summary.moves).toBe(1)
  const editor = new Editor({ extensions: editorExtensions, content: blocksToPmDoc(doc.blocks) as never })
  try {
    for (const [decision, expected] of [['accept', after], ['reject', before]] as const) {
      const previous = collectRevisions(editor.state.doc)
      const ack = await executeDocxOperation(editor, {
        operation: 'docx.revision.apply_decision', arguments: { decision, scope: 'current' },
      }, { loadStaged: () => {}, save: async () => ({ fileName: 'marked.docx' }) })
      expect(ack, JSON.stringify({ previous, remaining: collectRevisions(editor.state.doc) })).toMatchObject({ ok: true, output: { remaining: 0 } })
      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, doc.blocks)
      const saved = await parseDocx(await saveDocx(doc, plan.saveBlocks))
      expect(saved.blocks.filter(b => !b.hidden).map(b => b.runs!.map(r => r.text).join(''))).toEqual(expected)
      expect(saved.internal.documentXml).not.toMatch(/<w:(?:moveFrom|moveTo|ins|del)\b/)
      expect(editor.commands.undo()).toBe(true)
    }
  } finally { editor.destroy() }
})
