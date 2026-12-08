import { Editor } from '@tiptap/core'
import { expect, it } from 'vitest'
import {
  buildBlankDocx,
  compareDocuments,
  parseDocx,
  readSections,
  saveDocx,
} from '@genoffice/docx-engine'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { executeDocxOperation } from '../src/renderer/operations/registry'
import { reviewedHeaderFooterParts } from '../src/renderer/doc-state'

it('removes the reviewed header line on screen and restores it through native Undo', async () => {
  const blank = await parseDocx(await buildBlankDocx())
  const version = async (lines: string[]) =>
    parseDocx(
      await saveDocx(
        blank,
        [{ kind: 'generated', block: { type: 'paragraph', runs: [{ text: 'Body' }] } }],
        { header: { text: lines.join('\n'), paras: lines.map((text) => ({ runs: [{ text }] })) } },
      ),
    )
  const doc = await parseDocx(
    (await compareDocuments(await version(['Report']), await version(['Report', 'Draft']))).bytes,
  )
  const editor = new Editor({
    extensions: editorExtensions,
    content: blocksToPmDoc(doc.blocks, readSections(doc), doc.hfParts) as never,
  })
  const shown = () =>
    Object.values(
      reviewedHeaderFooterParts(doc.hfParts, editor.state.doc.attrs.headerFooterReview),
    )[0]!.paras.map((p) => p.runs.map((r) => r.text).join(''))
  try {
    expect(shown()).toEqual(['Report', 'Draft'])
    expect(
      await executeDocxOperation(
        editor,
        {
          operation: 'docx.revision.apply_decision',
          arguments: { decision: 'reject', scope: 'all' },
        },
        { loadStaged: () => {}, save: async () => ({ fileName: 'report.docx' }) },
      ),
    ).toMatchObject({ ok: true, output: { matched: 1 } })
    expect(shown()).toEqual(['Report'])
    expect(editor.commands.undo()).toBe(true)
    expect(shown()).toEqual(['Report', 'Draft'])
  } finally {
    editor.destroy()
  }
})

it('reviews a header-only redline through native history and reopens the chosen wording', async () => {
  const blank = await parseDocx(await buildBlankDocx())
  const version = async (text: string) =>
    parseDocx(
      await saveDocx(
        blank,
        [{ kind: 'generated', block: { type: 'paragraph', runs: [{ text: 'Report' }] } }],
        { header: { text } },
      ),
    )
  const redline = await parseDocx(
    (await compareDocuments(await version('Draft report'), await version('Final report'))).bytes,
  )
  const editor = new Editor({
    extensions: editorExtensions,
    content: blocksToPmDoc(redline.blocks, readSections(redline), redline.hfParts) as never,
  })
  const reopened = async () => {
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, redline.blocks)
    return parseDocx(
      await saveDocx(redline, plan.saveBlocks, { headerFooterReview: plan.headerFooterReview }),
    )
  }
  try {
    for (const decision of ['accept', 'reject']) {
      expect(
        await executeDocxOperation(
          editor,
          {
            operation: 'docx.revision.apply_decision',
            arguments: { decision, scope: 'all' },
          },
          { loadStaged: () => {}, save: async () => ({ fileName: 'report.docx' }) },
        ),
      ).toMatchObject({ ok: true, output: { matched: 2, remaining: 0 } })
      const text = decision === 'accept' ? 'Final report' : 'Draft report'
      expect((await reopened()).headerText).toBe(text)
      expect(editor.commands.undo()).toBe(true)
      expect((await reopened()).headerParas![0]!.runs.some((r) => r.del)).toBe(true)
      expect(editor.commands.redo()).toBe(true)
      expect((await reopened()).headerText).toBe(text)
      expect(editor.commands.undo()).toBe(true)
    }
  } finally {
    editor.destroy()
  }
})
