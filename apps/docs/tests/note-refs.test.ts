/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import { describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { buildBlankDocx, parseDocx, saveDocx, type Run } from '@genoffice/docx-engine'
import JSZip from 'jszip'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  blocksToPmDoc,
  pmDocToSavePlan,
  inlineToRuns,
  runsToInline,
  type PmNode,
} from '../src/renderer/editor/convert'

function createEditor(content: PmNode[]): Editor {
  return new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: { type: 'doc', content },
  })
}

describe('footnote / endnote reference conversion', () => {
  it('maps Run.noteRef to a docNoteRef atom and back', () => {
    const runs: Run[] = [
      { text: 'body' },
      { text: '2', noteRef: { kind: 'footnote', id: '3' } },
      { text: 'continued' },
    ]
    const inline = runsToInline(runs)
    expect(inline).toEqual([
      { type: 'text', text: 'body' },
      { type: 'docNoteRef', attrs: { kind: 'footnote', id: '3', num: 2 } },
      { type: 'text', text: 'continued' },
    ])
    expect(inlineToRuns(inline)).toEqual(runs)
  })

  it('preserves an editable repeated note and its exact bookmark range after a Word save', async () => {
    const blank = await parseDocx(await buildBlankDocx())
    const bytes = await saveDocx(
      blank,
      [
        {
          kind: 'generated',
          block: {
            type: 'paragraph',
            runs: [
              { text: 'Claim ' },
              {
                text: '1',
                noteRef: { kind: 'footnote', id: '1', bookmark: { id: '9', name: '_RefNote' } },
              },
              { text: ' repeated ' },
              { text: '1', instrField: 'NOTEREF _RefNote \\h', vertAlign: 'superscript' },
            ],
          },
        },
      ],
      { footnotes: [{ id: '1', text: 'Evidence' }] },
    )
    const parsed = await parseDocx(bytes)
    expect(parsed.blocks[0]?.type).toBe('paragraph')
    const editor = createEditor(blocksToPmDoc(parsed.blocks).content!)
    try {
      expect(editor.commands.insertContentAt(1, 'Revised ')).toBe(true)
      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
      const saved = await saveDocx(parsed, plan.saveBlocks)
      const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string')
      expect(xml).toMatch(
        /<w:bookmarkStart w:id="(\d+)" w:name="_RefNote"\/><w:r>[^]*?<w:footnoteReference w:id="1"\/><\/w:r><w:bookmarkEnd w:id="\1"\/>/,
      )
      expect(xml.match(/w:name="_RefNote"/g)).toHaveLength(1)
      const reopened = await parseDocx(saved)
      expect(reopened.blocks[0]?.runs?.find((run) => run.instrField)).toMatchObject({
        text: '1',
        instrField: 'NOTEREF _RefNote \\h',
        vertAlign: 'superscript',
      })
      expect(reopened.footnotes[0]?.text).toBe('Evidence')
    } finally {
      editor.destroy()
    }
  })

  it('maps Run.xeTerm to a trailing docXeMark atom and back', () => {
    const runs: Run[] = [{ text: 'artificial intelligence', xeTerm: 'artificial intelligence' }]
    const inline = runsToInline(runs)
    expect(inline).toEqual([
      { type: 'text', text: 'artificial intelligence' },
      { type: 'docXeMark', attrs: { term: 'artificial intelligence' } },
    ])
    // splits back into a plain text run + an empty XE-carrier run
    expect(inlineToRuns(inline)).toEqual([
      { text: 'artificial intelligence' },
      { text: '', xeTerm: 'artificial intelligence' },
    ])
  })

  it('renders both atoms in the editor schema without dropping them', () => {
    const editor = createEditor([
      {
        type: 'docParagraph',
        attrs: { docxIndex: 0 },
        content: [
          { type: 'text', text: 'a' },
          { type: 'docNoteRef', attrs: { kind: 'endnote', id: '5', num: 1 } },
          { type: 'docXeMark', attrs: { term: 'glossary term' } },
        ],
      },
    ])
    const para = (editor.getJSON() as PmNode).content![0]
    const types = (para.content ?? []).map((n) => n.type)
    expect(types).toEqual(['text', 'docNoteRef', 'docXeMark'])
    const html = editor.getHTML()
    expect(html).toContain('data-note-ref="5"')
    expect(html).toContain('data-xe-term="glossary term"')
    editor.destroy()
  })
})
