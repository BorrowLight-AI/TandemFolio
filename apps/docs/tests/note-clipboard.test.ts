import { afterEach, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import JSZip from 'jszip'
import { exportDocxBytes } from '../../markdown/src/renderer/export/docxExport'
import { blocksToPmDoc, pmDocToSavePlan } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'

const editors: Editor[] = []
afterEach(() => {
  for (const editor of editors.splice(0)) editor.destroy()
})

async function openDocument() {
  const ref = { type: 'footnoteReference', attrs: { label: 'src' } }
  const text = (text: string) => ({ type: 'text', text })
  const source = await exportDocxBytes(
    {
      type: 'doc',
      content: [
        {
          type: 'paragraph',
          content: [text('First'), ref, text(' repeated '), ref, text(' after')],
        },
        {
          type: 'footnoteDefinition',
          attrs: { label: 'src' },
          content: [{ type: 'paragraph', content: [text('Evidence')] }],
        },
      ],
    },
    async () => null,
  )
  const parsed = await parseDocx(source)
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks),
  })
  editors.push(editor)
  return { editor, parsed, source }
}

function positions(editor: Editor) {
  const result: number[] = []
  editor.state.doc.descendants((node, pos) => {
    if (node.type.name === 'docNoteRef') result.push(pos)
  })
  return result
}
function copy(editor: Editor) {
  editor.commands.setNodeSelection(positions(editor)[0]!)
  return editor.view.serializeForClipboard(editor.state.selection.content()).dom.innerHTML
}
function paste(editor: Editor, html: string) {
  editor.commands.setTextSelection(2)
  editor.view.pasteHTML(html, new Event('paste') as ClipboardEvent)
}

it('moves a repeated Markdown footnote within Word and preserves its native bookmark, field and note body on reopen', async () => {
  const { editor, parsed, source } = await openDocument()
  const original = source.slice()
  const html = copy(editor)
  editor.commands.deleteSelection()
  paste(editor, html)
  expect(positions(editor)).toEqual([2])
  const saved = await saveDocx(parsed, pmDocToSavePlan(editor.getJSON(), parsed.blocks).saveBlocks)
  const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string')
  expect(xml.match(/<w:footnoteReference\b/g)).toHaveLength(1)
  expect(xml).toMatch(
    /<w:bookmarkStart w:id="(\d+)" w:name="_RefTFNote1"\/><w:r>[^]*?<w:footnoteReference w:id="1"\/><\/w:r><w:bookmarkEnd w:id="\1"\/>/,
  )
  expect(xml).toContain('NOTEREF _RefTFNote1')
  expect((await parseDocx(saved)).footnotes[0]?.text).toBe('Evidence')
  expect(source).toEqual(original)
})

it('pastes a readable number for a copy or a second paste, and trusts only the original note attrs', async () => {
  const { editor } = await openDocument()
  const html = copy(editor)
  expect(editor.view.serializeForClipboard(editor.state.selection.content()).text).toBe('1')
  // A new real copy replaces the local clipboard registry.
  const current = copy(editor)
  paste(editor, current)
  expect(positions(editor)).toHaveLength(1)
  expect(editor.state.doc.textContent).toContain('F1irst')
  editor.commands.setNodeSelection(positions(editor)[0]!)
  editor.commands.deleteSelection()
  paste(editor, html) // stale clipboard
  expect(positions(editor)).toEqual([])
  const forged = current.replace('<sup', '<sup id="999" kind="endnote" managed="true"')
  paste(editor, forged + forged)
  expect(positions(editor)).toHaveLength(1)
  const restored = editor.state.doc.nodeAt(positions(editor)[0]!)!
  expect(restored.attrs).toMatchObject({
    kind: 'footnote',
    id: '1',
    managed: false,
    bookmark: { name: '_RefTFNote1' },
  })
  paste(editor, current)
  expect(positions(editor)).toHaveLength(1)
})

it('leaves a readable number when another document receives a cut note with a matching native ID', async () => {
  const source = await openDocument()
  const target = await openDocument()
  const html = copy(source.editor)
  source.editor.commands.deleteSelection()
  target.editor.commands.setNodeSelection(positions(target.editor)[0]!)
  target.editor.commands.deleteSelection()
  paste(target.editor, html)
  expect(positions(target.editor)).toEqual([])
  expect(target.editor.state.doc.textContent).toContain('F1irst')
})

it('keeps a newly occupied bookmark name when the original note is absent', async () => {
  const { editor } = await openDocument()
  const html = copy(editor)
  editor.commands.deleteSelection()
  editor.view.dispatch(editor.state.tr.setNodeAttribute(0, 'hiddenBookmarks', ['_RefTFNote1']))
  paste(editor, html)
  expect(positions(editor)).toEqual([])
  expect(editor.state.doc.textContent).toContain('F1irst')
})
