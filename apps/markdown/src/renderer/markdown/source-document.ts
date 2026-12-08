/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import { Extension, type Editor } from '@tiptap/core'
import { closeHistory, redoDepth, undoDepth } from '@tiptap/pm/history'
import { EditorState, Selection } from '@tiptap/pm/state'
import type { Node as DocumentNode } from '@tiptap/pm/model'
import { buildSourceMap, spliceMarkdown, type SourceMap } from './sourceSplice'
import { parseDocText, serializeDocText, stripLegacyFencedDivs, type DocEnvelope } from './docText'

/** Both the spelling and the parsed content travel through the native history transaction. */
export const MarkdownSource = Extension.create({
  name: 'markdownFileSource',
  onTransaction({ editor, transaction }) {
    if (!transaction.getMeta('uiOnly')) return
    const source = transaction.before.attrs.fileSource
    const saved = parsedSources.get(source)
    if (saved && saved.doc.content.eq(transaction.before.content)) {
      // Image hydration only changes the DOM-facing URL and has no file spelling.
      parsedSources.set(source, { doc: editor.state.doc, envelope: saved.envelope })
    }
  },
  addGlobalAttributes() {
    return [
      {
        types: ['doc'],
        attributes: {
          fileSource: { default: null, rendered: false },
          fileFrontmatter: { default: null, rendered: false },
        },
      },
    ]
  },
})

interface FileSource {
  readonly text: string
}
const parsedSources = new WeakMap<
  FileSource,
  { doc: DocumentNode; envelope: DocEnvelope; map?: SourceMap | null }
>()

export function installMarkdownSource(
  editor: Editor,
  text: string,
  options: { loading?: boolean } = {},
) {
  const envelope = parseDocText(text)
  const started = performance.now()
  if (!editor.markdown) throw new Error('The Markdown parser is not ready.')
  const body = stripLegacyFencedDivs(envelope.body)
  const doc = editor.schema.nodeFromJSON(editor.markdown.parse(body))
  const parseMs = performance.now() - started
  const startedInstall = performance.now()
  const source: FileSource = { text }
  parsedSources.set(source, { doc, envelope })
  if (options.loading && (undoDepth(editor.state) || redoDepth(editor.state))) {
    const { doc, plugins } = editor.state
    editor.view.updateState(EditorState.create({ doc, plugins }))
  }
  const transaction = closeHistory(editor.state.tr)
  if (!transaction.doc.content.eq(doc.content)) {
    transaction.replaceWith(0, transaction.doc.content.size, doc.content)
  }
  transaction.setDocAttribute('fileSource', source).setDocAttribute('fileFrontmatter', null)
  if (options.loading) {
    transaction.setSelection(Selection.atStart(transaction.doc)).setMeta('addToHistory', false)
  }
  editor.view.dispatch(transaction)
  if (!options.loading) editor.view.dispatch(closeHistory(editor.state.tr))
  // TipTap may append its trailing cursor paragraph to the installed document.
  parsedSources.set(source, { doc: editor.state.doc, envelope })
  return { parseMs, tiptapStateInstallMs: performance.now() - startedInstall }
}

export function readMarkdownEnvelope(editor: Editor): DocEnvelope {
  const { fileSource, fileFrontmatter } = editor.state.doc.attrs
  const envelope = parsedSources.get(fileSource)?.envelope ?? parseDocText('')
  return { ...envelope, frontmatter: fileFrontmatter ?? envelope.frontmatter }
}

export function readMarkdownSource(editor: Editor): string {
  const current = editor.state.doc
  const source = current.attrs.fileSource as FileSource | null
  const original = source && parsedSources.get(source)
  const envelope = readMarkdownEnvelope(editor)
  if (original && current.content.eq(original.doc.content)) {
    if (envelope.frontmatter === original.envelope.frontmatter) return source.text
    return serializeDocText(envelope, original.envelope.body)
  }
  if (original) {
    if (original.map === undefined) {
      original.map = buildSourceMap(
        editor,
        original.doc,
        stripLegacyFencedDivs(original.envelope.body),
      )
    }
    if (original.map)
      return serializeDocText(envelope, spliceMarkdown(editor, current, original.map))
  }
  return serializeDocText(envelope, editor.getMarkdown())
}
