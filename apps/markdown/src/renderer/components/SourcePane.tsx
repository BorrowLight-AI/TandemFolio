/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import type { Editor } from '@tiptap/core'
import { useEditorState } from '@tiptap/react'
import {
  installMarkdownSource,
  readMarkdownEnvelope,
  readMarkdownSource,
} from '../markdown/source-document'
import { useI18n } from '../i18n/locale'

export function SourcePane({ editor }: { editor: Editor }) {
  const { t } = useI18n()
  const source = useEditorState({ editor, selector: ({ editor }) => readMarkdownSource(editor) })
  return (
    <textarea
      className="md-source-pane"
      aria-label={t('sourceView')}
      spellCheck={false}
      value={source.replace(/^\uFEFF/, '').replace(/\r\n/g, '\n')}
      onChange={(event) => {
        const { bom, eol } = readMarkdownEnvelope(editor)
        const text = event.currentTarget.value.replace(/\n/g, eol)
        installMarkdownSource(editor, bom ? '\uFEFF' + text : text)
      }}
      onKeyDown={(event) => {
        if (!(event.ctrlKey || event.metaKey) || event.altKey) return
        const key = event.key.toLowerCase()
        if (key !== 'z' && key !== 'y') return
        event.preventDefault()
        if (key === 'y' || event.shiftKey) editor.commands.redo()
        else editor.commands.undo()
      }}
    />
  )
}
