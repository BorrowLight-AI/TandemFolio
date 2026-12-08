/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import type { Editor } from '@tiptap/core'
import { buildFrontmatterRaw } from '../markdown/docText'
import { readMarkdownEnvelope } from '../markdown/source-document'

/** Keep the YAML edit and its inverse in the same document history as rich text. */
export function setMarkdownFrontmatter(editor: Editor, yaml: string): void {
  const raw = buildFrontmatterRaw(yaml)
  if (raw !== readMarkdownEnvelope(editor).frontmatter) {
    editor.view.dispatch(editor.state.tr.setDocAttribute('fileFrontmatter', raw))
  }
}
