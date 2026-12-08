/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
export { asianCharCount, countWords, nonAsianWordCount } from '@genoffice/i18n/word-count'

import type { TableModel } from '@genoffice/docx-engine'
import type { Node as ProseMirrorNode } from '@tiptap/pm/model'

/** ProseMirror's default textBetween skips the editor's atomic cells and inline objects. */
export function documentTextForWordCount(doc: ProseMirrorNode, separator = ' '): string {
  const tableText = (table?: TableModel): string => {
    const parts: string[] = []
    for (const row of table?.rows ?? []) {
      for (const cell of row) {
        for (const para of cell.paras) parts.push(para)
        for (const nested of cell.nestedTables ?? []) parts.push(tableText(nested))
      }
    }
    return parts.join(separator)
  }
  return doc.textBetween(0, doc.content.size, separator, leaf => {
    if (leaf.type.name === 'docInlineMath') return String(leaf.attrs.text ?? '')
    if (leaf.type.name === 'docRuby') return String(leaf.attrs.base ?? '')
    if (leaf.type.name === 'docNestedTable') return tableText(leaf.attrs.model as TableModel | undefined)
    return leaf.type.spec.leafText?.(leaf) ?? ''
  })
}
