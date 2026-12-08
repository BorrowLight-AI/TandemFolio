// Modified by TandemFolio contributors. See docs/migration/provenance.md.
import { readSafeStorageItem, writeSafeStorageItem } from '@tandemfolio/host-bridge'
import { normalizeMarkdownTheme, type MarkdownTheme } from '../shared/markdown-theme'

const key = 'tandemfolio.markdown.paper'
export function loadPaperTheme(): MarkdownTheme {
  const theme = normalizeMarkdownTheme(readSafeStorageItem(key))
  document.documentElement.dataset.markdownTheme = theme
  return theme
}
export function setPaperTheme(theme: MarkdownTheme): void {
  document.documentElement.dataset.markdownTheme = theme
  writeSafeStorageItem(key, theme)
}
