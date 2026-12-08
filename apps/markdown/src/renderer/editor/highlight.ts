/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import { Mark, mergeAttributes } from '@tiptap/core'

/** Word-level highlighting in the retained Markdown tokenizer and editor schema. */
export const Highlight = Mark.create({
  name: 'highlight',
  inclusive: false,
  exitable: true,

  parseHTML() {
    return [{ tag: 'mark' }]
  },

  renderHTML({ HTMLAttributes }) {
    return ['mark', mergeAttributes(HTMLAttributes), 0]
  },

  markdownTokenizer: {
    name: 'highlight',
    level: 'inline',
    start: (source: string) => source.indexOf('=='),
    tokenize(source, _tokens, lexer) {
      const match = /^==(?!\s)([^=\n]*?[^=\s])==/.exec(source)
      if (!match) return undefined
      return { type: 'highlight', raw: match[0], tokens: lexer.inlineTokens(match[1]!) }
    },
  },
  markdownTokenName: 'highlight',

  parseMarkdown: (token, helpers) => ({
    mark: 'highlight',
    content: helpers.parseInline(
      (token.tokens as Array<{ type: string; text?: string }> | undefined) ?? [],
    ),
  }),

  renderMarkdown(node, helpers) {
    return `==${helpers.renderChildren(node)}==`
  },
})
