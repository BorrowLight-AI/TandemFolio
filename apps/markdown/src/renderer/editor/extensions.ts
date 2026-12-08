// Modified by TandemFolio contributors: install file-source history and the native footnote nodes.
import type { AnyExtension } from '@tiptap/core'
import { BlockLink, type BlockLinkOptions } from './blockId'
import { Highlight } from './highlight'
import { FootnoteDefinition, FootnoteNav, FootnoteReference } from './footnote'
import { MarkdownSource } from '../markdown/source-document'
import StarterKit from '@tiptap/starter-kit'
import { TableCell, TableHeader, TableRow } from '@tiptap/extension-table'
import { BlockStartEscapedParagraph, SelectiveEscapeMarkdown, withTableRendering } from './markdownEscape'
import { CodeSpan, StyledBold, StyledHardBreak, StyledHeading, StyledHorizontalRule, StyledItalic, StyledListItem, StyledTaskItem, renderFencedCode, renderTable } from './markdownStyleRenderers'
import { LooseBulletList } from './looseLists'
import { CodeBlock } from '@tiptap/extension-code-block'
import { ReactNodeViewRenderer } from '@tiptap/react'
import { Placeholder } from '@tiptap/extensions'
import { CodeBlockView } from './CodeBlockView'
import { ImageAwareLink, LocalImage } from './localImage'
import { BlockDragHandle } from './blockDragHandle'
import { BlockKeymap } from './blockKeymap'
import { SlashCommand } from './slashCommand'
import { LinearOrderedList, LinearTable, LinearTaskList } from './linearMarkdownExtensions'
import { buildMathExtensions } from './math'
import type { SlashController, SlashItem } from './slashCommand'
import { t } from '../i18n/locale'

export interface BuildExtensionsOptions {
  blockLink?: Partial<BlockLinkOptions>
  slashController: SlashController
  slashItems: () => SlashItem[]
}

export function buildExtensions(options: BuildExtensionsOptions): AnyExtension[] {
  return [
    MarkdownSource,
    BlockLink.configure(options.blockLink ?? {}),
    Highlight,
    FootnoteReference,
    FootnoteDefinition,
    FootnoteNav,
    StarterKit.configure({
      // LocalImage replaces the plain image; Link keeps the renderer's authored URL behavior.
      link: false,
      paragraph: false,
      // replaced by the NodeView-enhanced variant below (language picker + copy)
      codeBlock: false,
      code: false,
      bulletList: false,
      bold: false,
      italic: false,
      heading: false,
      horizontalRule: false,
      hardBreak: false,
      listItem: false,
      // replaced by the linear-time Markdown tokenizer guard below
      orderedList: false,
      // underline would serialize as `++text++` — not part of GFM
      underline: false,
    }),
    BlockStartEscapedParagraph,
    StyledBold,
    StyledItalic,
    StyledHeading,
    StyledHorizontalRule,
    StyledHardBreak,
    StyledListItem,
    LooseBulletList,
    ImageAwareLink.configure({ openOnClick: false }),
    CodeSpan,
    CodeBlock.extend({
      addNodeView() {
        return ReactNodeViewRenderer(CodeBlockView)
      },
      // the stock handler only takes a fence at column 0; CommonMark allows 1-3 spaces
      parseMarkdown: (token, h) => {
        if (
          !/^ {0,3}(?:`{3,}|~{3,})/.test(String(token.raw ?? '')) &&
          token.codeBlockStyle !== 'indented'
        ) {
          return []
        }
        return h.createNode(
          'codeBlock',
          { language: token.lang || null },
          token.text ? [h.createTextNode(String(token.text))] : [],
        )
      },
      renderMarkdown: (node, h) =>
        renderFencedCode(
          String(node.attrs?.language ?? ''),
          node.content ? h.renderChildren(node.content) : null,
        ),
    }),
    // 4-space nesting: the default 2 spaces is below the content column of
    // ordered items ("1. " = 3), so strict CommonMark parsers (GitHub) would
    // flatten sub-lists in the saved file. 4 is safe for every marker width.
    SelectiveEscapeMarkdown.configure({ indentation: { style: 'space', size: 4 } }),
    // column widths are not expressible in GFM tables — no resizable columns;
    // the wrapper div gives wide tables a horizontal scrollbar
    LinearTable.extend({ renderMarkdown: (node, h, ctx) => withTableRendering(() => renderTable(node, h, ctx)) }).configure({ resizable: false, renderWrapper: true }),
    TableCell,
    TableHeader,
    TableRow,
    LinearTaskList,
    StyledTaskItem.configure({ nested: true }),
    LinearOrderedList,
    ...buildMathExtensions(),
    LocalImage,
    BlockDragHandle,
    BlockKeymap,
    Placeholder.configure({ placeholder: () => t('placeholder') }),
    SlashCommand.configure({
      controller: options.slashController,
      items: options.slashItems,
    }),
  ]
}
