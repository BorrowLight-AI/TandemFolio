// Modified by TandemFolio contributors: cover mounted source history, spelling and heading navigation.
import { afterAll, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { hydrateMarkdownLocalImages } from '../src/renderer/editor/localImage'
import { collectOutline } from '../src/renderer/editor/outline'
import { setMarkdownSelection } from '../src/renderer/editor/selection-actions'
import { installMarkdownSource, readMarkdownSource } from '../src/renderer/markdown/source-document'
import { buildExtensions } from '../src/renderer/editor/extensions'

// Undestroyed views leave DOMObserver flush timers that fire after jsdom teardown
// ("document is not defined" unhandled error). Editors here are shared per describe,
// so destroy them once at the end of the file.
const editors: Editor[] = []
afterAll(() => {
  for (const e of editors) e.destroy()
})

function createEditor(): Editor {
  const editor = new Editor({
    extensions: buildExtensions({
      slashController: {
        onOpen: () => {},
        onUpdate: () => {},
        onKeyDown: () => false,
        onClose: () => {},
      },
      slashItems: () => [],
    }),
    content: '',
  })
  editors.push(editor)
  return editor
}

/** parse → serialize → parse must be structurally stable */
function roundTrip(editor: Editor, md: string): { out: string; stable: boolean } {
  const manager = editor.markdown!
  const first = manager.parse(md)
  const out = manager.serialize(first)
  const second = manager.parse(out)
  return { out, stable: JSON.stringify(first) === JSON.stringify(second) }
}

describe('markdown round-trip for GFM nodes', () => {
  const editor = createEditor()

  it('task list', () => {
    const md = '- [ ] open item\n- [x] done item'
    const { out, stable } = roundTrip(editor, md)
    expect(out).toContain('- [ ] open item')
    expect(out).toContain('- [x] done item')
    expect(stable).toBe(true)
  })

  it('table', () => {
    const md = '| Name | Value |\n| --- | --- |\n| a | 1 |\n| b | 2 |'
    const { out, stable } = roundTrip(editor, md)
    // the serializer pads cells to align columns
    expect(out).toContain('| Name | Value |')
    expect(out).toMatch(/\| a\s+\| 1\s+\|/)
    expect(stable).toBe(true)
  })

  it('image keeps the authored relative path in markdown', () => {
    const md = '![diagram](assets/diagram.png)'
    const { out, stable } = roundTrip(editor, md)
    expect(out).toContain('![diagram](assets/diagram.png)')
    expect(stable).toBe(true)
  })

  it('plain constructs round-trip', () => {
    const md = '# Title\n\n> quoted\n\n```js\ncode()\n```\n\n---'
    const { out, stable } = roundTrip(editor, md)
    expect(out).toContain('# Title')
    expect(out).toContain('```js')
    expect(stable).toBe(true)
  })

  it('code block language survives the round-trip', () => {
    const { out, stable } = roundTrip(editor, '```python\nprint(1)\n```')
    expect(out).toContain('```python')
    expect(stable).toBe(true)
  })

  it('nested lists serialize with 4-space indents (strict-CommonMark safe)', () => {
    // 2-space indents would be below the ordered item's content column ("1. "
    // = 3 chars), so GitHub would flatten the sub-list when re-parsing the file
    const ordered = roundTrip(editor, '1. one\n    - sub\n2. two')
    expect(ordered.out).toContain('\n    - sub')
    expect(ordered.stable).toBe(true)

    const bullets = roundTrip(editor, '- a\n    - b\n        - c')
    expect(bullets.out).toContain('\n    - b')
    expect(bullets.out).toContain('\n        - c')
    expect(bullets.stable).toBe(true)

    // files saved by earlier versions used 2-space indents — still parsed as nested
    const legacy = roundTrip(editor, '- a\n  - b')
    expect(legacy.out).toContain('\n    - b')
  })
})

describe('math nodes — $ / $$ syntax', () => {
  const editor = createEditor()

  function collect(node: Record<string, unknown>, type: string): Record<string, unknown>[] {
    const hits: Record<string, unknown>[] = []
    if (node.type === type) hits.push(node)
    for (const child of (node.content as Record<string, unknown>[] | undefined) ?? []) {
      hits.push(...collect(child, type))
    }
    return hits
  }

  it('round-trips inline LaTeX as an inline math node', () => {
    const manager = editor.markdown!
    const parsed = manager.parse('the variable $x_{1}$ is free') as Record<string, unknown>
    const hits = collect(parsed, 'inlineMath')

    expect(hits).toHaveLength(1)
    expect((hits[0]?.attrs as { latex: string }).latex).toBe('x_{1}')
    expect(manager.serialize(parsed)).toBe('the variable $x_{1}$ is free')
  })

  it('keeps currency amounts as plain text', () => {
    const manager = editor.markdown!
    const markdown = 'I paid $5 and $10 in total'
    const parsed = manager.parse(markdown) as Record<string, unknown>

    expect(collect(parsed, 'inlineMath')).toHaveLength(0)
    expect(manager.serialize(parsed)).toBe(markdown)
  })

  it('round-trips a block array formula without consuming LaTeX row separators', () => {
    const markdown = [
      '$$',
      '\\begin{array}{ll}',
      '\\max & f = 1.25 x_{1} + 1.5 x_{2}, \\\\',
      '\\text{s.t.} & 0.025 x_{1} + 0.05 x_{2} \\le 400, \\\\',
      '& x_{1}, x_{2} \\ge 0.',
      '\\end{array}',
      '$$',
    ].join('\n')
    const manager = editor.markdown!
    const parsed = manager.parse(markdown) as Record<string, unknown>
    const hits = collect(parsed, 'blockMath')

    expect(hits).toHaveLength(1)
    expect(String((hits[0]?.attrs as { latex: string }).latex)).toContain('\\\\')
    const serialized = manager.serialize(parsed)
    expect(serialized).toContain('\\begin{array}{ll}')
    expect(JSON.stringify(manager.parse(serialized))).toBe(JSON.stringify(parsed))
  })
})

describe('only pure markdown syntax is ever produced', () => {
  const editor = createEditor()

  it('underline and highlight commands are gone', () => {
    // both would serialize as non-GFM syntax (`++u++` / `==mark==`)
    expect('toggleUnderline' in editor.commands).toBe(false)
    expect('toggleHighlight' in editor.commands).toBe(false)
  })

  it('alignment and line-height commands are gone', () => {
    expect('setTextAlign' in editor.commands).toBe(false)
    expect('setLineHeight' in editor.commands).toBe(false)
  })

  it('callout and toggle nodes are gone from the schema', () => {
    expect(editor.schema.nodes.callout).toBeUndefined()
    expect(editor.schema.nodes.toggle).toBeUndefined()
  })
})

describe('legacy HTML content degrades to plain markdown, keeping the text', () => {
  const editor = createEditor()

  function parseAndSerialize(md: string): string {
    const manager = editor.markdown!
    return manager.serialize(manager.parse(md))
  }

  it('a styled span drops the styling but keeps the text', () => {
    const out = parseAndSerialize('a <span style="color: #ff0000">red text</span> b')
    expect(out).not.toContain('<span')
    expect(out).toContain('red text')
  })

  it('an aligned paragraph becomes a plain paragraph with marks intact', () => {
    const out = parseAndSerialize(
      '<p style="text-align: center">centered <strong>text</strong></p>',
    )
    expect(out).not.toContain('<p')
    expect(out).toContain('centered **text**')
  })

  it('an aligned heading becomes a plain heading', () => {
    const out = parseAndSerialize('<h2 style="text-align: right">title</h2>')
    expect(out).toBe('## title')
  })

  it('preserves the explicit width of a resized HTML image', () => {
    const out = parseAndSerialize('<img src="assets/d.png" alt="d" width="300" align="center">')
    expect(out).toBe('<img src="assets/d.png" alt="d" width="300" />')
  })

  it('drops legacy underlining and retains supported HTML highlights', () => {
    const out = parseAndSerialize('a <u>underlined</u> and <mark>marked</mark> b')
    expect(out).toBe('a underlined and ==marked== b')
  })
})

describe('mounted Markdown source', () => {
  it('saves the exact opened source and returns to it after undoing a rich-text change', () => {
    const editor = createEditor()
    const raw = '\uFEFF---\r\ntitle: Notes\r\n---\r\n\r\nTitle\r\n=====\r\n\r\n*   a\r\n\r\n[ref]: <https://example.test>'
    installMarkdownSource(editor, raw, { loading: true })
    expect(readMarkdownSource(editor)).toBe(raw)
    editor.commands.insertContentAt(1, 'New ')
    expect(readMarkdownSource(editor)).toContain('New Title')
    expect(readMarkdownSource(editor)).toContain('*   a\r\n\r\n[ref]: <https://example.test>')
    expect(editor.commands.undo()).toBe(true)
    expect(readMarkdownSource(editor)).toBe(raw)
  })
})

it('navigates through the live headings and reflects their edits', () => {
  const editor = createEditor()
  installMarkdownSource(editor, '# Top\n\n> ## Nested\n\n# ', { loading: true })
  const headings = collectOutline(editor)
  expect(headings.map(({ level, text }) => [level, text])).toEqual([[1, 'Top'], [2, 'Nested']])
  const at = headings[1]!.pos + 1
  expect(setMarkdownSelection(editor, { from: at, to: at }).ok).toBe(true)
  editor.commands.insertContent('Updated ')
  expect(collectOutline(editor)[1]!.text).toBe('Updated Nested')
})

it('keeps undo scoped to the loaded file after replacing an edited file', () => {
  const editor = createEditor()
  installMarkdownSource(editor, 'first', { loading: true })
  installMarkdownSource(editor, 'changed')
  installMarkdownSource(editor, 'second', { loading: true })
  expect(editor.commands.undo()).toBe(false)
  expect(readMarkdownSource(editor)).toBe('second')
})

it('preserves authored image spelling when a relative image is hydrated for display', async () => {
  const editor = createEditor()
  const raw = '![image](<nested/image.png> "A")\n'
  installMarkdownSource(editor, raw, { loading: true })
  await hydrateMarkdownLocalImages(editor, 'test', async () => ({
    mime: 'image/png', data: new Uint8Array([137, 80, 78, 71]).buffer,
  }))
  expect(editor.view.dom.querySelector<HTMLImageElement>('img[alt="image"]')?.src).toContain('data:image/png')
  expect(readMarkdownSource(editor)).toBe(raw)
})

it('undoes a canvas edit separately from the immediately preceding source replacement', () => {
  const editor = createEditor()
  installMarkdownSource(editor, 'Before', { loading: true })
  installMarkdownSource(editor, '# After')
  editor.commands.insertContentAt(1, 'Updated ')
  expect(editor.commands.undo()).toBe(true)
  expect(readMarkdownSource(editor)).toBe('# After')
  expect(editor.commands.undo()).toBe(true)
  expect(readMarkdownSource(editor)).toBe('Before')
})

it('positions the cursor at the start when another Markdown file is opened', () => {
  const editor = createEditor()
  installMarkdownSource(editor, 'old\n\nlast', { loading: true })
  editor.commands.focus('end')
  expect(editor.state.selection.from).toBeGreaterThan(1)
  installMarkdownSource(editor, '# New heading\n\nBody\n\nFinal paragraph', { loading: true })
  expect(editor.state.selection.from).toBe(1)
  expect(editor.state.selection.$from.parent.textContent).toBe('New heading')
})
