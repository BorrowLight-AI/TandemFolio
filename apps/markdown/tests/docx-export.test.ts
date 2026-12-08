/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import { afterEach, describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import { buildExtensions } from '../src/renderer/editor/extensions'
import {
  exportDocxBytes,
  loadMarkdownImageForDocx,
  mapDocToSaveBlocks,
} from '../src/renderer/export/docxExport'

// Undestroyed views leave DOMObserver flush timers that fire after jsdom teardown
// ("document is not defined" unhandled error) — destroy every editor we create.
const editors: Editor[] = []
afterEach(() => {
  for (const e of editors.splice(0)) e.destroy()
})

function createEditor(md: string): Editor {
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
  editor.commands.setContent(md, { contentType: 'markdown' })
  editors.push(editor)
  return editor
}

const noImages = () => Promise.resolve(null)

/** md → .docx bytes → parseDocx: the exported file must be a valid Word document */
async function exportAndParse(md: string) {
  const editor = createEditor(md)
  const bytes = await exportDocxBytes(editor.getJSON(), noImages)
  expect(bytes.length).toBeGreaterThan(1000)
  return parseDocx(bytes)
}

describe('docx export', () => {
  it('writes a native Word footnote linked to its formatted note body', async () => {
    const parsed = await exportAndParse(
      'Claim[^source].\n\n[^source]: First **source**.\n\n    More `evidence`.',
    )
    const anchor = parsed.blocks.flatMap((block) => block.runs ?? []).find((run) => run.noteRef)
    expect(anchor?.noteRef?.kind).toBe('footnote')
    expect(parsed.footnotes).toHaveLength(1)
    expect(parsed.footnotes[0]).toMatchObject({
      id: anchor?.noteRef?.id,
      text: 'First source.\nMore evidence.',
    })
    expect(parsed.footnotes[0]!.richParas![0]).toEqual(
      expect.arrayContaining([expect.objectContaining({ text: 'source', bold: true })]),
    )
    expect(parsed.footnotes[0]!.richParas![1]).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ text: 'evidence', fontAscii: 'Consolas' }),
      ]),
    )
    expect(
      parsed.blocks
        .flatMap((block) => block.runs ?? [])
        .map((run) => run.text)
        .join(''),
    ).not.toContain('More evidence')
  })

  it('exports clickable links in a native footnote using the note’s own relationships', async () => {
    const editor = createEditor(
      '[Body](https://example.org/body)[^a], again[^a].\n\n[^a]: See [**source** and notes](https://example.org/notes?a=1&b=2).',
    )
    const bytes = await exportDocxBytes(editor.getJSON(), noImages)
    const doc = await parseDocx(bytes)
    expect(doc.footnotes.map((note) => note.text)).toEqual(['See source and notes.'])
    const zip = await JSZip.loadAsync(bytes)
    const xml = async (path: string) =>
      new DOMParser().parseFromString(await zip.file(path)!.async('string'), 'application/xml')
    const notes = await xml('word/footnotes.xml')
    const link = notes.getElementsByTagName('w:hyperlink')[0]!
    expect(link.textContent).toBe('source and notes')
    expect(link.getElementsByTagName('w:b')).toHaveLength(1)
    const targets = Array.from(
      (await xml('word/_rels/footnotes.xml.rels')).getElementsByTagName('Relationship'),
    )
    const target = targets.find((rel) => rel.getAttribute('Id') === link.getAttribute('r:id'))!
    expect(target.getAttribute('Target')).toBe('https://example.org/notes?a=1&b=2')
    expect(target.getAttribute('TargetMode')).toBe('External')
    expect(target.getAttribute('Type')).toMatch(/\/hyperlink$/)
    expect(await zip.file('word/_rels/document.xml.rels')!.async('string')).not.toContain('/notes?')
    expect(
      doc.blocks
        .flatMap((block) => block.runs ?? [])
        .some((r) => r.instrField?.startsWith('NOTEREF ')),
    ).toBe(true)
  })

  it('keeps the original hyperlink text and destination when editing the words just before a note link', async () => {
    const doc = await exportAndParse(
      'Claim[^a].\n\n[^a]: See [source](https://example.org/source) here.',
    )
    const saved = await saveDocx(
      doc,
      doc.blocks
        .filter((b) => !b.hidden)
        .map((b) => ({ kind: 'original', docxIndex: b.docxIndex! })),
      {
        footnotes: [{ id: '1', text: 'See the source here.' }],
      },
    )
    const zip = await JSZip.loadAsync(saved)
    const body = new DOMParser().parseFromString(
      await zip.file('word/footnotes.xml')!.async('string'),
      'application/xml',
    )
    expect(body.getElementsByTagName('w:hyperlink')[0]!.textContent).toBe('source')
    expect(await zip.file('word/_rels/footnotes.xml.rels')!.async('string')).toContain(
      'Target="https://example.org/source"',
    )
    expect((await parseDocx(saved)).footnotes[0]!.text).toBe('See the source here.')
  })

  it('reuses the original Word note number for a repeated Markdown label', async () => {
    const editor = createEditor('First[^a], second[^b], first again[^a].\n\n[^b]: B\n\n[^a]: A')
    const bytes = await exportDocxBytes(editor.getJSON(), noImages)
    const parsed = await parseDocx(bytes)
    expect(parsed.footnotes.map((note) => note.text)).toEqual(['A', 'B'])
    const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')
    const named =
      /<w:bookmarkStart w:id="(\d+)" w:name="([^"]+)"\/><w:r>[^]*?<w:footnoteReference w:id="1"\/><\/w:r><w:bookmarkEnd w:id="\1"\/>/.exec(
        xml,
      )
    expect(named).not.toBeNull()
    expect(xml).toContain('NOTEREF ' + named![2])
  })

  it('links notes from a table and list, keeping ambiguous or differently cased labels literal', async () => {
    const md =
      '| Claim |\n| --- |\n| Entry[^ref] |\n\n- Again[^ref] and [^Ref] and [^dup].\n\n[^ref]: Evidence\n\n[^dup]: First\n\n[^dup]: Second'
    const parsed = await exportAndParse(md)
    expect(parsed.footnotes.map((note) => note.text)).toEqual(['Evidence'])
    const cell = parsed.blocks.find((block) => block.type === 'table')?.table?.rows[1][0]
    expect(cell?.richParas?.[0].runs.find((run) => run.noteRef)?.noteRef?.bookmark?.name).toBe(
      '_RefTFNote1',
    )
    const runs = parsed.blocks.flatMap((block) => block.runs ?? [])
    expect(runs.some((run) => run.instrField?.startsWith('NOTEREF _RefTFNote1'))).toBe(true)
    expect(runs.map((run) => run.text).join('')).toContain('[^Ref] and [^dup]')
    expect(runs.map((run) => run.text).join('')).toContain('[^dup]: First[^dup]: Second')
  })

  it('keeps unresolved references and unused definitions readable while exporting a referenced list as native note content', async () => {
    const editor = createEditor(
      'Text[^complex] and [^missing].\n\n[^complex]: See [source](https://example.com/notes).\n\n    - A nested item\n\n[^unused]: Uncited note',
    )
    const bytes = await exportDocxBytes(editor.getJSON(), noImages)
    const parsed = await parseDocx(bytes)
    const runs = parsed.blocks.flatMap((block) => block.runs ?? [])
    const text = runs.map((run) => run.text).join('')
    expect(text).toContain('[^missing]')
    expect(runs.find((run) => run.noteRef)?.noteRef?.id).toBe('1')
    expect(text).not.toContain('A nested item')
    expect(text).toContain('Uncited note')
    expect(parsed.footnotes.map((note) => note.text)).toEqual(['See source.\nA nested item'])
    const zip = await JSZip.loadAsync(bytes)
    const note = await zip.file('word/footnotes.xml')!.async('string')
    expect(note).toMatch(
      /<w:numPr>[\s\S]*?<w:numId w:val="1"\/>[\s\S]*?<w:t[^>]*>A nested item<\/w:t>/,
    )
    expect(await zip.file('word/_rels/footnotes.xml.rels')!.async('string')).toContain(
      'Target="https://example.com/notes"',
    )
  })

  it('loads a bounded PNG data URL with its intrinsic dimensions', async () => {
    const image = await loadMarkdownImageForDocx(
      'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M/wHwAF/gL+Xw4bWQAAAABJRU5ErkJggg==',
    )
    expect(image).toMatchObject({ mime: 'image/png', widthPx: 1, heightPx: 1 })
    expect(image?.base64).toMatch(/^iVBOR/)
  })

  it('gives a footnote table an unnumbered anchor immediately after a numbered list', async () => {
    const editor = createEditor(
      'Source[^r]\n\n[^r]: Reviewed\n\n    7. Evidence\n\n    | Totals |\n    | --- |\n    | 42 |',
    )
    const zip = await JSZip.loadAsync(await exportDocxBytes(editor.getJSON(), noImages))
    const notes = new DOMParser().parseFromString(
      await zip.file('word/footnotes.xml')!.async('string'),
      'application/xml',
    )
    const anchor = notes.getElementsByTagName('w:tbl')[0]!.previousElementSibling!
    expect(anchor.getElementsByTagName('w:numId')[0]!.getAttribute('w:val')).toBe('0')
    expect(anchor.textContent).toBe('')
    expect(anchor.getElementsByTagName('w:spacing')[0]?.getAttribute('w:lineRule')).not.toBe(
      'exact',
    )
  })

  it('keeps a linked table and quotation inside a Word footnote after reopening and saving', async () => {
    const editor = createEditor(
      [
        'Summary[^evidence].',
        '',
        '[^evidence]: Details',
        '',
        '    > Reviewed evidence',
        '',
        '    | Report |',
        '    | --- |',
        '    | [**Budget**](https://example.org/budget) |',
      ].join('\n'),
    )
    const original = await exportDocxBytes(editor.getJSON(), noImages)
    const parsed = await parseDocx(original)
    expect(parsed.footnotes[0]?.text).toBe('Details\nReviewed evidence\nReport\nBudget')
    const saved = await saveDocx(
      parsed,
      parsed.blocks
        .filter((b) => !b.hidden)
        .map((b) => ({ kind: 'original', docxIndex: b.docxIndex! })),
      { footnotes: parsed.footnotes },
    )
    const zip = await JSZip.loadAsync(saved)
    const note = new DOMParser().parseFromString(
      await zip.file('word/footnotes.xml')!.async('string'),
      'application/xml',
    )
    expect(note.querySelector('parsererror')).toBeNull()
    const table = note.getElementsByTagName('w:tbl')[0]!
    expect(table.getElementsByTagName('w:tr')).toHaveLength(2)
    const link = table.getElementsByTagName('w:hyperlink')[0]!
    expect(link.textContent).toBe('Budget')
    expect(link.getElementsByTagName('w:b')).toHaveLength(1)
    const rels = new DOMParser().parseFromString(
      await zip.file('word/_rels/footnotes.xml.rels')!.async('string'),
      'application/xml',
    )
    const target = [...rels.getElementsByTagName('Relationship')].find(
      (r) => r.getAttribute('Id') === link.getAttribute('r:id'),
    )
    expect(target?.getAttribute('Target')).toBe('https://example.org/budget')
    expect(await zip.file('word/document.xml')!.async('string')).not.toContain('<w:tbl>')
  })

  it('embeds a data-URL image into exported DOCX media', async () => {
    const editor = createEditor(
      '![pixel](data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M/wHwAF/gL+Xw4bWQAAAABJRU5ErkJggg==)',
    )
    const parsed = await parseDocx(
      await exportDocxBytes(editor.getJSON(), loadMarkdownImageForDocx),
    )
    expect(parsed.blocks.some((block) => block.type === 'image')).toBe(true)
  })

  it('embeds an illustration in the footnote with a part-local relationship and preserves its bytes on resave', async () => {
    const pixel =
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M/wHwAF/gL+Xw4bWQAAAABJRU5ErkJggg=='
    const editor = createEditor(
      [
        '![body](figure.png)',
        '',
        'Source[^n] again[^n].',
        '',
        '[^n]: [Figure](https://example.org/figure)',
        '',
        '    ![same figure](figure.png)',
        '',
        '    ![unavailable](missing.png)',
        '',
        '    ```js',
        '    const a = 1',
        '    ```',
      ].join('\n'),
    )
    const bytes = await exportDocxBytes(editor.getJSON(), async (src) =>
      src === 'figure.png' ? loadMarkdownImageForDocx('data:image/png;base64,' + pixel) : null,
    )
    const doc = await parseDocx(bytes)
    expect(doc.footnotes[0]?.text).toContain('[unavailable]')
    const saved = await saveDocx(
      doc,
      doc.blocks
        .filter((b) => !b.hidden)
        .map((b) => ({ kind: 'original', docxIndex: b.docxIndex! })),
      { footnotes: doc.footnotes },
    )
    const zip = await JSZip.loadAsync(saved)
    const xml = async (path: string) =>
      new DOMParser().parseFromString(await zip.file(path)!.async('string'), 'application/xml')
    const note = await xml('word/footnotes.xml')
    expect(note.getElementsByTagName('parsererror')).toHaveLength(0)
    const drawing = note.getElementsByTagName('w:drawing')[0]!
    expect(drawing.getElementsByTagName('wp:extent')[0]!.getAttribute('cx')).toBe('9525')
    const id = drawing.getElementsByTagName('a:blip')[0]!.getAttribute('r:embed')
    const rels = [
      ...(await xml('word/_rels/footnotes.xml.rels')).getElementsByTagName('Relationship'),
    ]
    const image = rels.find((r) => r.getAttribute('Id') === id)!
    expect(image.getAttribute('Type')).toMatch(/\/image$/)
    expect(await zip.file('word/' + image.getAttribute('Target'))!.async('base64')).toBe(pixel)
    expect(
      rels
        .find((r) => r.getAttribute('Target') === 'https://example.org/figure')
        ?.getAttribute('Id'),
    ).not.toBe(id)
    expect(
      Object.keys(zip.files).filter((name) => /^word\/media\/[^/]+\.png$/.test(name)),
    ).toHaveLength(1)
    expect(note.getElementsByTagName('w:shd')[0]?.getAttribute('w:fill')).toBe('F2F3F5')
  })

  it('headings, paragraphs and inline marks survive into the docx', async () => {
    const parsed = await exportAndParse('# Title\n\nSome **bold** and *italic* and `code` text.')
    const heading = parsed.blocks.find((b) => b.type === 'heading')
    expect(heading?.level).toBe(1)
    expect(heading?.runs?.map((r) => r.text).join('')).toBe('Title')
    const para = parsed.blocks.find((b) => b.type === 'paragraph')
    const runs = para?.runs ?? []
    expect(runs.find((r) => r.bold)?.text).toBe('bold')
    expect(runs.find((r) => r.italic)?.text).toBe('italic')
    expect(runs.map((r) => r.text).join('')).toContain('code')
  })

  it('bullet and ordered lists become native Word list items', async () => {
    const parsed = await exportAndParse('- one\n- two\n\n1. first\n2. second')
    const items = parsed.blocks.filter((b) => b.type === 'listItem')
    expect(items.length).toBe(4)
    expect(items.filter((b) => b.list?.kind === 'bullet').length).toBe(2)
    expect(items.filter((b) => b.list?.kind === 'ordered').length).toBe(2)
  })

  it('nested list levels carry ilvl', async () => {
    const parsed = await exportAndParse('- top\n  - nested')
    const items = parsed.blocks.filter((b) => b.type === 'listItem')
    expect(items[0]?.list?.ilvl).toBe(0)
    expect(items[1]?.list?.ilvl).toBe(1)
  })

  it('tables become native Word tables with a bold header row', async () => {
    const parsed = await exportAndParse('| Name | Value |\n| --- | --- |\n| a | 1 |')
    const table = parsed.blocks.find((b) => b.type === 'table')
    expect(table?.table?.rows.length).toBe(2)
    expect(table?.table?.rows[0]?.[0]?.paras.join('')).toBe('Name')
    expect(table?.table?.rows[1]?.[1]?.paras.join('')).toBe('1')
  })

  it('exports block math as a native Word OMML equation', async () => {
    const editor = createEditor('$$\n\\frac{a}{b}\n$$')
    const mapping = await mapDocToSaveBlocks(editor.getJSON(), noImages)
    const equation = mapping.blocks.find((block) => block.kind === 'xml')

    expect(equation && 'xml' in equation && equation.xml).toContain('<m:oMath>')
  })

  it('keeps unsupported block LaTeX visible in Word export', async () => {
    const editor = createEditor('$$\n\\notacommand{x}\n$$')
    const mapping = await mapDocToSaveBlocks(editor.getJSON(), noImages)
    const text = mapping.blocks
      .flatMap((block) => (block.kind === 'generated' ? (block.block.runs ?? []) : []))
      .map((run) => run.text)
      .join('')

    expect(text).toContain('$$\\notacommand{x}$$')
  })

  it('keeps inline LaTeX visible in Word export', async () => {
    const editor = createEditor('value $x_{1}$ end')
    const mapping = await mapDocToSaveBlocks(editor.getJSON(), noImages)
    const text = mapping.blocks
      .flatMap((block) => (block.kind === 'generated' ? (block.block.runs ?? []) : []))
      .map((run) => run.text)
      .join('')

    expect(text).toContain('$x_{1}$')
  })

  it('exports a footnote’s inline and display equations as Word math and keeps unsupported notation readable', async () => {
    const editor = createEditor(
      'Math[^n].\n\n[^n]: Inline $x_{1}$ and $\\unknowncmd{x}$.\n\n    $$\n    \\frac{a}{b}\n    $$',
    )
    const zip = await JSZip.loadAsync(await exportDocxBytes(editor.getJSON(), noImages))
    const notes = new DOMParser().parseFromString(
      await zip.file('word/footnotes.xml')!.async('string'),
      'application/xml',
    )
    expect(notes.getElementsByTagName('parsererror')).toHaveLength(0)
    expect(notes.getElementsByTagName('m:oMath')).toHaveLength(2)
    expect(notes.getElementsByTagName('m:sSub')).toHaveLength(1)
    expect(notes.getElementsByTagName('m:f')).toHaveLength(1)
    expect(notes.documentElement.textContent).toContain('$\\unknowncmd{x}$')
  })

  it('task lists render checkbox glyphs', async () => {
    const parsed = await exportAndParse('- [x] done\n- [ ] open')
    const texts = parsed.blocks.map((b) => (b.runs ?? []).map((r) => r.text).join(''))
    expect(texts.some((t) => t.startsWith('☑'))).toBe(true)
    expect(texts.some((t) => t.startsWith('☐'))).toBe(true)
  })

  it('code blocks keep their text in a shaded monospace paragraph', async () => {
    const parsed = await exportAndParse('```js\nconst a = 1\nconst b = 2\n```')
    const code = parsed.blocks.find((b) =>
      (b.runs ?? []).some((r) => r.text.includes('const a = 1')),
    )
    expect(code).toBeDefined()
    expect(code?.runs?.[0]?.font).toBe('Consolas')
    expect(code?.runs?.[0]?.text).toContain('const b = 2')
  })

  it('links survive as hyperlink runs', async () => {
    const parsed = await exportAndParse('Visit [Example](https://example.com) now.')
    const para = parsed.blocks.find((b) => b.type === 'paragraph')
    const link = para?.runs?.find((r) => r.link)
    expect(link?.text).toBe('Example')
    expect(link?.link?.href).toBe('https://example.com')
  })

  it('unresolvable images fall back to alt text', async () => {
    const parsed = await exportAndParse('![architecture diagram](assets/missing.png)')
    const texts = parsed.blocks.map((b) => (b.runs ?? []).map((r) => r.text).join(''))
    expect(texts.some((t) => t.includes('architecture diagram'))).toBe(true)
  })

  it('separate ordered lists restart numbering', async () => {
    const editor = createEditor('1. a\n\ntext between\n\n1. b')
    const mapping = await mapDocToSaveBlocks(editor.getJSON(), noImages)
    expect(mapping.options.numbering?.restartNums?.length).toBe(2)
    const numIds = mapping.options.numbering!.restartNums!.map((r) => r.numId)
    expect(new Set(numIds).size).toBe(2)
  })

  it('retains an ordered note’s authored starting number and nested list depth alongside a body list', async () => {
    const editor = createEditor('3. Body[^n]\n\n[^n]: Steps\n\n    7. Verify\n       - Details')
    const zip = await JSZip.loadAsync(await exportDocxBytes(editor.getJSON(), noImages))
    const xml = async (name: string) =>
      new DOMParser().parseFromString(
        await zip.file('word/' + name + '.xml')!.async('string'),
        'application/xml',
      )
    const body = await xml('document'),
      notes = await xml('footnotes'),
      numbering = await xml('numbering')
    const start = (story: Document) => {
      const id = story.getElementsByTagName('w:numId')[0]!.getAttribute('w:val')
      const num = [...numbering.getElementsByTagName('w:num')].find(
        (element) => element.getAttribute('w:numId') === id,
      )!
      const abstractId = num.getElementsByTagName('w:abstractNumId')[0]!.getAttribute('w:val')
      const definition = [...numbering.getElementsByTagName('w:abstractNum')].find(
        (element) => element.getAttribute('w:abstractNumId') === abstractId,
      )!
      return definition.getElementsByTagName('w:start')[0]!.getAttribute('w:val')
    }
    expect(start(notes)).toBe('7')
    expect(start(body)).toBe('3')
    expect([...notes.getElementsByTagName('w:ilvl')].map((e) => e.getAttribute('w:val'))).toEqual([
      '0',
      '1',
    ])
  })
})

describe('legacy HTML content degrades to plain runs in docx export', () => {
  it('legacy styled HTML keeps its text without the styling', async () => {
    const parsed = await exportAndParse(
      '<p style="text-align: center"><span style="color: #e11d48">red</span> mid</p>\n\n' +
        'plain <span style="background-color: #ffff00">lit</span> end',
    )
    const texts = parsed.blocks.map((b) => (b.runs ?? []).map((r) => r.text).join(''))
    expect(texts.some((t) => t.includes('red') && t.includes('mid'))).toBe(true)
    expect(texts.some((t) => t.includes('lit'))).toBe(true)
    const runs = parsed.blocks.flatMap((b) => b.runs ?? [])
    expect(runs.every((r) => !r.color && !r.highlight)).toBe(true)
    expect(parsed.blocks.every((b) => b.format?.align !== 'center')).toBe(true)
  })

  it('an image between text splits the block: text, picture, text', async () => {
    const png = { base64: 'iVBORw0KGgo=', mime: 'image/png' as const, widthPx: 20, heightPx: 10 }
    const editor = createEditor('# Title ![badge](b.svg) tail\n\nBefore ![pic](p.png) after.')
    const mapping = await mapDocToSaveBlocks(editor.getJSON(), () => Promise.resolve(png))
    const shape = mapping.blocks.map((b) =>
      b.kind === 'generated'
        ? `${b.block.type}:${b.block.runs.map((r) => r.text).join('')}`
        : b.kind,
    )
    expect(shape).toEqual([
      'heading:Title ',
      'image',
      'heading: tail',
      'paragraph:Before ',
      'image',
      'paragraph: after.',
    ])
  })

  it('empty paragraphs still export as blank paragraphs', async () => {
    const editor = createEditor('a\n\n\n\nb')
    const mapping = await mapDocToSaveBlocks(editor.getJSON(), noImages)
    expect(mapping.blocks.length).toBe(editor.state.doc.childCount)
  })

  it('images inside list items keep their alt text', async () => {
    const parsed = await exportAndParse('- item ![icon](i.png) tail')
    const texts = parsed.blocks.map((b) => (b.runs ?? []).map((r) => r.text).join(''))
    expect(texts).toContain('item [icon] tail')
  })
})
