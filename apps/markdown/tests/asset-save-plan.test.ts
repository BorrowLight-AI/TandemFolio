/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import { describe, expect, it } from 'vitest'

import {
  extractMarkdownImageSources,
  prepareMarkdownAssetSave,
} from '../src/renderer/host/asset-save-plan'

const PNG_DATA = 'data:image/png;base64,iVBORw0KGgo='

describe('Markdown asset save plan', () => {
  it('extracts rendered Markdown and raw HTML image sources while ignoring code', () => {
    const markdown = [
      '![chart](images/chart.png)',
      `<IMG alt="raw" SRC='images&#47;raw.png'>`,
      '`![inline](ignored.png)`',
      '```md',
      '![fenced](ignored-too.png)',
      '```',
    ].join('\n')

    expect(extractMarkdownImageSources(markdown)).toEqual(['images/chart.png', 'images/raw.png'])
  })

  it('rewrites repeated data images to one deterministic companion file', async () => {
    const prepared = await prepareMarkdownAssetSave(
      `![first](${PNG_DATA})\n![second](${PNG_DATA})`,
      [],
      { copyRelative: false },
    )

    expect(prepared.companionFiles).toHaveLength(1)
    expect(prepared.companionFiles[0]?.relativePath).toMatch(/^assets\/image-[a-f0-9]{12}\.png$/)
    expect(prepared.text).not.toContain('data:image')
    expect(prepared.text.match(/assets\/image-/g)).toHaveLength(2)
  })

  it('copies safe relative Markdown and HTML sources for Save As but rejects traversal', async () => {
    const chart = Uint8Array.from([1, 2, 3]).buffer
    const raw = Uint8Array.from([4, 5, 6]).buffer
    const text = [
      '![chart](images/chart.png)',
      `<img src='images&#47;raw.png'>`,
      '![unsafe](../outside.png)',
    ].join('\n')
    const prepared = await prepareMarkdownAssetSave(
      text,
      [
        { source: 'images/chart.png', mime: 'image/png', data: chart },
        { source: 'images/raw.png', mime: 'image/png', data: raw },
      ],
      { copyRelative: true },
    )

    expect(prepared.companionFiles).toHaveLength(2)
    expect(prepared.text).toContain('![chart](assets/chart-')
    expect(prepared.text).toContain(`<img src='assets/raw-`)
    expect(prepared.text).toContain('![unsafe](../outside.png)')
  })

  it('keeps an existing content-addressed asset path stable across repeated Save As', async () => {
    const data = Uint8Array.from([1, 2, 3]).buffer
    const source = 'assets/chart-039058c6f2c0.png'
    const prepared = await prepareMarkdownAssetSave(
      `![chart](${source})`,
      [{ source, mime: 'image/png', data }],
      { copyRelative: true },
    )

    expect(prepared.text).toBe(`![chart](${source})`)
    expect(prepared.companionFiles).toEqual([{ relativePath: source, data }])
    expect(prepared.rewrites.size).toBe(0)
  })
})

it('ignores fenced image examples when a Windows Markdown file is saved with companion images', () => {
  const source = [
    'A Windows document',
    '',
    '```markdown',
    '![example](example.png)',
    '```',
    '',
    '![photo](assets/photo.jpg)',
  ].join('\r\n')
  expect(extractMarkdownImageSources(source)).toEqual(['assets/photo.jpg'])
})

describe('Save As with nested and reference-style Markdown images', () => {
  const data = Uint8Array.of(1, 2, 3).buffer
  const asset = { source: 'images/diagram.png', mime: 'image/png' as const, data }
  const savedPath = 'assets/diagram-039058c6f2c0.png'

  it('copies the outer image when a link appears in its alt text', async () => {
    const text = '![see [details](info.pdf)](images/diagram.png "Diagram")'
    expect(extractMarkdownImageSources(text)).toEqual([asset.source])
    const saved = await prepareMarkdownAssetSave(text, [asset], { copyRelative: true })
    expect(saved.text).toBe(`![see [details](info.pdf)](${savedPath} "Diagram")`)
    expect(saved.companionFiles).toEqual([{ relativePath: savedPath, data }])
  })

  it('copies referenced images once and preserves the definition, title and original CRLF', async () => {
    const text = [
      '![Caption][FIG  1] ![fig 1][] ![Fig 1]',
      '',
      '[Fig 1]: <images/diagram.png> "Preserved title"',
      '[fig 1]: duplicate.png',
      '[unrelated]: document.pdf',
    ].join('\r\n')
    expect(extractMarkdownImageSources(text)).toEqual([asset.source])
    const saved = await prepareMarkdownAssetSave(text, [asset], { copyRelative: true })
    expect(saved.text).toBe(text.replace(asset.source, savedPath))
    expect(saved.companionFiles).toEqual([{ relativePath: savedPath, data }])
  })

  it('ignores fenced / inline examples and keeps unauthorized reference targets untouched', async () => {
    const text = [
      '`![example][hidden]`',
      '',
      '~~~',
      '![example][hidden]',
      '[active]: fake.png',
      '~~~',
      '',
      '![actual][active] ![external][outside]',
      '',
      '[hidden]: images/diagram.png',
      '[active]:',
      '  images/diagram.png',
      '[outside]: ../outside.png',
    ].join('\r\n')
    const saved = await prepareMarkdownAssetSave(
      text,
      [asset, { ...asset, source: '../outside.png' }],
      { copyRelative: true },
    )
    expect(saved.companionFiles).toEqual([{ relativePath: savedPath, data }])
    expect(saved.text).toBe(text.replace('  images/diagram.png', '  ' + savedPath))
  })
})

it('uses actual Markdown definitions inside blockquotes and ignores definition-looking prose', () => {
  const text = '![diagram][FIG]\n\nA paragraph\n[fig]: wrong.png\n\n> [fig]: images/diagram.png'
  expect(extractMarkdownImageSources(text)).toEqual(['images/diagram.png'])
})

it('keeps literal parentheses inside an angle-bracket destination separate from the link delimiters', () => {
  expect(
    extractMarkdownImageSources('![see [info](info.pdf)](<images/diagram(1.png> "Fig")'),
  ).toEqual(['images/diagram(1.png'])
})

describe('Save As with raw HTML image attributes', () => {
  const data = Uint8Array.of(1, 2, 3).buffer

  it.each([
    ['<img data-src="preview.png" src="{source}">', 'photo.png'],
    ['<img alt=\'an example src="preview.png"\' SRC={source}>', 'photo.png'],
    ['<IMG alt="2 > 1"\r\n SRC = "{source}">', 'photo.png'],
    ["<img src='{source}'>", 'src'],
  ])('rewrites only the src value in %s', async (template, source) => {
    const tag = template.replace('{source}', source)
    const saved = await prepareMarkdownAssetSave(
      tag,
      [source, 'preview.png'].map((name) => ({ source: name, mime: 'image/png', data })),
      { copyRelative: true },
    )
    const path = `assets/${source.split('.')[0]}-039058c6f2c0.png`
    expect(extractMarkdownImageSources(tag)).toEqual([source])
    expect(saved.text).toBe(template.replace('{source}', path))
    expect(saved.companionFiles).toEqual([{ relativePath: path, data }])
  })

  it('ignores preview attributes, src-looking alt text and ambiguous duplicate sources', () => {
    const text = `<img data-src="preview.png"><img alt='src="alt.png"'><img src="a.png" SRC=b.png>`
    expect(extractMarkdownImageSources(text)).toEqual([])
  })

  it('finishes saving other images when a source contains an invalid numeric entity', async () => {
    const text = '<img src="bad&#x110000;.png"><img src="bad&#99999999;.png"><img src="ok.png">'
    expect(extractMarkdownImageSources(text)).toEqual(['bad�.png', 'bad�.png', 'ok.png'])
    const saved = await prepareMarkdownAssetSave(
      text,
      [{ source: 'ok.png', mime: 'image/png', data }],
      {
        copyRelative: true,
      },
    )
    expect(saved.text).toBe(text.replace('ok.png', 'assets/ok-039058c6f2c0.png'))
    expect(saved.companionFiles).toHaveLength(1)
  })
})
