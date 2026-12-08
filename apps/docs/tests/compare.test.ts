import { describe, expect, it } from 'vitest'
import { buildBlankDocx, parseDocx, saveDocx } from '@genoffice/docx-engine'
import {
  compareDocxBytes,
  compareParagraphs,
  summarize,
} from '../src/renderer/editor/compare'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'

describe('compareParagraphs', () => {
  it('reports identical documents as all same', () => {
    const entries = compareParagraphs(['a', 'b'], ['a', 'b'])
    expect(entries.every((e) => e.kind === 'same')).toBe(true)
    expect(summarize(entries)).toEqual({ added: 0, removed: 0, changed: 0 })
  })

  it('detects an added paragraph', () => {
    const entries = compareParagraphs(['a', 'c'], ['a', 'b', 'c'])
    expect(entries.map((e) => e.kind)).toEqual(['same', 'added', 'same'])
    expect(entries[1].right).toBe('b')
  })

  it('detects a removed paragraph', () => {
    const entries = compareParagraphs(['a', 'b', 'c'], ['a', 'c'])
    expect(entries.map((e) => e.kind)).toEqual(['same', 'removed', 'same'])
    expect(entries[1].left).toBe('b')
  })

  it('merges adjacent remove+add into changed', () => {
    const entries = compareParagraphs(['title', 'old content', 'ending'], ['title', 'new content', 'ending'])
    expect(entries.map((e) => e.kind)).toEqual(['same', 'changed', 'same'])
    expect(entries[1]).toMatchObject({ left: 'old content', right: 'new content' })
  })

  it('handles empty documents', () => {
    expect(compareParagraphs([], [])).toEqual([])
    expect(compareParagraphs([], ['x'])[0].kind).toBe('added')
    expect(compareParagraphs(['x'], [])[0].kind).toBe('removed')
  })
})

describe('staged DOCX comparison', () => {
  it('shows a field-code change with the same displayed value only when fields are included', async () => {
    const bytes = (target: string) => buildDocx({
      bodyXml: '<w:p><w:r><w:t>Section </w:t></w:r><w:fldSimple w:instr=" REF ' + target +
        ' "><w:r><w:t>3</w:t></w:r></w:fldSimple></w:p>',
    })
    const current = await parseDocx(await bytes('Draft'))
    const revised = { name: 'other.docx', data: (await bytes('Final')).slice().buffer }
    expect(await compareDocxBytes(current, revised)).toMatchObject({ ok: true, changed: 1, identical: false })
    expect(await compareDocxBytes(current, revised, { compareFields: false })).toMatchObject({ ok: true, identical: true })
  })
  it('reports a header-only change in its named story when body text is identical', async () => {
    const blank = await parseDocx(await buildBlankDocx())
    const bytes = async (name: string) => saveDocx(blank, [
      { kind: 'generated', block: { type: 'paragraph', runs: [{ text: 'Same body' }] } },
    ], { headerFirst: { text: name }, titlePg: true })
    const revised = await bytes('Final copy')
    const result = await compareDocxBytes(await parseDocx(await bytes('Draft copy')), {
      name: 'other.docx', data: revised.slice().buffer,
    })
    expect(result).toMatchObject({ ok: true, identical: false, changed: 1, entries: [
      { kind: 'same' },
      { kind: 'changed', left: 'Draft copy', right: 'Final copy', story: { sectionIndex: 0, kind: 'header', variant: 'first' } },
    ] })
  })
  it('shows changed values from a header table in the comparison pane', async () => {
    const fixture = (amount: string) => buildDocx({
      bodyXml: '<w:p/>',
      sectPrExtra: '<w:headerReference w:type="default" r:id="header"/>',
      extraRels: '<Relationship Id="header" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
      extraParts: [{
        path: 'word/header1.xml',
        contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
        xml: '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tbl><w:tr>' +
          ['Total', amount].map(value => '<w:tc><w:p><w:r><w:t>' + value + '</w:t></w:r></w:p></w:tc>').join('') +
          '</w:tr></w:tbl></w:hdr>',
      }],
    })
    const [original, revised] = await Promise.all([fixture('120'), fixture('150')])
    const result = await compareDocxBytes(await parseDocx(original), { name: 'table.docx', data: revised.slice().buffer })
    expect(result).toMatchObject({ ok: true, identical: false, changed: 1 })
    if (!result.ok) throw new Error(result.message)
    expect(result.entries.find(entry => entry.kind === 'changed')).toMatchObject({
      left: 'Total\t120', right: 'Total\t150', story: { sectionIndex: 0, kind: 'header' },
    })
  })

  it('parses bounded staged bytes and returns deterministic panel state and counts', async () => {
    const current = await parseDocx(
      await buildDocx({
        bodyXml:
          '<w:p><w:r><w:t>Title</w:t></w:r></w:p><w:p><w:r><w:t>Old</w:t></w:r></w:p>',
      }),
    )
    const other = await buildDocx({
      bodyXml:
        '<w:p><w:r><w:t>Title</w:t></w:r></w:p><w:p><w:r><w:t>New</w:t></w:r></w:p>',
    })
    const result = await compareDocxBytes(current.blocks, {
      name: 'other.docx',
      data: other.buffer.slice(other.byteOffset, other.byteOffset + other.byteLength),
    })
    expect(result).toMatchObject({
      ok: true,
      otherName: 'other.docx',
      added: 0,
      removed: 0,
      changed: 1,
      identical: false,
    })
    if (!result.ok) throw new Error(result.message)
    expect(result.entries).toMatchObject([
      { kind: 'same', left: 'Title', right: 'Title' },
      { kind: 'changed', left: 'Old', right: 'New' },
    ])
  })
})
