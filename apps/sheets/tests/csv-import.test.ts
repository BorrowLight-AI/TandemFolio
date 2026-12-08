// Modified by TandemFolio contributors: preserve imported CSV values in the browser editor.
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'

import {
  blankXlsxBuffer,
  buildWorksheetXml,
  csvToXlsxBuffer,
  decodeCsvBuffer,
  isNumericCell,
  parseCsv,
  sniffDelimiter,
} from '../src/gateway/csv-import'

describe('decodeCsvBuffer', () => {
  const rows = '城市,人口\n东京,37\n'
  const jp = '都市,人口\n東京,37\n'

  it('reads UTF-8 with and without a BOM', () => {
    expect(decodeCsvBuffer(Buffer.from(rows, 'utf8'))).toBe(rows)
    expect(
      decodeCsvBuffer(Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), Buffer.from(rows, 'utf8')])),
    ).toBe(rows)
  })

  it('reads UTF-16 in both byte orders', () => {
    expect(decodeCsvBuffer(Buffer.from(`\uFEFF${rows}`, 'utf16le'))).toBe(rows)
    const be = Buffer.from(`\uFEFF${rows}`, 'utf16le').swap16()
    expect(decodeCsvBuffer(be)).toBe(rows)
  })

  it('falls back to the legacy charset Excel actually writes', () => {
    expect(decodeCsvBuffer(gbkBytes(rows))).toBe(rows)
    expect(decodeCsvBuffer(shiftJisBytes(jp), 'shift_jis')).toBe(jp)
  })

  it('uses the preferred charset to break GBK/Shift_JIS ties', () => {
    // these bytes decode to plausible CJK under both, so the UI language decides
    expect(decodeCsvBuffer(shiftJisBytes(jp))).not.toBe(jp)
    expect(decodeCsvBuffer(gbkBytes(rows), 'gb18030')).toBe(rows)
  })

  it('keeps plain ASCII untouched', () => {
    expect(decodeCsvBuffer(Buffer.from('a,b\n1,2\n', 'utf8'))).toBe('a,b\n1,2\n')
  })
})

/** encodes via the platform decoder tables by round-tripping every code point */
function encodeWith(text: string, charset: string): Buffer {
  // Node has no legacy encoder, so build the byte string from a known mapping by
  // brute-forcing each character against the decoder.
  const out: number[] = []
  const decoder = new TextDecoder(charset)
  for (const character of text) {
    if (character.codePointAt(0)! < 0x80) {
      out.push(character.codePointAt(0)!)
      continue
    }
    let found = false
    for (let lead = 0x81; lead <= 0xfe && !found; lead += 1) {
      for (let trail = 0x40; trail <= 0xfe && !found; trail += 1) {
        if (decoder.decode(new Uint8Array([lead, trail])) === character) {
          out.push(lead, trail)
          found = true
        }
      }
    }
    if (!found) throw new Error(`cannot encode ${character} in ${charset}`)
  }
  return Buffer.from(out)
}

const gbkBytes = (text: string): Buffer => encodeWith(text, 'gb18030')
const shiftJisBytes = (text: string): Buffer => encodeWith(text, 'shift_jis')

describe('parseCsv', () => {
  it('handles quotes, embedded delimiters, escaped quotes, and CRLF', () => {
    const rows = parseCsv('a,"b,1","say ""hi""",c\r\nd,,e,')
    expect(rows).toEqual([
      ['a', 'b,1', 'say "hi"', 'c'],
      ['d', '', 'e', ''],
    ])
  })

  it('keeps newlines inside quoted fields and strips the BOM', () => {
    const rows = parseCsv('﻿name,note\nx,"line1\nline2"')
    expect(rows).toEqual([
      ['name', 'note'],
      ['x', 'line1\nline2'],
    ])
  })

  it('sniffs semicolon and tab delimiters', () => {
    expect(sniffDelimiter('a;b;c\n1;2;3')).toBe(';')
    expect(sniffDelimiter('a\tb\tc\n1\t2\t3')).toBe('\t')
    expect(parseCsv('a;b\n1;2')).toEqual([
      ['a', 'b'],
      ['1', '2'],
    ])
  })

  it('drops the trailing empty row from a final newline', () => {
    expect(parseCsv('a,b\n1,2\n')).toEqual([
      ['a', 'b'],
      ['1', '2'],
    ])
  })
})

describe('isNumericCell', () => {
  it('accepts plain decimals and scientific notation', () => {
    for (const value of ['0', '42', '-3.5', '1e3', '0.5']) {
      expect(isNumericCell(value), value).toBe(true)
    }
  })

  it('keeps codes, dates, and padded numbers as text', () => {
    for (const value of ['007', '2025-06-01', '1,234', '+86', '', ' 5']) {
      expect(isNumericCell(value), value).toBe(false)
    }
  })
})

describe('csvToXlsxBuffer', () => {
  it('keeps long CSV identifiers as text and decimal shortcuts numeric in the saved worksheet', async () => {
    const zip = await JSZip.loadAsync(
      await csvToXlsxBuffer('123456789012345,-1234567890123456,9007199254740993,.5,-.25,1.'),
    )
    const xml = await zip.file('xl/worksheets/sheet1.xml')!.async('text')
    expect(xml).toContain('<c r="A1"><v>123456789012345</v></c>')
    expect(xml).toContain(
      '<c r="B1" t="inlineStr"><is><t xml:space="preserve">-1234567890123456</t>',
    )
    expect(xml).toContain(
      '<c r="C1" t="inlineStr"><is><t xml:space="preserve">9007199254740993</t>',
    )
    expect(xml).toContain('<c r="D1"><v>.5</v></c>')
    expect(xml).toContain('<c r="E1"><v>-.25</v></c>')
    expect(xml).toContain('<c r="F1"><v>1.</v></c>')
  })

  it('produces a workbook whose sheet carries typed cells', async () => {
    const buffer = await csvToXlsxBuffer('Item,Qty\n"A, large",007\nB,42')
    const zip = await JSZip.loadAsync(buffer)
    const sheet = await zip.file('xl/worksheets/sheet1.xml')?.async('text')
    expect(sheet).toContain(
      '<c r="A2" t="inlineStr"><is><t xml:space="preserve">A, large</t></is></c>',
    )
    expect(sheet).toContain('<c r="B2" t="inlineStr"><is><t xml:space="preserve">007</t></is></c>')
    expect(sheet).toContain('<c r="B3"><v>42</v></c>')
    expect(await zip.file('xl/workbook.xml')?.async('text')).toContain('<sheet name="Sheet1"')
  })

  it('rejects an empty file and escapes XML metacharacters', async () => {
    await expect(csvToXlsxBuffer('')).rejects.toThrow('no data rows')
    expect(buildWorksheetXml([['<b>&"']])).toContain('&lt;b&gt;&amp;&quot;')
  })
})

describe('blankXlsxBuffer', () => {
  it('produces an editable one-sheet workbook with styles and an Office theme', async () => {
    const zip = await JSZip.loadAsync(await blankXlsxBuffer())
    expect(await zip.file('xl/workbook.xml')?.async('text')).toContain('<sheet name="Sheet1"')
    const sheet = await zip.file('xl/worksheets/sheet1.xml')?.async('text')
    expect(sheet).toContain('<dimension ref="A1:A1"/><sheetData></sheetData>')
    expect(await zip.file('xl/styles.xml')?.async('text')).toContain('<cellXfs count="1">')
    expect(await zip.file('xl/theme/theme1.xml')?.async('text')).toContain(
      '<a:clrScheme name="Office">',
    )
    const relationships = await zip.file('xl/_rels/workbook.xml.rels')?.async('text')
    expect(relationships).toContain('relationships/styles')
    expect(relationships).toContain('relationships/theme')
  })
})


it('imports a quoted empty cell, preserving final quoted rows and ignoring bare trailing newlines', async () => {
  for (const input of ['""', '""\n', '""\r\n\n']) expect(parseCsv(input)).toEqual([['']])
  expect(parseCsv('a\n\n""\n\n')).toEqual([['a'], [''], ['']])
  const zip = await JSZip.loadAsync(await csvToXlsxBuffer('a\n""\n'))
  expect(await zip.file('xl/worksheets/sheet1.xml')!.async('string')).toContain('<dimension ref="A1:A2"/>')
  await expect(csvToXlsxBuffer('\n')).rejects.toThrow('no data')
})

it('imports multiline quoted fields, explicit Excel separators and BOM-less UTF-16', () => {
  expect(parseCsv('head;tail\n"a\r\n,,,,,,""x""";b')).toEqual([['head', 'tail'], ['a\n,,,,,,"x"', 'b']])
  expect(parseCsv('sep=|\r\nname|value\r\nA|10')).toEqual([['name', 'value'], ['A', '10']])
  const text = '项目,总数\n北京,32'
  const bytes = Buffer.from(text, 'utf16le')
  expect(decodeCsvBuffer(bytes)).toBe(text)
  expect(decodeCsvBuffer(Buffer.from(bytes).swap16())).toBe(text)
})

it('retains one-column prose and recognises a semicolon table below a title', async () => {
  for (const [input, width] of [
    ['Title\nHello; world\nAnother note', 'A'], ['Title\nA;B\nC;D', 'B'],
  ] as const) {
    const zip = await JSZip.loadAsync(await csvToXlsxBuffer(input))
    expect(await zip.file('xl/worksheets/sheet1.xml')!.async('string')).toContain('ref="A1:' + width + '3"')
  }
})
