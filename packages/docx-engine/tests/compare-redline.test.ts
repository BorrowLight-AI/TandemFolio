// Modified by TandemFolio contributors for native DOCX editing and round-trip fidelity.
import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { compareDocuments, parseDocx } from '../src/index'
import {
  buildDocx,
  CHART_PARAGRAPH_XML,
  IMAGE_PARAGRAPH_XML,
  TINY_PNG_BASE64,
} from './helpers/build-docx'

it('can leave comments out of an independent redline without orphaning their ranges or changing the source', async () => {
  const original = await parseDocx(await buildDocx({ bodyXml: '<w:p><w:r><w:t>Budget</w:t></w:r></w:p>' }))
  const revised = await parseDocx(await buildDocx({
    bodyXml: '<w:p><w:commentRangeStart w:id="4"/><w:r><w:t>Budget</w:t></w:r><w:commentRangeEnd w:id="4"/><w:r><w:commentReference w:id="4"/></w:r></w:p>',
    extraRels: '<Relationship Id="comments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>',
    extraParts: [{
      path: 'word/comments.xml',
      contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml',
      xml: '<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:comment w:id="4" w:author="Lee"><w:p><w:r><w:t>Verify</w:t></w:r></w:p></w:comment></w:comments>',
    }],
  }))
  const withComments = await compareDocuments(original, revised)
  expect((await parseDocx(withComments.bytes)).comments).toHaveLength(1)
  const result = await compareDocuments(original, revised, { compareComments: false })
  const reopened = await parseDocx(result.bytes)
  expect(reopened.comments).toEqual([])
  expect(reopened.internal.documentXml).not.toMatch(/<w:comment(?:RangeStart|RangeEnd|Reference)\b/)
  expect(revised.comments).toHaveLength(1)
})

it('compares a Chinese paragraph at character level without splitting an emoji grapheme', async () => {
  const version = async (text: string) => parseDocx(await buildDocx({
    bodyXml: '<w:p><w:r><w:t>' + text + '</w:t></w:r></w:p>',
  }))
  const { bytes } = await compareDocuments(await version('预算👩‍💻已核'), await version('预算👩‍🔬已核'), { granularity: 'char' })
  const blocks = (await parseDocx(bytes)).blocks.filter(block => !block.hidden)
  expect(blocks).toHaveLength(1)
  expect(blocks[0]!.runs!.filter(r => r.del).map(r => r.text)).toEqual(['👩‍💻'])
  expect(blocks[0]!.runs!.filter(r => r.ins).map(r => r.text)).toEqual(['👩‍🔬'])
})

it('can compare the field code when the displayed value is unchanged, independently of neighboring text', async () => {
  const version = async (name: string, text: string) => parseDocx(await buildDocx({
    bodyXml: '<w:p><w:r><w:t>Schedule</w:t></w:r><w:fldSimple w:instr=" REF ' + name + ' "><w:r><w:t>3</w:t></w:r></w:fldSimple><w:r><w:t>' + text + '</w:t></w:r></w:p>',
  }))
  const original = await version('OldSection', ' is attached')
  const revised = await version('NewSection', ' is enclosed')
  const compared = await compareDocuments(original, revised, { compareFields: true })
  const tracked = (await parseDocx(compared.bytes)).internal.documentXml
  expect(tracked).toMatch(/<w:delInstrText[^>]*> REF OldSection /)
  expect(tracked).toMatch(/<w:instrText[^>]*> REF NewSection /)
  const ignored = await compareDocuments(original, revised, { compareFields: false })
  const xml = (await parseDocx(ignored.bytes)).internal.documentXml
  expect(xml).toContain('w:instr=" REF NewSection "')
  expect(xml).not.toContain('OldSection')
  expect(xml).toContain('<w:delText')
  expect(xml).toContain('enclosed')
})

it('keeps revised whitespace around a real edit when whitespace changes are ignored', async () => {
  const version = async (text: string) => parseDocx(await buildDocx({
    bodyXml: '<w:p><w:r><w:t xml:space="preserve">' + text + '</w:t></w:r></w:p>',
  }))
  const { bytes } = await compareDocuments(await version('Buy the car'), await version('  Buy the van  '), { ignore: ['whitespace'] })
  const runs = (await parseDocx(bytes)).blocks.flatMap(b => b.runs ?? [])
  expect(runs.filter(r => !r.del).map(r => r.text).join('')).toBe('  Buy the van  ')
  expect(runs.filter(r => r.ins).map(r => r.text)).toEqual(['van'])
})

it('finds a passage moved between Chinese paragraphs without space-delimited words', async () => {
  const phrase = '请仔细核对所有发票。'
  const p = '会计部门已经查阅了上个月所有账目，'
  const q = '财务部门正在准备下一季度的年度预算，'
  const version = async (lines: string[]) => parseDocx(await buildDocx({
    bodyXml: lines.map(t => '<w:p><w:r><w:t>' + t + '</w:t></w:r></w:p>').join(''),
  }))
  const [a, b] = await Promise.all([version([p + phrase, q]), version([p, q + phrase])])
  const result = await compareDocuments(a, b)
  expect(result.summary.moves).toBe(1)
  const runs = (await parseDocx(result.bytes)).blocks.flatMap(b => b.runs ?? [])
  expect(runs.filter(r => r.ins?.move).map(r => r.text).join('')).toBe(phrase)
  expect(runs.filter(r => r.del?.move).map(r => r.text).join('')).toBe(phrase)
})

it('matches renumbered footnotes by their body references when part entries are stored in a different order', async () => {
  const uri = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  const version = async (revised: boolean) => {
    const ids = revised ? [7, 3] : [3, 7]
    const notes = ['First citation', revised ? 'Final reference' : 'Draft reference'].map((text, i) =>
      '<w:footnote w:id="' + ids[i] + '"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>' + text + '</w:t></w:r></w:p></w:footnote>')
    return parseDocx(await buildDocx({
      bodyXml: ids.map((id, i) => '<w:p><w:r><w:t>Claim ' + i + '</w:t></w:r><w:r><w:footnoteReference w:id="' + id + '"/></w:r></w:p>').join(''),
      extraRels: '<Relationship Id="notes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>',
      extraParts: [{ path: 'word/footnotes.xml', contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
        xml: '<w:footnotes xmlns:w="' + uri + '">' + (revised ? notes.reverse() : notes).join('') + '</w:footnotes>' }],
    }))
  }
  const { bytes, summary } = await compareDocuments(await version(false), await version(true))
  expect(summary).toMatchObject({ insertions: 1, deletions: 1, changedParagraphs: 1 })
  const doc = await parseDocx(bytes)
  expect(doc.footnotes.find(n => n.id === '3')?.revisionXml).toContain('Draft')
  expect(doc.footnotes.find(n => n.id === '7')?.revisionXml).toBeUndefined()
  expect(doc.blocks.flatMap(b => b.runs?.filter(r => r.noteRef).map(r => r.noteRef!.id) ?? [])).toEqual(['7', '3'])
})

it('compares text beside a footnote anchor and lets the caller exclude the note body', async () => {
  const version = async (word: string) => parseDocx(await buildDocx({
    bodyXml: '<w:p><w:r><w:t>See the ' + word + ' source</w:t></w:r><w:r><w:footnoteReference w:id="4"/></w:r></w:p>',
    extraRels: '<Relationship Id="notes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>',
    extraParts: [{ path: 'word/footnotes.xml', contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
      xml: '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:id="4"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>Source ' + word + '</w:t></w:r></w:p></w:footnote></w:footnotes>' }],
  }))
  const [a, b] = await Promise.all([version('draft'), version('final')])
  for (const compareNotes of [false, true]) {
    const doc = await parseDocx((await compareDocuments(a, b, { compareNotes })).bytes)
    const runs = doc.blocks.flatMap(block => block.runs ?? [])
    expect(runs.filter(r => r.noteRef).map(r => r.noteRef!.id)).toEqual(['4'])
    expect(runs.filter(r => r.del).map(r => r.text)).toEqual(['draft'])
    expect(!!doc.footnotes[0]!.revisionXml).toBe(compareNotes)
  }
})

it('reopens an independent comparison with the old and new words tracked under the requested author', async () => {
  const draft = (text: string) =>
    buildDocx({ bodyXml: '<w:p><w:r><w:t>' + text + '</w:t></w:r></w:p>' })
  const original = await parseDocx(await draft('Pay the old price today'))
  const revised = await parseDocx(await draft('Pay the new price today'))
  const result = await compareDocuments(original, revised, { author: 'Reviewer' })
  const reopened = await parseDocx(result.bytes)
  const runs = reopened.blocks.flatMap((block) => block.runs ?? [])
  expect(
    runs
      .filter((run) => run.del?.author === 'Reviewer')
      .map((run) => run.text)
      .join('')
      .trim(),
  ).toBe('old')
  expect(
    runs
      .filter((run) => run.ins?.author === 'Reviewer')
      .map((run) => run.text)
      .join('')
      .trim(),
  ).toBe('new')
  expect(original.blocks[0]?.runs?.[0]?.text).toBe('Pay the old price today')
  expect(revised.blocks[0]?.runs?.[0]?.text).toBe('Pay the new price today')
})

it('places a wholly added paragraph revision on its paragraph mark so Word can reject the paragraph', async () => {
  const para = '<w:p><w:r><w:t>Anchor</w:t></w:r></w:p>'
  const original = await parseDocx(await buildDocx({ bodyXml: para }))
  const revised = await parseDocx(
    await buildDocx({ bodyXml: para + para.replace('Anchor', 'Added') }),
  )
  const reopened = await parseDocx((await compareDocuments(original, revised)).bytes)
  expect(reopened.internal.documentXml).toMatch(/<w:pPr><w:rPr><w:ins\b/)
  expect(reopened.internal.documentXml).not.toMatch(/<w:ins\b[^>]*>\s*<w:p>/)
})

it('keeps paragraph-mark formatting on an inserted paragraph when writing the tracked mark', async () => {
  const anchor = '<w:p><w:r><w:t>Anchor</w:t></w:r></w:p>'
  const marked = '<w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:t>New text</w:t></w:r></w:p>'
  const original = await parseDocx(await buildDocx({ bodyXml: anchor }))
  const revised = await parseDocx(await buildDocx({ bodyXml: anchor + marked }))
  const reopened = await parseDocx((await compareDocuments(original, revised)).bytes)
  expect(reopened.internal.documentXml).toMatch(/<w:p><w:pPr><w:rPr><w:ins[^>]*\/><w:b\/>/)
})

const anchor = '<w:p><w:r><w:t>Anchor</w:t></w:r></w:p>'

it('retargets a deleted inline picture to its original bytes and tracks its run and paragraph mark', async () => {
  const original = await parseDocx(
    await buildDocx({ bodyXml: anchor + IMAGE_PARAGRAPH_XML, withImage: true }),
  )
  const revised = await parseDocx(await buildDocx({ bodyXml: anchor }))
  const result = await compareDocuments(original, revised)
  const zip = await JSZip.loadAsync(result.bytes)
  const xml = await zip.file('word/document.xml')!.async('string')
  const rels = await zip.file('word/_rels/document.xml.rels')!.async('string')
  expect(xml).toMatch(
    /<w:pPr><w:rPr><w:del\b[^>]*\/><\/w:rPr><\/w:pPr><w:del\b[^>]*><w:r><w:drawing>/,
  )
  const id = xml.match(/<a:blip r:embed="([^"]+)"/)![1]!
  const target = rels.match(new RegExp('<Relationship Id="' + id + '"[^>]+Target="([^"]+)"'))![1]!
  expect(await zip.file('word/' + target)!.async('base64')).toBe(TINY_PNG_BASE64)
  expect(revised.blocks.find((block) => block.type === 'image')).toBeUndefined()
})

it('keeps a shared inline picture in place when editing words on both sides of it', async () => {
  const withCaption = (word: string) =>
    buildDocx({
      withImage: true,
      bodyXml: IMAGE_PARAGRAPH_XML.replace(
        '<w:p>',
        '<w:p><w:r><w:t>Caption ' + word + ' above</w:t></w:r>',
      ).replace('</w:p>', '<w:r><w:t>Caption ' + word + ' below</w:t></w:r></w:p>'),
    })
  const original = await parseDocx(await withCaption('old'))
  const revised = await parseDocx(await withCaption('new'))
  const result = await compareDocuments(original, revised)
  const reopened = await parseDocx(result.bytes)
  const xml = reopened.internal.documentXml
  expect(xml.match(/<w:drawing>/g)).toHaveLength(1)
  expect(xml.indexOf('above')).toBeLessThan(xml.indexOf('<w:drawing>'))
  expect(xml.indexOf('<w:drawing>')).toBeLessThan(xml.indexOf('below'))
  expect(
    reopened.blocks.flatMap((block) => block.runs ?? []).find((run) => run.image)?.image?.dataUrl,
  ).toBe('data:image/png;base64,' + TINY_PNG_BASE64)
})

it('rejects export before emitting an orphaned reference to an unsupported deleted chart', async () => {
  const original = await parseDocx(await buildDocx({ bodyXml: anchor + CHART_PARAGRAPH_XML }))
  const revised = await parseDocx(await buildDocx({ bodyXml: anchor }))
  await expect(compareDocuments(original, revised)).rejects.toThrow(/unsupported/i)
})

it('tracks both pictures when two packages reuse the same relationship ID for different bytes', async () => {
  const original = await parseDocx(
    await buildDocx({ bodyXml: IMAGE_PARAGRAPH_XML, withImage: true }),
  )
  const secondPng =
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jWTsAAAAASUVORK5CYII='
  const revised = await parseDocx(
    await buildDocx({
      bodyXml: IMAGE_PARAGRAPH_XML,
      withImage: true,
      binaryParts: [
        {
          path: 'word/media/image1.png',
          base64: secondPng,
          extension: 'png',
          contentType: 'image/png',
        },
      ],
    }),
  )
  const compared = await compareDocuments(original, revised)
  const zip = await JSZip.loadAsync(compared.bytes)
  const xml = await zip.file('word/document.xml')!.async('string')
  const rels = await zip.file('word/_rels/document.xml.rels')!.async('string')
  const ids = [...xml.matchAll(/<a:blip r:embed="([^"]+)"/g)].map((match) => match[1])
  expect(new Set(ids).size).toBe(2)
  const pictures = await Promise.all(
    ids.map((id) => {
      const path = rels.match(new RegExp('<Relationship Id="' + id + '"[^>]+Target="([^"]+)"'))![1]
      return zip.file('word/' + path)!.async('base64')
    }),
  )
  expect(pictures).toEqual([TINY_PNG_BASE64, secondPng])
  expect(compared.summary).toMatchObject({ deletions: 1, insertions: 1 })
})

it('rejects a changed paragraph with a note reference that the text diff cannot preserve', async () => {
  const withNote = (word: string) =>
    buildDocx({
      bodyXml:
        '<w:p><w:r><w:t>Compare the ' +
        word +
        ' text</w:t></w:r><w:r><w:footnoteReference w:id="3"/></w:r></w:p>',
    })
  const original = await parseDocx(await withNote('old'))
  const revised = await parseDocx(await withNote('new'))
  await expect(compareDocuments(original, revised)).rejects.toThrow(/unsupported/i)
})

it('aligns edited paragraphs using the same ignored case and spacing as its word diff', async () => {
  const para = (text: string) =>
    buildDocx({ bodyXml: '<w:p><w:r><w:t>' + text + '</w:t></w:r></w:p>' })
  const left = await parseDocx(await para('ALPHA BETA GAMMA DELTA old'))
  const right = await parseDocx(await para('alpha  beta gamma delta new'))
  const result = await compareDocuments(left, right, { ignore: ['case', 'whitespace'] })
  expect(result.summary).toMatchObject({
    changedParagraphs: 1,
    insertedParagraphs: 0,
    deletedParagraphs: 0,
  })
  const reopened = await parseDocx(result.bytes)
  expect(
    reopened.blocks
      .flatMap((block) => block.runs ?? [])
      .filter((run) => run.del)
      .map((run) => run.text)
      .join(''),
  ).toBe('old')
})

it('compares identical hyperlink XML by destination and remaps the old link into the redline package', async () => {
  const draft = (target: string) =>
    buildDocx({
      bodyXml:
        '<w:p><w:r><w:t>See </w:t></w:r><w:hyperlink r:id="rId10" w:anchor="part"><w:r><w:t>the guide</w:t></w:r></w:hyperlink></w:p>',
      extraRels:
        '<Relationship Id="rId10" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="' +
        target +
        '" TargetMode="External"/>',
    })
  const original = await parseDocx(await draft('https://example.com/old'))
  const revised = await parseDocx(await draft('https://example.com/new'))
  const compared = await compareDocuments(original, revised)
  const restored = await parseDocx(compared.bytes)
  const runs = restored.blocks.flatMap((block) => block.runs ?? [])
  expect(runs.filter((run) => run.del && run.link).map((run) => run.link!.href)).toContain(
    'https://example.com/old#part',
  )
  expect(runs.filter((run) => run.ins && run.link).map((run) => run.link!.href)).toContain(
    'https://example.com/new#part',
  )
  expect(runs.filter((run) => run.link).every((run) => run.link?.anchor === 'part')).toBe(true)
  expect(compared.summary.changedParagraphs).toBe(1)
})
