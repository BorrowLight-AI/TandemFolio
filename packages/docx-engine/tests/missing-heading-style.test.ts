// Modified by TandemFolio contributors for the native DOCX heading save path.
import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { parseDocx, saveDocx } from '../src'
import { buildDocx } from './helpers/build-docx'

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
it.each(['missing', 'self-closing', 'localized'] as const)(
  'saves a heading with a %s styles part',
  async (kind) => {
    const defined =
      '<w:style w:type="paragraph" w:styleId="Titre2"><w:name w:val="heading 2"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style>'
    const zip = await JSZip.loadAsync(
      await buildDocx({
        bodyXml: '<w:p/>',
        stylesXml:
          kind === 'localized'
            ? `<w:styles xmlns:w="${ns}">${defined}</w:styles>`
            : `<w:styles xmlns:w="${ns}" />`,
      }),
    )
    if (kind === 'missing') {
      zip.remove('word/styles.xml')
      for (const path of ['[Content_Types].xml', 'word/_rels/document.xml.rels']) {
        const xml = await zip.file(path)!.async('string')
        zip.file(
          path,
          xml.replace(
            /<(?:Override|Relationship)\b[^>]*(?:styles\.xml|wordprocessingml\.styles\+xml)[^>]*\/>/g,
            '',
          ),
        )
      }
    }
    const doc = await parseDocx(await zip.generateAsync({ type: 'uint8array' }))
    const saved = await saveDocx(doc, [
      { kind: 'generated', block: { type: 'heading', level: 2, runs: [{ text: 'A heading' }] } },
    ])
    const reopened = await parseDocx(saved)
    expect(reopened.blocks[0]).toMatchObject({ type: 'heading', level: 2 })
    const out = await JSZip.loadAsync(saved)
    const styles = await out.file('word/styles.xml')!.async('string')
    expect(styles).toContain(kind === 'localized' ? defined : '<w:outlineLvl w:val="1"')
    if (kind === 'missing') {
      expect(await out.file('word/_rels/document.xml.rels')!.async('string')).toContain('/styles"')
      expect(await out.file('[Content_Types].xml')!.async('string')).toContain(
        'wordprocessingml.styles+xml',
      )
    }
  },
)
