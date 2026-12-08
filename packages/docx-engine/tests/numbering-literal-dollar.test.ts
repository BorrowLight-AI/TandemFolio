// Modified by TandemFolio contributors for native DOCX editing and round-trip fidelity.
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { parseDocx, saveDocx } from '../src'
import { buildDocx } from './helpers/build-docx'
import { packageXmlProblems } from './helpers/strict-xml'

describe('literal labels in a numbering part without existing numbering instances', () => {
  it.each(['$$%1', '$$$$%1', '$&%1', '$`%1', "$'%1", '%1.'])(
    'preserves %s through save and reopen',
    async (lvlText) => {
      const original = await JSZip.loadAsync(
        await buildDocx({
          bodyXml: '<w:p><w:r><w:t>Unchanged body</w:t></w:r></w:p>',
          withNumbering: true,
        }),
      )
      original.file(
        'word/numbering.xml',
        '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:numbering>',
      )
      const bytes = await original.generateAsync({ type: 'uint8array' })
      const saved = await saveDocx(await parseDocx(bytes), [{ kind: 'original', docxIndex: 0 }], {
        numbering: {
          newDefs: [
            {
              numId: '77',
              kind: 'ordered',
              levels: [{ numFmt: 'decimal', lvlText, indentLeft: 720 }],
            },
          ],
        },
      })
      expect(await packageXmlProblems(saved)).toEqual([])
      const reopened = await parseDocx(saved)
      expect(reopened.numbering.get('77')?.levels[0]?.lvlText).toBe(lvlText)
    },
  )
})
