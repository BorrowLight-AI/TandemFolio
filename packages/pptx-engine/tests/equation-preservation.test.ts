// Modified by TandemFolio contributors.
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { addElement, createBlankPptx, openPptx, savePptx } from '../src/index'
import type { TextElement } from '../src/types'

const math =
  '<a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">' +
  '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">' +
  '<m:f><m:num><m:r><m:t>x</m:t></m:r></m:num><m:den><m:r><m:t>y</m:t></m:r></m:den></m:f>' +
  '</m:oMath></a14:m>'
const wrapped =
  '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
  '<mc:Choice Requires="a14">' +
  math +
  '</mc:Choice>' +
  '<mc:Fallback><a:r><a:t>x/y</a:t></a:r></mc:Fallback></mc:AlternateContent>'

describe('equation preservation', () => {
  it.each([math, wrapped])(
    'keeps equation bytes while editing neighboring text and rebuilding paragraphs',
    async (block) => {
      const initial = await openPptx(await createBlankPptx())
      addElement(initial.deck.slides[0]!, {
        kind: 'textbox',
        offset: { x: 0, y: 0, cx: 100, cy: 100 },
        paragraphs: [{ runs: [{ text: 'Before' }, { text: 'After' }] }],
      })
      const saved = await JSZip.loadAsync(await savePptx(initial))
      const path = initial.deck.slides[0]!.path
      const xml = (await saved.file(path)!.async('string')).replace(
        '</a:r>',
        () => '</a:r>' + block,
      )
      saved.file(path, xml)
      const reopened = await openPptx(await saved.generateAsync({ type: 'uint8array' }))
      const text = reopened.deck.slides[0]!.elements[0] as TextElement
      const paragraph = text.text!.paragraphs[0]!
      expect(paragraph.runs.map((r) => r.text)).toEqual(['Before', 'x/y', 'After'])
      paragraph.runs[2]!.text = 'Edited'
      text.text!.paragraphs.push({ runs: [{ text: 'Next paragraph' }] })
      text.dirty = true
      const edited = await openPptx(await savePptx(reopened))
      expect(edited.archive.readText(path)).toContain(block)
      const paragraphs = (edited.deck.slides[0]!.elements[0] as TextElement).text!.paragraphs
      expect(paragraphs[0]!.runs.at(-1)?.text).toBe('Edited')
      expect(paragraphs[1]!.runs[0]?.text).toBe('Next paragraph')
      const editedShape = edited.deck.slides[0]!.elements[0] as TextElement
      paragraphs[0]!.runs.splice(1, 1)
      editedShape.dirty = true
      const afterDelete = await openPptx(await savePptx(edited))
      expect(afterDelete.archive.readText(path)).not.toContain('<a14:m')
    },
  )
})
