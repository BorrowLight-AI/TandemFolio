// Modified by TandemFolio contributors.
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  createBlankPptx,
  deleteSlide,
  duplicateSlide,
  insertSlideWithLayout,
  listSlideLayouts,
  openPptx,
  savePptx,
} from '../src/index'

describe('slide IDs and order in imported decks', () => {
  it.each(['duplicate', 'use layout'] as const)(
    'can %s, save and delete slides with single-quoted IDs at the ceiling',
    async (method) => {
      const seed = await openPptx(await createBlankPptx())
      duplicateSlide(seed, 0)
      const zip = await JSZip.loadAsync(await savePptx(seed))
      const pres = await zip.file('ppt/presentation.xml')!.async('string')
      let i = 0
      zip.file(
        'ppt/presentation.xml',
        pres.replace(/<p:sldId\s[^>]*\/>/g, (tag) =>
          tag
            .replace(/\sid="\d+"/, () => ` id='${i++ === 0 ? 256 : 2147483647}'`)
            .replace(/r:id="([^"]+)"/, "r:id='$1'"),
        ),
      )
      const deck = await openPptx(await zip.generateAsync({ type: 'uint8array' }))
      const first = deck.deck.slides[0]!.path
      const last = deck.deck.slides[1]!.path
      const inserted =
        method === 'duplicate'
          ? duplicateSlide(deck, 0)
          : insertSlideWithLayout(deck, 0, listSlideLayouts(deck.archive)[0]!.path)
      expect(inserted).toBeTruthy()
      let reopened = await openPptx(await savePptx(deck))
      expect(reopened.deck.slides.map((slide) => slide.path)).toEqual([first, inserted!.path, last])
      expect(reopened.archive.readText('ppt/presentation.xml')).toContain('<p:sldId id="257"')
      expect(deleteSlide(reopened, 0)).toBe(true)
      reopened = await openPptx(await savePptx(reopened))
      expect(reopened.deck.slides.map((slide) => slide.path)).toEqual([inserted!.path, last])
    },
  )
})
