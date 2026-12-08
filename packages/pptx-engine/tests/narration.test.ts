// Modified by TandemFolio contributors for mounted narration and native playback.
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { clearNarration, duplicateSlide } from '../src/index'
import {
  addElement,
  addNarration,
  createBlankPptx,
  elementSpid,
  getShowPlayback,
  getSlideAdvanceTime,
  getSlideAnimations,
  narrationSpids,
  openPptx,
  savePptx,
  setShowNarration,
  setSlideAdvanceTime,
  setSlideAnimations,
} from '../src/index'
import { narrationWav } from './fixtures/narration-audio'

describe('PowerPoint slide narration', () => {
  it('replaces a copied recording, then clears its source without removing the new media or leaving playback targets', async () => {
    const deck = await openPptx(await createBlankPptx())
    addNarration(deck, 0, { bytes: narrationWav(100), ext: 'wav', durationMs: 100 })
    const copy = duplicateSlide(deck, 0)!
    const original = deck.deck.slides[0]!
    original.bodySuffix = original.bodySuffix.replace(/spid="(\d+)"/g, "spid='$1'")
    original.elements.forEach((el) => {
      el.anchor.originalXml = el.anchor.originalXml.replace(
        /(<p:cNvPr\b[^>]*?)id="(\d+)"/,
        "$1id='$2'",
      )
    })
    expect(narrationSpids(copy)).toHaveLength(1)
    expect(
      addNarration(deck, 1, { bytes: narrationWav(230), ext: 'wav', durationMs: 230 }),
    ).toBeTruthy()
    expect(clearNarration(deck, 0)).toBe(1)
    const saved = await openPptx(await savePptx(deck))
    expect(saved.deck.slides[0]!.bodySuffix).not.toContain('isNarration')
    expect(narrationSpids(saved.deck.slides[1]!)).toHaveLength(1)
    const wavs = [...saved.archive.entries.keys()].filter((path) => path.endsWith('.wav'))
    expect(wavs).toHaveLength(1)
    expect(Buffer.from(saved.archive.readBytes(wavs[0]!)!)).toEqual(narrationWav(230))
  })

  it('records into timing that contains only a build list, preserving the existing build', async () => {
    const deck = await openPptx(await createBlankPptx())
    const slide = deck.deck.slides[0]!
    const shape = addElement(slide, { kind: 'rect', offset: { x: 0, y: 0, cx: 400, cy: 500 } })!
    const build =
      '<p:bldLst><p:bldP spid="' + elementSpid(shape) + '" grpId="1" build="p"/></p:bldLst>'
    slide.bodySuffix = slide.bodySuffix.replace(
      '</p:sld>',
      '<p:timing>' + build + '</p:timing></p:sld>',
    )
    const added = addNarration(deck, 0, { bytes: narrationWav(100), ext: 'wav', durationMs: 100 })
    expect(added?.slide.bodySuffix).toContain(build)
    const xml = (await openPptx(await savePptx(deck))).deck.slides[0]!.bodySuffix
    expect(xml).toContain('isNarration="1"')
    expect(xml.indexOf('<p:tnLst>')).toBeLessThan(xml.indexOf('<p:bldLst>'))
  })

  it('reads show preferences without creating a part and updates existing flags without changing custom show properties', async () => {
    const deck = await openPptx(await createBlankPptx())
    expect(getShowPlayback(deck)).toEqual({ showNarration: true, useTimings: true })
    expect(deck.archive.has('ppt/presProps.xml')).toBe(false)
    setShowNarration(deck)
    const path = 'ppt/presProps.xml'
    const original = deck.archive
      .readText(path)!
      .replace(
        /<p:showPr[^>]+\/>/,
        "<p:showPr loop='1' useTimings='0' showNarration='false'><p:sldAll/></p:showPr>",
      )
    deck.archive.entries.set(path, Buffer.from(original))
    expect(getShowPlayback(deck)).toEqual({ showNarration: false, useTimings: false })
    setShowNarration(deck)
    const props = deck.archive.readText(path)!
    expect(props.match(/showNarration=/g)).toHaveLength(1)
    expect(props.match(/useTimings=/g)).toHaveLength(1)
    expect(props).toContain("loop='1'")
    expect(props).toContain('<p:sldAll/>')
    expect(getShowPlayback(deck)).toEqual({ showNarration: true, useTimings: true })
  })

  it('keeps narration separate from visual animations when the author records and edits in either order', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const shape = addElement(slide, { kind: 'rect', offset: { x: 0, y: 0, cx: 400, cy: 500 } })!
    const fade = {
      spid: elementSpid(shape)!,
      effect: 'fade' as const,
      trigger: 'onClick' as const,
      durationMs: 600,
      delayMs: 150,
    }
    setSlideAnimations(slide, [fade])
    slide.bodySuffix = slide.bodySuffix.replace('presetSubtype="0"', 'presetSubtype="71"')
    const recorded = addNarration(opened, 0, {
      bytes: narrationWav(420),
      ext: 'wav',
      durationMs: 420,
    })!.slide
    expect(recorded.bodySuffix).toContain('presetSubtype="71"')
    expect(getSlideAnimations(recorded)).toEqual([fade])
    setSlideAnimations(recorded, [])
    const saved = await openPptx(await savePptx(opened))
    const restored = saved.deck.slides[0]!
    expect(getSlideAnimations(restored)).toEqual([])
    expect(narrationSpids(restored)).toHaveLength(1)
    expect(restored.bodySuffix.match(/cmd="playFrom\(0\.0\)"/g)).toHaveLength(1)
  })

  it('saves the recorded audio, its start-of-slide playback and advance time in the native package', async () => {
    const opened = await openPptx(await createBlankPptx())
    const bytes = narrationWav(350)
    const added = addNarration(opened, 0, { bytes, ext: 'wav', durationMs: 350 })
    expect(added).toBeTruthy()
    setSlideAdvanceTime(added!.slide, 500)
    setShowNarration(opened)
    const saved = await savePptx(opened)
    const reopened = await openPptx(saved)
    const slide = reopened.deck.slides[0]!
    const [spid] = narrationSpids(slide)
    expect(spid).toBeGreaterThan(0)
    const picture = slide.elements.find((el) => elementSpid(el) === spid)
    if (picture?.type !== 'picture' || !picture.media?.target)
      throw new Error('Expected recorded slide audio')
    expect(picture.media.kind).toBe('audio')
    expect(Buffer.from(reopened.archive.readBytes(picture.media.target)!)).toEqual(bytes)
    expect(getSlideAdvanceTime(slide)).toBe(500)
    const zip = await JSZip.loadAsync(saved)
    const xml = await zip.file(slide.path)!.async('string')
    expect(xml).toContain('<p:audio isNarration="1"><p:cMediaNode showWhenStopped="0"')
    expect(xml).toContain('cmd="playFrom(0.0)"')
    expect(await zip.file('ppt/presProps.xml')!.async('string')).toMatch(
      /<p:showPr[^>]*showNarration="1"[^>]*useTimings="1"/,
    )
    expect(await zip.file('[Content_Types].xml')!.async('string')).toContain('audio/wav')
    expect(await zip.file('ppt/_rels/presentation.xml.rels')!.async('string')).toContain(
      'Target="presProps.xml"',
    )
  })
})
