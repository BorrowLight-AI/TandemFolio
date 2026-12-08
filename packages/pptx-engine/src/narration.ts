// Modified by TandemFolio contributors for browser-owned recording and playback.
/**
 * Recorded narration (Slide Show > Record), stored the way PowerPoint stores it so PowerPoint
 * plays it back too: per slide, an audio picture in the bottom-right corner that starts with the
 * slide, under a `<p:audio isNarration="1">` media node whose `showWhenStopped="0"` hides it
 * during the show, and presProps' `<p:showPr showNarration="1">` for the whole deck.
 */
import { elementSpid, narrationTargets, withNarrationPlayback } from './animation'
import type { OpenedPptx } from './index'
import { deleteElement } from './insert'
import { addMedia } from './media-insert'
import { addContentTypeOverride, appendRelationship } from './notes'
import type { Slide } from './types'
import { resolveTarget } from './zip'

const PRES_PATH = 'ppt/presentation.xml'
const PRES_PROPS_REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps'
const PRES_PROPS_CT = 'application/vnd.openxmlformats-officedocument.presentationml.presProps+xml'
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
/** The size PowerPoint gives a recorded narration's icon: a third of an inch. */
const NARRATION_ICON_EMU = 304800
export const NARRATION_NAME = 'Narration'

/** Read a PCM WAV's duration from frames, including files with extra RIFF chunks. */
export function wavDurationMs(bytes: Uint8Array): number | null {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const fourCC = (i: number) => String.fromCharCode(...bytes.subarray(i, i + 4))
  if (bytes.length < 12 || fourCC(0) !== 'RIFF' || fourCC(8) !== 'WAVE') return null
  const end = view.getUint32(4, true) + 8
  if (end !== bytes.length) return null
  let sampleRate = 0
  let blockAlign = 0
  let dataSize = 0
  for (let i = 12; i < end;) {
    if (i + 8 > end) return null
    const size = view.getUint32(i + 4, true)
    const start = i + 8
    if (size > end - start) return null
    if (fourCC(i) === 'fmt ') {
      if (size < 16 || view.getUint16(start, true) !== 1 || view.getUint16(start + 14, true) !== 16)
        return null
      const channels = view.getUint16(start + 2, true)
      sampleRate = view.getUint32(start + 4, true)
      blockAlign = view.getUint16(start + 12, true)
      if (
        !channels ||
        !sampleRate ||
        blockAlign !== channels * 2 ||
        view.getUint32(start + 8, true) !== sampleRate * blockAlign
      )
        return null
    } else if (fourCC(i) === 'data') {
      dataSize += size
    }
    i = start + size + (size & 1)
    if (i > end) return null
  }
  return sampleRate && blockAlign && dataSize && dataSize % blockAlign === 0
    ? Math.max(1, Math.round((dataSize * 1000) / (sampleRate * blockAlign)))
    : null
}

export function narrationSpids(slide: Slide): number[] {
  return [...narrationTargets(slide.bodySuffix)]
}

/** Removes the slide's narration: its pictures, their timing and their media parts. */
export function clearNarration(opened: OpenedPptx, slideIndex: number): number {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return 0
  const spids = new Set(narrationSpids(slide))
  const targets = slide.elements.filter((el) => spids.has(elementSpid(el) ?? -1))
  for (const el of targets) deleteElement(opened, slide, el.id)
  return targets.length
}

export interface NarrationAudio {
  bytes: Uint8Array
  /** wav, m4a or mp3 */
  ext: string
  durationMs: number
}

/**
 * Replaces the slide's narration with `audio`, which plays from the slide's start, before the
 * slide's own animations. The slide's advance time is not touched: see setSlideAdvanceTime.
 */
export function addNarration(
  opened: OpenedPptx,
  slideIndex: number,
  audio: NarrationAudio,
): { slide: Slide; elementId: string } | null {
  const previous = opened.deck.slides[slideIndex]
  if (
    !previous ||
    !['wav', 'mp3', 'm4a'].includes(audio.ext) ||
    !audio.bytes.length ||
    !Number.isFinite(audio.durationMs) ||
    audio.durationMs <= 0
  )
    return null
  const oldSpids = new Set(narrationSpids(previous))
  const { cx, cy } = opened.deck.size
  const added = addMedia(opened, slideIndex, {
    kind: 'audio',
    bytes: audio.bytes,
    ext: audio.ext,
    name: NARRATION_NAME,
    offset: {
      x: cx - NARRATION_ICON_EMU,
      y: cy - NARRATION_ICON_EMU,
      cx: NARRATION_ICON_EMU,
      cy: NARRATION_ICON_EMU,
    },
  })
  if (!added) return null
  const { slide } = added
  const el = slide.elements.find((e) => e.id === added.elementId)
  const spid = el ? elementSpid(el) : null
  if (spid == null) return null
  const suffix = withNarrationPlayback(slide.bodySuffix, spid)
  if (suffix === null) {
    deleteElement(opened, slide, added.elementId)
    return null
  }
  slide.bodySuffix = suffix
  slide.structureDirty = true
  for (const old of slide.elements.filter((el) => oldSpids.has(elementSpid(el) ?? -1))) {
    deleteElement(opened, slide, old.id)
  }
  return added
}

/** The deck's presProps part, created and registered when missing. */
function existingPresProps(opened: OpenedPptx): string | null {
  for (const rel of opened.archive.readRels(PRES_PATH).values()) {
    if (rel.type === PRES_PROPS_REL && rel.targetMode !== 'External')
      return resolveTarget(PRES_PATH, rel.target)
  }
  return null
}

export function getShowPlayback(opened: OpenedPptx): {
  showNarration: boolean
  useTimings: boolean
} {
  const path = existingPresProps(opened)
  const tag = path && /<p:showPr\b[^>]*>/.exec(opened.archive.readText(path) ?? '')?.[0]
  if (!tag) return { showNarration: true, useTimings: true }
  return {
    showNarration: /\bshowNarration\s*=\s*(["'])(?:1|true)\1/.test(tag),
    useTimings: !/\buseTimings\s*=\s*(["'])(?:0|false)\1/.test(tag),
  }
}

export function presPropsPath(opened: OpenedPptx): string | null {
  const { archive } = opened
  const existing = existingPresProps(opened)
  if (existing && archive.has(existing)) return existing
  if (!archive.has(PRES_PATH)) return null
  const path = existing ?? 'ppt/presProps.xml'
  if (!archive.has(path))
    archive.entries.set(
      path,
      Buffer.from(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
          `<p:presentationPr xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}"/>`,
        'utf8',
      ),
    )
  addContentTypeOverride(archive, path, PRES_PROPS_CT)
  if (!existing) appendRelationship(archive, PRES_PATH, PRES_PROPS_REL, 'presProps.xml')
  return path
}

const SHOW_PR_FOLLOWERS = /<p:(?:clrMru|extLst)\b|<\/p:presentationPr>/

/**
 * Sets presProps' `showNarration` (its schema default is off, so PowerPoint would not play the
 * recorded narration) and `useTimings`, keeping every other show property.
 */
export function setShowNarration(opened: OpenedPptx): void {
  const path = presPropsPath(opened)
  const xml = path && opened.archive.readText(path)
  if (!path || !xml) return
  const flags = { showNarration: '1', useTimings: '1' }
  let next: string
  const showPr = /<p:showPr\b[^>]*?(\/?)>/.exec(xml)
  if (showPr) {
    let tag = showPr[0]
    for (const [name, value] of Object.entries(flags)) {
      const attribute = new RegExp('\\s' + name + /\s*=\s*(["'])[^"']*\1/.source)
      tag = attribute.test(tag)
        ? tag.replace(attribute, ' ' + name + '="' + value + '"')
        : tag.replace(/^<p:showPr/, `<p:showPr ${name}="${value}"`)
    }
    next = xml.replace(showPr[0], tag)
  } else {
    const element = `<p:showPr showNarration="1" useTimings="1"/>`
    const selfClosed = xml.replace(/<p:presentationPr\b([^>]*?)\/>/, (_m, attrs: string) => {
      return `<p:presentationPr${attrs}>${element}</p:presentationPr>`
    })
    next =
      selfClosed !== xml
        ? selfClosed
        : xml.replace(SHOW_PR_FOLLOWERS, (follower) => `${element}${follower}`)
  }
  if (next !== xml) opened.archive.entries.set(path, Buffer.from(next, 'utf8'))
}
