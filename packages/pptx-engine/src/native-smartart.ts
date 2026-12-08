// Modified by TandemFolio contributors for editing imported DiagramML in the mounted presentation.
import { dgmColorChoice, dgmColorChoiceOf, buildDgmChoiceColorsXml } from './dgm-colors'
import {
  dgmLayoutOf,
  patchDgmDrawingText,
  setDgmNodeTexts,
  clearFilledPlaceholders,
} from './dgm-foreign'
import { canCompleteDgmPresentation, completeDgmPresentation } from './dgm-foreign-pres'
import { buildDgmLayoutXml } from './dgm-layouts'
import {
  dgmDrawingRelId,
  dgmLayoutSpec,
  readDgmDataTree,
  readDgmItems,
  DGM_LAYOUT_VERSION,
  type DgmLayoutKey,
} from './dgm-model'
import {
  editDgmDataNode,
  layDiagramOut,
  nodeAt,
  setAttr,
  type DgmNodeAction,
  joinData,
  splitData,
} from './dgm-nodes'
import { patchedElementXml, patchSlideXml, parseSlideFromArchive, type OpenedPptx } from './index'
import { clonePackageParts, relative } from './slide-transfer'
import { maxRelationshipIdNumber, escapeXmlAttr } from './xml-utils'
import { relsPathFor, resolveTarget } from './zip'

export type NativeDiagramEdit =
  | { action: DgmNodeAction; path: number[]; text?: string }
  | { action: 'setLayout'; layout: DgmLayoutKey }
  | { action: 'setColors'; colors: string }

function nativeParts(opened: OpenedPptx, index: number, id: string) {
  const slide = opened.deck.slides[index]
  const el = slide?.elements.find((e) => e.id === id)
  if (!slide || el?.type !== 'passthrough' || el.kind !== 'smartart') return null
  const archive = opened.archive,
    frame = patchedElementXml(el)
  const rels = archive.readRels(slide.path)
  const part = (name: string, type: string) => {
    const rid = new RegExp('\\br:' + name + '=["\']([^"\']+)["\']').exec(frame)?.[1]
    const rel = rid && rels.get(rid)
    return rel && rel.type.endsWith('/' + type) ? resolveTarget(slide.path, rel.target) : null
  }
  const dm = part('dm', 'diagramData'),
    lo = part('lo', 'diagramLayout'),
    cs = part('cs', 'diagramColors'),
    qs = part('qs', 'diagramQuickStyle')
  if (!dm) return null
  const data = archive.readText(dm)
  if (!data) return null
  const drawId = dgmDrawingRelId(data) ?? ''
  const slideRel = rels.get(drawId),
    dataRel = archive.readRels(dm).get(drawId)
  const drawing = slideRel?.type.endsWith('/diagramDrawing')
    ? resolveTarget(slide.path, slideRel.target)
    : dataRel?.type.endsWith('/diagramDrawing')
      ? resolveTarget(dm, dataRel.target)
      : null
  const layoutXml = lo && archive.readText(lo),
    colorsXml = cs && archive.readText(cs)
  const layout = dgmLayoutOf(layoutXml)
  const editable = Boolean(
    layout && (!data.includes('<a:blip') || canCompleteDgmPresentation(data)),
  )
  return { slide, el, dm, lo, cs, qs, data, drawing, layout, colorsXml, editable }
}

export function inspectNativeDiagram(opened: OpenedPptx, index: number, id: string) {
  const p = nativeParts(opened, index, id)
  if (!p) return null
  return {
    layout: p.layout?.layout ?? null,
    colors: dgmColorChoiceOf(p.colorsXml)?.key ?? null,
    textOnly: !p.editable,
    items: readDgmItems(p.data),
  }
}

function documentAttributes(data: string, attrs: Record<string, string>) {
  return data.replace(/<dgm:pt\b[^>]*\btype="doc"[^>]*>\s*<dgm:prSet\b[^>]*>/, (tag) => {
    const at = tag.lastIndexOf('<dgm:prSet')
    return (
      tag.slice(0, at) +
      Object.entries(attrs).reduce((pr, [k, v]) => setAttr(pr, k, v), tag.slice(at))
    )
  })
}

/** Resolve actual frames, since two frames may reference the same rId on one slide. */
function hasSharedParts(
  opened: OpenedPptx,
  target: NonNullable<ReturnType<typeof nativeParts>>,
  updates: Map<string, string>,
): boolean {
  let skippedTarget = false
  const archive = opened.archive
  const live = new Map(opened.deck.slides.map((slide) => [slide.path, slide]))
  for (const path of archive.entries.keys()) {
    if (!/^ppt\/(?:slides|slideLayouts|slideMasters)\/[^/]+\.xml$/.test(path)) continue
    const relsXml = archive.readText(relsPathFor(path))
    if (!relsXml?.includes('/diagramData')) continue
    const slide = live.get(path)
    const xml = slide?.elements.length ? patchSlideXml(slide) : (archive.readText(path) ?? '')
    const rels = archive.readRels(path)
    for (const [frame] of xml.matchAll(/<dgm:relIds\b[^>]*>/g)) {
      if (
        !skippedTarget &&
        path === target.slide.path &&
        target.el.anchor.originalXml.includes(frame)
      ) {
        skippedTarget = true
        continue
      }
      for (const match of frame.matchAll(/\br:(dm|lo|cs)=["']([^"']+)["']/g)) {
        const rel = rels.get(match[2]!)
        if (!rel) continue
        const part = resolveTarget(path, rel.target)
        if (updates.has(part)) return true
        if (match[1] !== 'dm') continue
        const rid = dgmDrawingRelId(archive.readText(part) ?? '') ?? ''
        const onSlide = rels.get(rid)
        const draw = onSlide?.type.endsWith('/diagramDrawing')
          ? onSlide
          : archive.readRels(part).get(rid)
        if (draw && updates.has(resolveTarget(draw === onSlide ? path : part, draw.target)))
          return true
      }
    }
  }
  return false
}

function writeDiagramParts(
  opened: OpenedPptx,
  p: NonNullable<ReturnType<typeof nativeParts>>,
  updates: Map<string, string>,
) {
  const archive = opened.archive
  const copies = hasSharedParts(opened, p, updates)
    ? clonePackageParts(archive, updates.keys())
    : new Map<string, string>()
  if (copies.size) {
    const path = p.slide.path,
      relPath = relsPathFor(path),
      original = archive.readRels(path)
    let xml = archive.readText(relPath)!
    let next = maxRelationshipIdNumber(xml) + 1
    const add = (rid: string) => {
      const rel = original.get(rid)
      const dest = rel && copies.get(resolveTarget(path, rel.target))
      if (!rel || !dest) return rid
      const id = 'rId' + next++
      const tag =
        '<Relationship Id="' +
        id +
        '" Type="' +
        escapeXmlAttr(rel.type) +
        '" Target="' +
        escapeXmlAttr(relative(path, dest)) +
        '"/>'
      xml = xml.replace('</Relationships>', tag + '</Relationships>')
      return id
    }
    p.el.anchor.originalXml = p.el.anchor.originalXml.replace(/(<dgm:relIds\b[^>]*>)/g, (tag) =>
      tag.replace(
        /(\br:(?:dm|lo|cs)=)(["'])([^"']+)\2/g,
        (_attr, prefix, quote, id) => prefix + quote + add(id) + quote,
      ),
    )
    const drawId = dgmDrawingRelId(p.data)
    if (
      drawId &&
      original.get(drawId)?.type.endsWith('/diagramDrawing') &&
      p.drawing &&
      copies.has(p.drawing)
    ) {
      const rid = add(drawId)
      updates.set(
        p.dm,
        updates
          .get(p.dm)!
          .replace(
            /(<dsp:dataModelExt\b[^>]*?\brelId=)(["'])[^"']+\2/,
            (_s, pre, q) => pre + q + rid + q,
          ),
      )
    }
    archive.entries.set(relPath, Buffer.from(xml, 'utf8'))
  }
  for (const [path, xml] of updates)
    archive.entries.set(copies.get(path) ?? path, Buffer.from(xml, 'utf8'))
}

export function editNativeDiagram(
  opened: OpenedPptx,
  index: number,
  id: string,
  edit: NativeDiagramEdit,
) {
  const p = nativeParts(opened, index, id)
  if (!p) return null
  const archive = opened.archive
  let data = p.data,
    layout = p.layout?.layout,
    colors = p.colorsXml ?? undefined
  let selected: number[] = []
  const updates = new Map<string, string>()
  if (edit.action === 'setText') {
    const old = nodeAt(readDgmDataTree(data), edit.path)
    if (!old || edit.text === undefined || old.text === edit.text) return null
    const next = setDgmNodeTexts(data, new Map([[old.modelId, edit.text]]))
    if (!next) return null
    data = clearFilledPlaceholders(next)
    selected = edit.path
    const drawing = p.drawing && archive.readText(p.drawing)
    if (p.drawing && drawing) {
      const patched = patchDgmDrawingText(drawing, p.data, data)
      if (!patched.stale.length) updates.set(p.drawing, patched.xml)
      else if (!p.editable) return null
    } else if (!p.editable) return null
  } else {
    if (!p.editable || !layout) return null
    if (edit.action === 'setLayout') {
      if (!p.lo || edit.layout === layout) return null
      const spec = dgmLayoutSpec(edit.layout),
        parts = splitData(data)
      if (!spec || !parts || data.includes('<a:blip')) return null
      layout = edit.layout
      const pts = parts.pts.filter((p) => p.type !== 'pres').map((p) => p.xml)
      const cxns = parts.cxns
        .filter((c) => c.type !== 'presParOf' && c.type !== 'presOf')
        .map((c) => c.xml)
      data = documentAttributes(joinData(parts, pts, cxns), {
        loTypeId: spec.id,
        loCatId: spec.category,
      })
      updates.set(p.lo, buildDgmLayoutXml(layout))
    } else if (edit.action === 'setColors') {
      const choice = dgmColorChoice(edit.colors)
      if (!p.cs || !choice || dgmColorChoiceOf(colors)?.key === edit.colors) return null
      colors = buildDgmChoiceColorsXml(choice)
      data = documentAttributes(data, { csTypeId: choice.id, csCatId: choice.category })
      updates.set(p.cs, colors)
    } else {
      const result = editDgmDataNode(
        data,
        edit.action,
        edit.path,
        edit.text !== undefined ? { text: edit.text } : {},
      )
      if (!result) return null
      data = result.xml
      selected = result.path
      if (p.layout?.foreign && (p.data.includes('<a:blip') || data.includes('<a:blip'))) {
        const complete = completeDgmPresentation(data)
        if (!complete) return null
        data = complete
      }
    }
  }
  if (p.drawing && !updates.has(p.drawing) && layout) {
    const { cx, cy } = p.el.transform.offset
    updates.set(
      p.drawing,
      layDiagramOut(layout, data, cx, cy, {
        version: DGM_LAYOUT_VERSION,
        colorsXml: colors,
        quickStyleXml: (p.qs && archive.readText(p.qs)) ?? undefined,
      }).drawing,
    )
  }
  updates.set(p.dm, data)
  writeDiagramParts(opened, p, updates)
  const fresh = parseSlideFromArchive(archive, p.slide.path, patchSlideXml(p.slide))?.elements[
    p.slide.elements.indexOf(p.el)
  ]
  if (fresh?.type === 'passthrough' && fresh.previewShapes) p.el.previewShapes = fresh.previewShapes
  p.slide.structureDirty = true
  return { objectId: id, path: selected }
}
