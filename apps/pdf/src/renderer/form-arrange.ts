// Adapted by TandemFolio contributors from GenOffice's form designer. See docs/migration/provenance.md.
import { geomDispSize, pdfRectToCss, type PageGeom } from './annotations'
import { boxToRect, clampBox, type DesignField } from './FormDesignLayer'

import type { FormArrangement } from '../shared/form-arrangement'

export function arrangeFormFields(
  fields: DesignField[],
  how: FormArrangement,
  pageGeom: (page: number) => PageGeom,
) {
  const byPage = new Map<number, DesignField[]>()
  for (const f of fields) {
    const page = byPage.get(f.pageIndex)
    if (page) page.push(f)
    else byPage.set(f.pageIndex, [f])
  }
  const changes: { id: string; changes: { rect: DesignField['rect'] } }[] = []
  for (const [pageIndex, fields] of byPage) {
    if (fields.length < 2) continue
    const geom = pageGeom(pageIndex)
    const boxes = fields.map((f) => ({ f, b: pdfRectToCss(geom, f.rect, 1) }))
    const anchor = boxes[0]!.b
    const minL = Math.min(...boxes.map((x) => x.b.left))
    const maxR = Math.max(...boxes.map((x) => x.b.left + x.b.width))
    const minT = Math.min(...boxes.map((x) => x.b.top))
    const maxB = Math.max(...boxes.map((x) => x.b.top + x.b.height))
    const next = boxes.map(({ b }) => ({ ...b }))
    switch (how) {
      case 'left':
        next.forEach((b) => (b.left = minL))
        break
      case 'right':
        next.forEach((b) => (b.left = maxR - b.width))
        break
      case 'top':
        next.forEach((b) => (b.top = minT))
        break
      case 'bottom':
        next.forEach((b) => (b.top = maxB - b.height))
        break
      case 'centerH':
        next.forEach((b) => (b.left = (minL + maxR) / 2 - b.width / 2))
        break
      case 'centerV':
        next.forEach((b) => (b.top = (minT + maxB) / 2 - b.height / 2))
        break
      case 'sameWidth':
        next.forEach((b) => (b.width = anchor.width))
        break
      case 'sameHeight':
        next.forEach((b) => (b.height = anchor.height))
        break
      case 'sameSize':
        next.forEach((b) => {
          b.width = anchor.width
          b.height = anchor.height
        })
        break
      case 'distributeH':
      case 'distributeV': {
        if (next.length < 3) break
        const horizontal = how === 'distributeH'
        const order = next
          .map((_, i) => i)
          .sort((i, j) =>
            horizontal ? next[i]!.left - next[j]!.left : next[i]!.top - next[j]!.top,
          )
        const total = next.reduce((acc, b) => acc + (horizontal ? b.width : b.height), 0)
        const span = horizontal ? maxR - minL : maxB - minT
        const gap = (span - total) / (next.length - 1)
        let cursor = horizontal ? minL : minT
        for (const i of order) {
          const b = next[i]!
          if (horizontal) b.left = cursor
          else b.top = cursor
          cursor += (horizontal ? b.width : b.height) + gap
        }
        break
      }
    }
    const size = geomDispSize(geom)
    next.forEach((b, i) => {
      const field = boxes[i]!.f
      const rect = boxToRect(geom, clampBox(b, size.width, size.height))
      if (rect.some((v, j) => Math.abs(v - field.rect[j]!) > 0.001))
        changes.push({ id: field.id, changes: { rect } })
    })
  }
  return changes
}
