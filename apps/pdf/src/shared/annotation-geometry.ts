import type { AnnotDeleteInput } from './ipc'

type Geometry = { rect: readonly number[]; quadPoints?: readonly number[] }

export function annotationGeometryMatches(
  actual: Geometry,
  target: Geometry,
  subtype: AnnotDeleteInput['subtype'],
): boolean {
  const quads = target.quadPoints
  if (quads !== undefined) {
    return (
      quads.length >= 8 &&
      quads.length % 8 === 0 &&
      actual.quadPoints?.length === quads.length &&
      quads.every((value, index) => Math.abs(value - actual.quadPoints![index]!) <= 2)
    )
  }
  if (actual.rect.length !== 4 || target.rect.length !== 4) return false
  // PDF.js may resize a sticky-note icon but keeps its upper-left anchor.
  const bounds = ([x1, y1, x2, y2]: readonly number[]) => [
    Math.min(x1!, x2!),
    Math.max(y1!, y2!),
    Math.max(x1!, x2!),
    Math.min(y1!, y2!),
  ]
  const expected = bounds(target.rect)
  return bounds(actual.rect).every(
    (value, i) => (subtype === 'note' && i >= 2) || Math.abs(value - expected[i]!) <= 2,
  )
}
