// Modified by TandemFolio contributors.
const MIN_SLIDE_ID = 256
const MAX_SLIDE_ID = 2147483647

/** Allocate an ST_SlideId, reusing the lowest free value when the top ID is occupied. */
export function nextSlideId(presentation: string): number {
  const used = new Set<number>()
  let max = MIN_SLIDE_ID - 1
  for (const tag of presentation.matchAll(/<p:sldId\s[^>]*>/g)) {
    const match = /\sid\s*=\s*(["'])(\d+)\1/.exec(tag[0])
    const id = Number(match?.[2])
    if (id >= MIN_SLIDE_ID && id <= MAX_SLIDE_ID) {
      used.add(id)
      max = Math.max(max, id)
    }
  }
  if (max < MAX_SLIDE_ID) return max + 1
  let id = MIN_SLIDE_ID
  while (used.has(id)) id++
  if (id > MAX_SLIDE_ID) throw new Error('PPTX slide ID space exhausted')
  return id
}

/** Look up the presentation entry for a slide without assuming a producer's quote style. */
export function slideIdTag(presentation: string, relationshipId: string): string | undefined {
  for (const tag of presentation.matchAll(/<p:sldId\s[^>]*\/>/g)) {
    if (/\sr:id\s*=\s*(["'])(.*?)\1/.exec(tag[0])?.[2] === relationshipId) return tag[0]
  }
  return undefined
}
