// Modified by TandemFolio contributors.
/** Preserve the active slide across a reorder. Restores of a removed slide use the saved index. */
export function currentAfterHistory(
  slides: readonly { path: string }[],
  savedIndex: number,
  currentPart?: string,
): number {
  const found = currentPart ? slides.findIndex((slide) => slide.path === currentPart) : -1
  return found >= 0 ? found : Math.max(0, Math.min(savedIndex, slides.length - 1))
}
