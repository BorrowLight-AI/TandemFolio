// Adapted by TandemFolio contributors. See docs/migration/provenance.md.
export const arrangements = [
  'left',
  'centerH',
  'right',
  'top',
  'centerV',
  'bottom',
  'distributeH',
  'distributeV',
  'sameWidth',
  'sameHeight',
  'sameSize',
] as const
export type FormArrangement = (typeof arrangements)[number]
