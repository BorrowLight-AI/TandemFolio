// Modified by TandemFolio contributors. See docs/migration/provenance.md.
import type { inspectNativeDiagram, NativeDiagramEdit } from '@genoffice/pptx-engine'
import { REAL_DIAGRAM_LAYOUTS } from '../../../../packages/pptx-engine/src/smartart-layout'
export type { NativeDiagramEdit }
export type NativeDiagramInfo = NonNullable<ReturnType<typeof inspectNativeDiagram>>
export const diagramLayouts = Object.values(REAL_DIAGRAM_LAYOUTS)
export const diagramNodeActions = [
  'setText',
  'addBefore',
  'addAfter',
  'addBelow',
  'addAbove',
  'addBullet',
  'addAssistant',
  'promote',
  'demote',
  'moveBefore',
  'moveAfter',
  'delete',
] as const

export function diagramOutline(items: NativeDiagramInfo['items']) {
  const nodes: { path: number[]; text: string }[] = []
  function visit(items: NativeDiagramInfo['items'], parent: number[]) {
    items.forEach((item, i) => {
      const path = [...parent, i]
      nodes.push({ path, text: item.text })
      if (item.children) visit(item.children, path)
    })
  }
  visit(items, [])
  return nodes
}
