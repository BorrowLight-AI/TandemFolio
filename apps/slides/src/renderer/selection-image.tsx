// Modified by TandemFolio contributors. See docs/migration/provenance.md.
import React from 'react'
import { createRoot } from 'react-dom/client'
import { flushSync } from 'react-dom'
import { Stage, Layer } from 'react-konva'
import type Konva from 'konva'
import type { RenderNode, RenderSlide } from '@genoffice/pptx-render'
import { StaticNode } from './NodeBody'
import { collectSlideImageUrls, decodeSlideImage } from './image-loader'

/** Keep parent transforms when the user selected children inside a group. */
function selectedNodes(slide: RenderSlide, sourceIds: readonly string[]): RenderNode[] {
  const requested = new Set(sourceIds)
  const found = new Set<string>()
  const collect = (nodes: RenderNode[]): RenderNode[] =>
    nodes.flatMap((node): RenderNode[] => {
      if (node.decoration) return []
      const selected = requested.has(node.sourceId)
      if (selected) found.add(node.sourceId)
      if (node.type === 'group') {
        const children = collect(node.children)
        if (!selected && children.length) return [{ ...node, children }]
      }
      return selected ? [node] : []
    })
  const nodes = collect(slide.nodes)
  if (!nodes.length || found.size !== requested.size)
    throw new Error('One or more requested slide objects are unavailable.')
  return nodes
}

/** Transparent PNG of selected elements in slide z-order, cropped to their visual bounds. */
export async function renderSelectionToPng(
  slide: RenderSlide,
  sourceIds: readonly string[],
): Promise<{ blob: Blob; width: number; height: number }> {
  const nodes = selectedNodes(slide, sourceIds)
  const urls = new Set<string>()
  collectSlideImageUrls(nodes, urls)
  const images = new Map(
    await Promise.all([...urls].map(async (url) => [url, await decodeSlideImage(url)] as const)),
  )
  const container = document.createElement('div')
  container.style.cssText = 'position:fixed;left:-100000px;top:0;pointer-events:none;'
  document.body.appendChild(container)
  const root = createRoot(container)
  const layerRef = React.createRef<Konva.Layer>()
  try {
    // Rendering the layer directly into the crop also captures negative/off-page coordinates.
    flushSync(() =>
      root.render(
        <Stage width={1} height={1} listening={false}>
          <Layer ref={layerRef} listening={false}>
            {nodes.map((node) => (
              <StaticNode key={node.id} node={node} images={images} />
            ))}
          </Layer>
        </Stage>,
      ),
    )
    await document.fonts?.ready
    const layer = layerRef.current!
    layer.draw()
    const bounds = layer.getClientRect()
    if (
      ![bounds.x, bounds.y, bounds.width, bounds.height].every(Number.isFinite) ||
      bounds.width <= 0 ||
      bounds.height <= 0
    )
      throw new Error('Selection has no drawable bounds')
    // One pixel of transparent bleed preserves antialiasing at the crop edges.
    const x = Math.floor(bounds.x) - 1,
      y = Math.floor(bounds.y) - 1
    const width = Math.ceil(bounds.x + bounds.width) + 1 - x
    const height = Math.ceil(bounds.y + bounds.height) + 1 - y
    // Normal selections are 2x; oversized selections fit within a 16 MP / 8192px canvas.
    const pixelRatio = Math.min(
      2,
      8192 / width,
      8192 / height,
      Math.sqrt(16_000_000 / (width * height)),
    )
    const canvas = layer.toCanvas({ x, y, width, height, pixelRatio })
    if (!canvas.width || !canvas.height) throw new Error('Selection has no drawable pixels.')
    const blob = await new Promise<Blob>((resolve, reject) =>
      canvas.toBlob(
        (result) => (result ? resolve(result) : reject(new Error('Selection PNG capture failed.'))),
        'image/png',
      ),
    )
    return { blob, width: canvas.width, height: canvas.height }
  } finally {
    root.unmount()
    container.remove()
  }
}
