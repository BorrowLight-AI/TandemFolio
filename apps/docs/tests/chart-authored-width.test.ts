// Modified by TandemFolio contributors for the mounted chart renderer.
import { expect, it } from 'vitest'
import { parseDocx } from '@genoffice/docx-engine'
import { buildChartDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { drawChartSvg } from '../src/renderer/editor/protected-render'

it.each([
  [768, 768],
  [300, 300],
  [undefined, 560],
])('draws the authored chart width %s', async (widthPx, expected) => {
  const parsed = await parseDocx(await buildChartDocx())
  const chart = parsed.blocks.find((block) => block.chartDisplay)?.chartDisplay
  if (!chart) throw new Error('Expected chart fixture')
  const dom = document.createElement('div')
  dom.innerHTML = '<div class="doc-chart-canvas"></div>'
  drawChartSvg(dom, { ...chart, widthPx })
  expect(dom.querySelector('svg')?.getAttribute('viewBox')?.split(/\s+/)[2]).toBe(String(expected))
})
