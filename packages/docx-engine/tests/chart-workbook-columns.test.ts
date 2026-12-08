// Modified by TandemFolio contributors for the native chart workbook save path.
import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { buildChartWorkbookXlsxBase64, patchChartWorkbookXlsxBase64 } from '../src/chart'

it('uses Excel column names beyond Z when creating and editing chart data', async () => {
  const series = Array.from({ length: 28 }, (_, index) => ({
    name: 'Series ' + index,
    values: [index + 1],
  }))
  const data = await buildChartWorkbookXlsxBase64(['A'], series)
  const updated = await patchChartWorkbookXlsxBase64(data, ['B'], series)
  for (const base64 of [data, updated]) {
    const zip = await JSZip.loadAsync(base64!, { base64: true })
    const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
    expect(sheet).toMatch(/<c r="AC2"><v>28<\/v><\/c>/)
    expect(sheet).not.toContain('r="[1"')
  }
})
