/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import { describe, expect, it } from 'vitest'
import { mapDocFont } from '../src/renderer/doc-font'

describe('PDF document font mapping', () => {
  it('removes subset prefixes and maps CJK serif faces to local metric-compatible families', () => {
    expect(mapDocFont('ABCDEF+SimSun')).toEqual({
      css: expect.stringContaining('SimSun'),
    })
  })
})

it('does not read sc/tc/gb out of ITC/RGB-classified names', () => {
    for (const name of ['ZapfinoITC', 'BookmanITC', 'GaramondITC', 'ColorRGB']) {
      expect(mapDocFont(name).css).not.toMatch(/PingFang|Songti|SimHei|YaHei|Kaiti|FangSong/)
      expect(mapDocFont(name).css).toMatch(/serif/)
    }
    expect(mapDocFont('Noto Sans SC').css).toContain('PingFang SC')
    expect(mapDocFont('HiraginoSansGB').css).toContain('PingFang SC')
  })
