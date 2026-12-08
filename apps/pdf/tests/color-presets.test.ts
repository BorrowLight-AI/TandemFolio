/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import { describe, expect, it } from 'vitest'
import {
  COLOR_PRESETS,
  hexTo255,
  hsvToRgb,
  rgb255ToHex,
  rgbToHsv,
} from '../src/renderer/color-presets'

describe('PDF native color picker presets', () => {
  it('round-trips every preset through the HSV picker model', () => {
    for (const color of COLOR_PRESETS) {
      expect(rgb255ToHex(hsvToRgb(...rgbToHsv(...hexTo255(color))))).toBe(color.toLowerCase())
    }
  })
})

describe('rgb255ToHex', () => {
  it('clamps and rounds out-of-range channels to valid hex', () => {
    expect(rgb255ToHex([300, -5, 12.6])).toBe('#ff000d')
    expect(rgb255ToHex([0, 0, 0])).toBe('#000000')
    expect(rgb255ToHex([255, 255, 255])).toBe('#ffffff')
    expect(rgb255ToHex([300, -5, 12.6])).toMatch(/^#[0-9a-f]{6}$/)
  })
})
