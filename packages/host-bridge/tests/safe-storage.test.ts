// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest'
import { readSafeStorageItem, writeSafeStorageItem } from '../src/index'

afterEach(() => {
  vi.unstubAllGlobals()
  try {
    window.localStorage.clear()
  } catch {
    // Ignore when stubbed.
  }
})

describe('safe storage', () => {
  it('reads and writes through localStorage when browser storage is available', () => {
    writeSafeStorageItem('tandemfolio.test.key', '1')
    expect(window.localStorage.getItem('tandemfolio.test.key')).toBe('1')
    expect(readSafeStorageItem('tandemfolio.test.key')).toBe('1')

    window.localStorage.clear()
    expect(readSafeStorageItem('tandemfolio.test.key')).toBeNull()
  })

  it('falls back to in-memory storage when accessing localStorage throws SecurityError', () => {
    const originalDescriptor = Object.getOwnPropertyDescriptor(globalThis, 'localStorage')
    Object.defineProperty(globalThis, 'localStorage', {
      configurable: true,
      get() {
        throw new DOMException('Blocked in opaque origin', 'SecurityError')
      },
    })

    try {
      expect(() => readSafeStorageItem('tandemfolio.opaque.key')).not.toThrow()
      expect(readSafeStorageItem('tandemfolio.opaque.key')).toBeNull()

      expect(() => writeSafeStorageItem('tandemfolio.opaque.key', 'dark')).not.toThrow()
      expect(readSafeStorageItem('tandemfolio.opaque.key')).toBe('dark')
    } finally {
      if (originalDescriptor) {
        Object.defineProperty(globalThis, 'localStorage', originalDescriptor)
      }
    }
  })
})
