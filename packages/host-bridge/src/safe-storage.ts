const memoryFallback = new Map<string, string>()

function resolveBrowserStorage(): Storage | null {
  try {
    return globalThis.localStorage ?? null
  } catch {
    return null
  }
}

/**
 * Reads a preference value without throwing in opaque-origin or sandboxed
 * MCP App iframes where `localStorage` access raises `SecurityError`.
 */
export function readSafeStorageItem(key: string): string | null {
  const storage = resolveBrowserStorage()
  if (storage) {
    try {
      return storage.getItem(key)
    } catch {
      // Fall back to in-memory preference storage.
    }
  }
  return memoryFallback.get(key) ?? null
}

/**
 * Persists a preference value when browser storage is accessible and retains an
 * in-memory fallback for the current frame lifetime when blocked.
 */
export function writeSafeStorageItem(key: string, value: string): void {
  const storage = resolveBrowserStorage()
  if (storage) {
    try {
      storage.setItem(key, value)
      return
    } catch {
      // Storage may be unavailable or full in sandboxed iframes.
    }
  }
  memoryFallback.set(key, value)
}

export const safeBrowserStorage = {
  getItem: readSafeStorageItem,
  setItem: writeSafeStorageItem,
}
