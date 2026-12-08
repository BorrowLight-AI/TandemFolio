/* Modified by TandemFolio contributors for single-document PDF editing. */
import { beforeEach, describe, expect, it } from 'vitest'

import { createBrowserPdfHost } from '../src/renderer/host/browser-pdf-api'

describe('PDF browser signature library', () => {
  beforeEach(() => localStorage.clear())

  it('persists, deduplicates, lists, and removes reusable native signatures', async () => {
    const host = createBrowserPdfHost()
    const signature = { kind: 'strokes' as const, paths: [[1, 2, 3, 4]], width: 420, height: 150 }

    const first = await host.api.addSavedSignature(signature)
    const second = await host.api.addSavedSignature(signature)
    expect(first).toHaveLength(1)
    expect(second).toHaveLength(1)
    await expect(host.api.listSavedSignatures()).resolves.toEqual(second)

    await expect(host.api.removeSavedSignature(second[0]!.id)).resolves.toEqual([])
    await expect(host.api.listSavedSignatures()).resolves.toEqual([])
  })
})

it('drops malformed cached entries while retaining valid signatures', async () => {
  const good = { kind: 'strokes', paths: [[0, 1, 2, 3]], width: 4, height: 4 }
  const entry = { id: 'good', data: good, createdAt: 123 }
  localStorage.setItem(
    'genoffice-lite:pdf-signatures',
    JSON.stringify([
      null,
      {},
      { ...entry, id: 'broken', data: { ...good, paths: [[0, 1, 2]] } },
      entry,
      entry,
    ]),
  )
  await expect(createBrowserPdfHost().api.listSavedSignatures()).resolves.toEqual([entry])
})

it('rejects malformed incoming signatures without changing storage', async () => {
  localStorage.clear()
  const api = createBrowserPdfHost().api
  const good = { kind: 'strokes' as const, paths: [[0, 1, 2, 3]], width: 4, height: 4 }
  const previous = await api.addSavedSignature(good)
  for (const invalid of [
    { ...good, paths: [[0, 1, 2]] },
    { ...good, width: NaN },
    { ...good, paths: [[0, 1, NaN, 3]] },
    { ...good, paths: [] },
  ]) {
    await expect(api.addSavedSignature(invalid)).rejects.toThrow()
  }
  await expect(api.listSavedSignatures()).resolves.toEqual(previous)
})
