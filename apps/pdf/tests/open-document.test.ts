// Modified by TandemFolio contributors for form warnings after PDF.js worker transfer.
import { MessageChannel } from 'node:worker_threads'
import { expect, it, vi } from 'vitest'
import { documentFormFeatures } from '../src/renderer/form-catalog'
import { loadPdfForView } from '../src/renderer/open-document'

const { getDocument } = vi.hoisted(() => ({ getDocument: vi.fn() }))
vi.mock('pdfjs-dist/legacy/build/pdf.mjs', () => ({ getDocument }))

it('detects XFA when metadata is incomplete and the worker has detached its input', async () => {
  const ports = new MessageChannel()
  const bytes = Uint8Array.from([47, 88, 70, 65])
  try {
    getDocument.mockImplementationOnce(({ data }) => {
      ports.port1.postMessage(data, [data.buffer])
      expect(data.byteLength).toBe(0)
      return { promise: Promise.resolve({ numPages: 1 }) }
    })
    expect(await loadPdfForView(bytes, 'password').promise).toMatchObject({ numPages: 1 })
    expect(documentFormFeatures({}, bytes).hasXfa).toBe(true)
    expect(getDocument.mock.calls[0]?.[0].password).toBe('password')
  } finally {
    ports.port1.close()
    ports.port2.close()
  }
})
