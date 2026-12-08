/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
export function isPdfLinkUrl(value: unknown): value is string {
  if (typeof value !== 'string' || !value || value.length > 8192) return false
  try {
    const url = new URL(value)
    return ['http:', 'https:', 'mailto:', 'tel:', 'ftp:'].includes(url.protocol)
  } catch {
    return false
  }
}
