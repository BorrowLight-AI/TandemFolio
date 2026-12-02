import { z } from 'zod'
import { SessionError, type LiveSession, type SessionStore } from './session-store'

export type HostProfile = 'codex' | 'antigravity'

const AUX_PANE_TITLES: Record<LiveSession['format'], string> = {
  docx: 'TandemFolio · DOCX',
  markdown: 'TandemFolio · Markdown',
  xlsx: 'TandemFolio · XLSX',
  pptx: 'TandemFolio · PPTX',
  pdf: 'TandemFolio · PDF',
}

export function resolveHostProfile(
  raw: string | undefined = process.env.TANDEMFOLIO_HOST_PROFILE,
): HostProfile {
  return raw?.trim().toLowerCase() === 'antigravity' ? 'antigravity' : 'codex'
}

export function showToolMeta(
  format: LiveSession['format'],
  resourceUri: string,
  profile: HostProfile = resolveHostProfile(),
): Record<string, unknown> {
  if (profile !== 'antigravity') {
    return { ui: { resourceUri } }
  }
  return {
    ui: { resourceUri },
    'com.google.antigravity/ui': {
      entrypoints: [{ type: 'aux_pane', title: AUX_PANE_TITLES[format] }],
    },
  }
}

export function showToolInputSchema(profile: HostProfile = resolveHostProfile()) {
  return profile === 'antigravity'
    ? { sessionId: z.string().min(1).optional() }
    : { sessionId: z.string().min(1) }
}

export function resolveShowSession(
  store: SessionStore,
  format: LiveSession['format'],
  sessionId: string | undefined,
  mismatchMessage: string,
  profile: HostProfile = resolveHostProfile(),
): LiveSession {
  if (!sessionId) {
    if (profile !== 'antigravity') {
      throw new SessionError('invalid_arguments', mismatchMessage)
    }
    return store.create(format)
  }
  const session = store.get(sessionId)
  if (session.format !== format) {
    throw new SessionError('invalid_arguments', mismatchMessage)
  }
  return session
}
