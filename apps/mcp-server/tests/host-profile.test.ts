import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { Client } from '@modelcontextprotocol/sdk/client/index.js'
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js'
import { afterEach, describe, expect, it } from 'vitest'

const clients: Client[] = []
const temporaryDirectories: string[] = []

afterEach(async () => {
  await Promise.all(clients.splice(0).map((client) => client.close()))
  await Promise.all(
    temporaryDirectories
      .splice(0)
      .map((directory) => rm(directory, { recursive: true, force: true })),
  )
})

async function connectClient(environmentOverrides: Record<string, string> = {}): Promise<Client> {
  const stateDirectory = await mkdtemp(join(tmpdir(), 'tandemfolio-host-profile-'))
  temporaryDirectories.push(stateDirectory)
  const client = new Client({ name: 'tandemfolio-host-profile-test', version: '0.1.0' })
  const environment = Object.fromEntries(
    Object.entries(process.env).filter(
      (entry): entry is [string, string] => entry[1] !== undefined,
    ),
  )
  environment.TANDEMFOLIO_STATE_DIR = stateDirectory
  delete environment.TANDEMFOLIO_HOST_PROFILE
  Object.assign(environment, environmentOverrides)
  const transport = new StdioClientTransport({
    command: process.execPath,
    args: [
      fileURLToPath(new URL('../../../node_modules/tsx/dist/cli.mjs', import.meta.url)),
      fileURLToPath(new URL('../src/server.ts', import.meta.url)),
    ],
    env: environment,
  })
  await client.connect(transport)
  clients.push(client)
  return client
}

const SHOW_TOOLS = [
  { name: 'office_show_editor', title: 'TandemFolio · DOCX', resourceUri: 'ui://tandemfolio/editor.html' },
  {
    name: 'office_show_markdown_editor',
    title: 'TandemFolio · Markdown',
    resourceUri: 'ui://tandemfolio/markdown.html',
  },
  { name: 'office_show_xlsx_editor', title: 'TandemFolio · XLSX', resourceUri: 'ui://tandemfolio/xlsx.html' },
  { name: 'office_show_pptx_editor', title: 'TandemFolio · PPTX', resourceUri: 'ui://tandemfolio/pptx.html' },
  { name: 'office_show_pdf_editor', title: 'TandemFolio · PDF', resourceUri: 'ui://tandemfolio/pdf.html' },
] as const

describe('Broker host profile routing', () => {
  it('declares the Slides clipboard and microphone capabilities to the MCP Apps host', async () => {
    const client = await connectClient()
    const result = await client.readResource({ uri: 'ui://tandemfolio/pptx.html' })
    expect(result.contents[0]?._meta).toMatchObject({ ui: { permissions: { clipboardWrite: {}, microphone: {} } } })
  })

  it('omits Antigravity entrypoints by default (Codex profile) and exposes aux_pane entrypoints under antigravity profile', async () => {
    const codexClient = await connectClient()
    const codexTools = (await codexClient.listTools()).tools
    for (const expected of SHOW_TOOLS) {
      const tool = codexTools.find((candidate) => candidate.name === expected.name)
      expect(tool?._meta).toEqual({ ui: { resourceUri: expected.resourceUri } })
    }

    const antigravityClient = await connectClient({ TANDEMFOLIO_HOST_PROFILE: 'antigravity' })
    const antigravityTools = (await antigravityClient.listTools()).tools
    for (const expected of SHOW_TOOLS) {
      const tool = antigravityTools.find((candidate) => candidate.name === expected.name)
      expect(tool?._meta).toEqual({
        ui: { resourceUri: expected.resourceUri },
        'com.google.antigravity/ui': {
          entrypoints: [{ type: 'aux_pane', title: expected.title }],
        },
      })
    }
  })

  it('creates an isolated blank session on empty {} show calls under antigravity while rejecting {} under codex', async () => {
    const codexClient = await connectClient()
    const codexEmpty = await codexClient.callTool({
      name: 'office_show_editor',
      arguments: {},
    })
    expect(codexEmpty.isError).toBe(true)

    const agyClient = await connectClient({ TANDEMFOLIO_HOST_PROFILE: 'antigravity' })
    const formatByTool = [
      { name: 'office_show_editor', format: 'docx' },
      { name: 'office_show_markdown_editor', format: 'markdown' },
      { name: 'office_show_xlsx_editor', format: 'xlsx' },
      { name: 'office_show_pptx_editor', format: 'pptx' },
      { name: 'office_show_pdf_editor', format: 'pdf' },
    ] as const

    for (const { name, format } of formatByTool) {
      const first = await agyClient.callTool({ name, arguments: {} })
      const firstPayload = first.structuredContent as
        | { ok?: boolean; sessionId?: string; viewId?: string; format?: string; revision?: number }
        | undefined
      expect(first.isError).not.toBe(true)
      expect(firstPayload?.ok).toBe(true)
      expect(firstPayload?.format).toBe(format)
      expect(firstPayload?.revision).toBe(0)
      expect(typeof firstPayload?.sessionId).toBe('string')
      expect(typeof firstPayload?.viewId).toBe('string')

      const second = await agyClient.callTool({ name, arguments: {} })
      const secondPayload = second.structuredContent as { sessionId?: string } | undefined
      expect(secondPayload?.sessionId).toBeTruthy()
      expect(secondPayload?.sessionId).not.toBe(firstPayload?.sessionId)

      const reused = await agyClient.callTool({
        name,
        arguments: { sessionId: firstPayload?.sessionId },
      })
      const reusedPayload = reused.structuredContent as
        | { ok?: boolean; sessionId?: string; viewId?: string }
        | undefined
      expect(reusedPayload?.ok).toBe(true)
      expect(reusedPayload?.sessionId).toBe(firstPayload?.sessionId)
      expect(reusedPayload?.viewId).not.toBe(firstPayload?.viewId)
    }
  })
})
