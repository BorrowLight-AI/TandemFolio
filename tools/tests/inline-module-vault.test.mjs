import assert from 'node:assert/strict'
import { createServer } from 'node:http'
import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import test from 'node:test'
import { chromium } from '@playwright/test'
import { buildInlineModuleVaultHtml } from '../lib/inline-module-vault.mjs'
import { assembleAntigravityPlugin } from '../package-antigravity-plugin.mjs'

const repoRoot = resolve(dirname(fileURLToPath(import.meta.url)), '../..')

const STRICT_ANTIGRAVITY_CSP =
  "default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; img-src data: blob:; font-src data: blob:; media-src data: blob:;"

test('buildInlineModuleVaultHtml executes static, circular, and dynamic imports under strict CSP without blob scripts', async (t) => {
  const distDir = await mkdtemp(join(tmpdir(), 'tandemfolio-vault-'))
  t.after(() => rm(distDir, { recursive: true, force: true }))
  const assetsDir = join(distDir, 'assets')
  await mkdir(assetsDir, { recursive: true })

  await writeFile(
    join(distDir, 'index.html'),
    '<!doctype html><html><head><title>Vault Test</title></head><body><div id="root"></div><script type="module" src="./assets/entry-abc.js"></script></body></html>',
  )
  await writeFile(
    join(assetsDir, 'entry-abc.js'),
    `import { fromA } from './mod-a.js';
const root = document.getElementById('root');
root.textContent = fromA();
window.__loadLazy = async () => {
  const lazy = await import('./lazy-123.js');
  return lazy.greeting + ':' + lazy.default;
};
`,
  )
  await writeFile(
    join(assetsDir, 'mod-a.js'),
    `import { pingB } from './mod-b.js';
export const tagA = 'A';
export function fromA() { return 'A->' + pingB(); }
`,
  )
  await writeFile(
    join(assetsDir, 'mod-b.js'),
    `import { tagA } from './mod-a.js';
export function pingB() { return 'B(' + tagA + ')'; }
`,
  )
  await writeFile(
    join(assetsDir, 'lazy-123.js'),
    `export const greeting = 'hello';
export default 'world';
`,
  )

  const html = await buildInlineModuleVaultHtml(distDir, 'VaultTest')
  assert.doesNotMatch(html, /createObjectURL/)
  assert.doesNotMatch(html, /blob:/i)

  const browser = await chromium.launch()
  t.after(() => browser.close())
  const context = await browser.newContext()
  const page = await context.newPage()
  const errors = []
  page.on('pageerror', (error) => errors.push(`pageerror: ${error.message}`))
  page.on('console', (msg) => {
    if (msg.type() === 'error') errors.push(`console.error: ${msg.text()}`)
  })

  await page.route('https://vault.test/host', (route) =>
    route.fulfill({
      status: 200,
      contentType: 'text/html; charset=utf-8',
      body: '<!doctype html><html><body><iframe src="https://vault.test/app" style="width:800px;height:600px"></iframe></body></html>',
    }),
  )
  await page.route('https://vault.test/app', (route) =>
    route.fulfill({
      status: 200,
      contentType: 'text/html; charset=utf-8',
      headers: { 'Content-Security-Policy': STRICT_ANTIGRAVITY_CSP },
      body: html,
    }),
  )

  await page.goto('https://vault.test/host')
  const frame = page.frames()[1]
  assert.ok(frame)
  await frame.waitForFunction(
    () => typeof window.__loadLazy === 'function' && document.getElementById('root')?.textContent,
  )
  const rootText = await frame.textContent('#root')
  assert.equal(rootText, 'A->B(A)')
  const lazyResult = await frame.evaluate(() => window.__loadLazy())
  assert.equal(lazyResult, 'hello:world')
  assert.deepEqual(errors, [])
})

test('assembled Antigravity plugin renders all 5 formats under strict CSP without blob scripts and within 10 MB', async (t) => {
  const temp = await mkdtemp(join(tmpdir(), 'tandemfolio-agy-csp-'))
  t.after(() => rm(temp, { recursive: true, force: true }))
  const outDir = join(temp, 'tandemfolio')

  await assembleAntigravityPlugin({ root: repoRoot, outDir })

  const formats = [
    ['DOCX', 'assets/editor/index.html'],
    ['Markdown', 'assets/editors/markdown/index.html'],
    ['XLSX', 'assets/editors/xlsx/index.html'],
    ['PPTX', 'assets/editors/pptx/index.html'],
    ['PDF', 'assets/editors/pdf/index.html'],
  ]

  const browser = await chromium.launch()
  t.after(() => browser.close())

  let currentHtml = ''
  const server = createServer((req, res) => {
    if (req.url === '/host') {
      res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' })
      res.end(
        '<!doctype html><html><body><iframe id="f" sandbox="allow-scripts" style="width:1200px;height:800px"></iframe></body></html>',
      )
      return
    }
    if (req.url === '/app') {
      res.writeHead(200, {
        'Content-Type': 'text/html; charset=utf-8',
        'Content-Security-Policy': STRICT_ANTIGRAVITY_CSP,
      })
      res.end(currentHtml)
      return
    }
    res.writeHead(404)
    res.end('Not found')
  })
  await new Promise((resolveListen) => server.listen(0, '127.0.0.1', resolveListen))
  t.after(() => new Promise((resolveClose) => server.close(() => resolveClose())))
  const address = server.address()
  const baseUrl = `http://127.0.0.1:${typeof address === 'object' && address ? address.port : 0}`

  for (const [name, relPath] of formats) {
    const html = await readFile(join(outDir, relPath), 'utf8')
    assert.ok(
      Buffer.byteLength(html, 'utf8') <= 10_000_000,
      `${name} exceeds 10 MB Antigravity resource budget`,
    )
    if (name === 'XLSX' || name === 'PPTX' || name === 'PDF') {
      assert.doesNotMatch(html, /createObjectURL\s*\(\s*new\s+Blob/, `${name} must not load blob scripts`)
    }
    currentHtml = html.replace(
      /<head[^>]*>/i,
      (match) => `${match}<meta http-equiv="Content-Security-Policy" content="${STRICT_ANTIGRAVITY_CSP}">`,
    )

    const context = await browser.newContext()
    const page = await context.newPage()
    // macOS headless Chromium stalls inside CoreText/fontd on local("STFangsong") font fallback probes.
    await page.addInitScript(() => {
      const NativeFontFace = globalThis.FontFace
      if (typeof NativeFontFace !== 'function') return
      globalThis.FontFace = class SafeTestFontFace extends NativeFontFace {
        constructor(family, source, descriptors) {
          const patched =
            typeof source === 'string' && !source.includes('data:') && source.includes('local(')
              ? "local('Arial')"
              : source
          super(family, patched, descriptors)
        }
      }
    })

    const errors = []
    page.on('pageerror', (error) => errors.push(`pageerror: ${error.message}`))
    page.on('console', (msg) => {
      if (msg.type() === 'error') errors.push(`console.error: ${msg.text()}`)
    })

    await page.goto(`${baseUrl}/host`, { waitUntil: 'domcontentloaded' })
    await page.evaluate(async () => {
      const response = await fetch('/app')
      const blob = new Blob([await response.arrayBuffer()], { type: 'text/html; charset=utf-8' })
      document.getElementById('f').src = URL.createObjectURL(blob)
    })
    let frame
    for (let attempt = 0; attempt < 100; attempt += 1) {
      frame = page.frames().find((entry) => entry !== page.mainFrame() && entry.url().startsWith('blob:'))
      if (frame) break
      await page.waitForTimeout(50)
    }
    assert.ok(frame, `${name} blob iframe failed to mount`)
    try {
      await frame.waitForFunction(
        () => (document.getElementById('root')?.innerHTML.length ?? 0) > 0,
        undefined,
        { timeout: 10_000 },
      )
    } catch (waitError) {
      if (errors.length === 0) throw waitError
    }
    assert.deepEqual(errors, [], `${name} emitted CSP or runtime errors: ${errors.join('; ')}`)
    const rootLength = await frame.evaluate(
      () => document.getElementById('root')?.innerHTML.length ?? 0,
    )
    assert.ok(rootLength > 0, `${name} #root rendered empty`)

    if (name === 'XLSX') {
      await frame.waitForFunction(
        () => {
          const canvases = [...document.querySelectorAll('#univer-container canvas')]
          return canvases.some((canvas) => canvas.width > 0 && canvas.height > 0)
        },
        undefined,
        { timeout: 15_000 },
      )
      const nonEntryModules = [
        ...html.matchAll(
          /<script type="application\/x-tandemfolio-module" data-module="([^"]+)"(?![^>]*data-entry="true")>/g,
        ),
      ].map((match) => match[1])
      const lazyModuleId =
        nonEntryModules.find((id) => /locale|zh|en|lang/i.test(id)) ?? nonEntryModules[0]
      assert.ok(lazyModuleId, 'Expected at least one lazy module in XLSX HTML')
      const lazyLoaded = await frame.evaluate(async (moduleId) => {
        const mod = await globalThis.__genofficeImport(moduleId)
        return Boolean(mod && (typeof mod === 'object' || typeof mod === 'function'))
      }, lazyModuleId)
      assert.equal(lazyLoaded, true, `XLSX lazy module ${lazyModuleId} failed to load via __genofficeImport`)
    }

    if (name === 'PDF') {
      const hasMainThreadWorker = await frame.evaluate(
        () => typeof globalThis.pdfjsWorker?.WorkerMessageHandler === 'function',
      )
      assert.equal(
        hasMainThreadWorker,
        true,
        'PDF must pre-register globalThis.pdfjsWorker.WorkerMessageHandler for strict CSP',
      )
      await context.close()

      const standaloneContext = await browser.newContext()
      const standalonePage = await standaloneContext.newPage()
      const standaloneErrors = []
      standalonePage.on('pageerror', (error) => standaloneErrors.push(`pageerror: ${error.message}`))
      standalonePage.on('console', (msg) => {
        if (msg.type() === 'error') standaloneErrors.push(`console.error: ${msg.text()}`)
      })
      await standalonePage.goto(`${baseUrl}/app`, { waitUntil: 'domcontentloaded' })
      await standalonePage.waitForFunction(
        () => (document.getElementById('root')?.innerHTML.length ?? 0) > 0,
        undefined,
        { timeout: 10_000 },
      )
      const minimalPdf =
        '%PDF-1.4\n1 0 obj<< /Type /Catalog /Pages 2 0 R >>endobj\n2 0 obj<< /Type /Pages /Kids [3 0 R] /Count 1 >>endobj\n3 0 obj<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] >>endobj\nxref\n0 4\n0000000000 65535 f \n0000000009 00000 n \n0000000058 00000 n \n0000000115 00000 n \ntrailer<< /Size 4 /Root 1 0 R >>\nstartxref\n182\n%%EOF\n'
      await standalonePage.locator('input[type=file]').setInputFiles({
        name: 'test.pdf',
        mimeType: 'application/pdf',
        buffer: Buffer.from(minimalPdf, 'utf8'),
      })
      await standalonePage.waitForFunction(
        () => document.querySelectorAll('canvas').length > 0,
        undefined,
        { timeout: 10_000 },
      )
      assert.deepEqual(
        standaloneErrors,
        [],
        `PDF file open emitted CSP/runtime errors: ${standaloneErrors.join('; ')}`,
      )
      await standaloneContext.close()
      continue
    }

    assert.deepEqual(errors, [], `${name} emitted CSP or runtime errors: ${errors.join('; ')}`)
    await context.close()
  }
})
