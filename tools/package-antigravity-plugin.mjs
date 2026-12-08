import { realpathSync } from 'node:fs'
import { access, copyFile, cp, mkdir, readFile, rename, rm, writeFile } from 'node:fs/promises'
import { homedir } from 'node:os'
import { basename, dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { buildInlineModuleVaultHtml, inlineSingleFileEditor } from './lib/inline-module-vault.mjs'

const defaultRoot = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const defaultInstallDir = join(homedir(), '.gemini/config/plugins/tandemfolio')

const REQUIRED_SHARED_ASSETS = [
  'dist/server.js',
  'assets/editor/index.html',
  'skills/tandemfolio/references/operations.md',
]

function parseArgs(argv) {
  let install = false
  let installDir = defaultInstallDir
  let outDir = join(defaultRoot, 'out/antigravity/tandemfolio')

  for (const arg of argv) {
    if (arg === '--install') {
      install = true
    } else if (arg.startsWith('--install-dir=')) {
      installDir = resolve(arg.slice('--install-dir='.length))
    } else if (arg.startsWith('--out-dir=')) {
      outDir = resolve(arg.slice('--out-dir='.length))
    } else if (arg === '--help' || arg === '-h') {
      console.log(
        'Usage: node tools/package-antigravity-plugin.mjs [--install] [--install-dir=<path>] [--out-dir=<path>]',
      )
      process.exit(0)
    } else {
      throw new Error(`Unknown argument: ${arg}`)
    }
  }

  return { install, installDir, outDir }
}

async function exists(path) {
  try {
    await access(path)
    return true
  } catch {
    return false
  }
}

async function assertInputsReady(root, allowSharedFallback) {
  const sharedPluginRoot = join(root, 'plugins/tandemfolio')
  const antigravityHostRoot = join(root, 'hosts/antigravity')
  for (const relPath of REQUIRED_SHARED_ASSETS) {
    const absPath = join(sharedPluginRoot, relPath)
    if (!(await exists(absPath))) {
      throw new Error(
        `Missing shared plugin asset: ${relPath}. Run "npm run build" first to populate plugins/tandemfolio/.`,
      )
    }
  }

  if (!allowSharedFallback) {
    for (const relPath of [
      'assets/editors/markdown/index.html',
      'assets/editors/pdf/index.html',
      'apps/sheets/dist/renderer/index.html',
      'apps/slides/dist/renderer/index.html',
      'apps/pdf/dist/renderer/index.html',
    ]) {
      const targetPath = relPath.startsWith('apps/')
        ? join(root, relPath)
        : join(sharedPluginRoot, relPath)
      if (!(await exists(targetPath))) {
        throw new Error(`Missing built asset: ${relPath}. Run "npm run build" first.`)
      }
    }
  }

  const rootPkg = JSON.parse(await readFile(join(root, 'package.json'), 'utf8'))
  const agyManifest = JSON.parse(await readFile(join(antigravityHostRoot, 'plugin.json'), 'utf8'))
  if (typeof rootPkg.version !== 'string' || rootPkg.version.length === 0) {
    throw new Error('Root package.json is missing a valid version.')
  }
  if (agyManifest.version.split('+')[0] !== rootPkg.version) {
    throw new Error(
      `Version mismatch: hosts/antigravity/plugin.json (${agyManifest.version}) !== package.json (${rootPkg.version}).`,
    )
  }

  return rootPkg.version
}

async function installAtomically(assembledDir, installDir) {
  const parentDir = dirname(installDir)
  const dirName = basename(installDir)
  await mkdir(parentDir, { recursive: true })
  const stagingDir = join(parentDir, `.${dirName}.staging-${process.pid}`)
  await rm(stagingDir, { recursive: true, force: true })

  try {
    await cp(assembledDir, stagingDir, { recursive: true })
    const verifyTargets = [
      'plugin.json',
      'mcp_config.json',
      'package.json',
      'dist/server.js',
      'assets/logo.svg',
      'assets/editor/index.html',
      'skills/tandemfolio/SKILL.md',
    ]
    for (const relPath of verifyTargets) {
      if (!(await exists(join(stagingDir, relPath)))) {
        throw new Error(`Staging verification failed; missing ${relPath}`)
      }
    }
    await rm(installDir, { recursive: true, force: true })
    await rename(stagingDir, installDir)
  } catch (error) {
    await rm(stagingDir, { recursive: true, force: true }).catch(() => undefined)
    throw error
  }
}

/**
 * Assembles the Antigravity-specific plugin bundle from shared core artifacts
 * and `hosts/antigravity/`, replacing blob-script module vaults with inline-script
 * bundles so all five editors comply with Antigravity's default CSP.
 */
export async function assembleAntigravityPlugin({
  root = defaultRoot,
  outDir = join(root, 'out/antigravity/tandemfolio'),
  version: overrideVersion,
  install = false,
  installDir = defaultInstallDir,
  allowSharedFallback = false,
} = {}) {
  const sharedPluginRoot = join(root, 'plugins/tandemfolio')
  const antigravityHostRoot = join(root, 'hosts/antigravity')
  const detectedVersion = await assertInputsReady(root, allowSharedFallback)
  const version = overrideVersion ?? detectedVersion

  await rm(outDir, { recursive: true, force: true })
  await mkdir(outDir, { recursive: true })
  await mkdir(join(outDir, 'dist'), { recursive: true })
  await mkdir(join(outDir, 'skills/tandemfolio'), { recursive: true })

  // 1. Copy shared core artifacts from plugins/tandemfolio/ (without Codex manifests).
  await copyFile(join(sharedPluginRoot, 'dist/server.js'), join(outDir, 'dist/server.js'))
  await cp(join(sharedPluginRoot, 'assets'), join(outDir, 'assets'), { recursive: true })
  await cp(
    join(sharedPluginRoot, 'skills/tandemfolio/references'),
    join(outDir, 'skills/tandemfolio/references'),
    { recursive: true },
  )

  for (const noticeFile of ['LICENSE', 'NOTICE', 'LICENSE-UNICODE.txt', 'LICENSE-SPELLING.txt']) {
    const fromRoot = join(root, noticeFile)
    const fromPlugin = join(sharedPluginRoot, noticeFile)
    if (await exists(fromPlugin)) {
      await copyFile(fromPlugin, join(outDir, noticeFile))
    } else if (await exists(fromRoot)) {
      await copyFile(fromRoot, join(outDir, noticeFile))
    }
  }

  // 2. Replace XLSX, PPTX & PDF assets with strict-CSP (zero script-src blob:) builds when dist exists.
  const xlsxDist = join(root, 'apps/sheets/dist/renderer')
  if (await exists(join(xlsxDist, 'index.html'))) {
    await mkdir(join(outDir, 'assets/editors/xlsx'), { recursive: true })
    await writeFile(
      join(outDir, 'assets/editors/xlsx/index.html'),
      await buildInlineModuleVaultHtml(xlsxDist, 'XLSX'),
    )
  }
  const pptxDist = join(root, 'apps/slides/dist/renderer')
  if (await exists(join(pptxDist, 'index.html'))) {
    await mkdir(join(outDir, 'assets/editors/pptx'), { recursive: true })
    await writeFile(
      join(outDir, 'assets/editors/pptx/index.html'),
      await inlineSingleFileEditor(pptxDist),
    )
  }
  const pdfDist = join(root, 'apps/pdf/dist/renderer')
  if (await exists(join(pdfDist, 'index.html'))) {
    await mkdir(join(outDir, 'assets/editors/pdf'), { recursive: true })
    await writeFile(
      join(outDir, 'assets/editors/pdf/index.html'),
      await buildInlineModuleVaultHtml(pdfDist, 'PDF'),
    )
  }

  // 3. Overlay Antigravity host shell files.
  const rawManifest = JSON.parse(await readFile(join(antigravityHostRoot, 'plugin.json'), 'utf8'))
  await writeFile(
    join(outDir, 'plugin.json'),
    `${JSON.stringify({ ...rawManifest, version }, null, 2)}\n`,
  )
  await copyFile(join(antigravityHostRoot, 'mcp_config.json'), join(outDir, 'mcp_config.json'))
  await mkdir(join(outDir, 'assets'), { recursive: true })
  await copyFile(join(antigravityHostRoot, 'assets/logo.svg'), join(outDir, 'assets/logo.svg'))
  await copyFile(
    join(antigravityHostRoot, 'skills/tandemfolio/SKILL.md'),
    join(outDir, 'skills/tandemfolio/SKILL.md'),
  )

  // 4. Ensure Node treats dist/server.js as ESM when launched from the installed plugin dir.
  await writeFile(
    join(outDir, 'package.json'),
    `${JSON.stringify(
      {
        name: 'tandemfolio',
        version,
        private: true,
        type: 'module',
      },
      null,
      2,
    )}\n`,
  )

  if (install) {
    await installAtomically(outDir, installDir)
  }

  return { version, outDir, installDir }
}

async function main() {
  const { install, installDir, outDir } = parseArgs(process.argv.slice(2))
  const result = await assembleAntigravityPlugin({ root: defaultRoot, outDir, install, installDir })
  console.log(`Assembled Antigravity plugin (${result.version}) at: ${result.outDir}`)

  if (install) {
    console.log(`Installed Antigravity plugin to: ${result.installDir}`)
    console.log(
      'Note: If the MCP server "tandemfolio_tf" was already running, restart it via MCP Servers settings or RefreshMcpServers.',
    )
  }
}

if (process.argv[1] && realpathSync(resolve(process.argv[1])) === fileURLToPath(import.meta.url)) {
  main().catch((error) => {
    console.error(error instanceof Error ? error.message : String(error))
    process.exitCode = 1
  })
}
