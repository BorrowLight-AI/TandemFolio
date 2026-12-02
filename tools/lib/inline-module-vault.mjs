import { readFile, readdir } from 'node:fs/promises'
import { basename, dirname, join, resolve } from 'node:path'
import { gzipSync } from 'node:zlib'
import { transform } from 'esbuild'
import { init, parse } from 'es-module-lexer'

function replaceModuleSpecifiers(source, knownModules) {
  const [imports] = parse(source)
  const replacements = []
  for (const imported of imports) {
    if (!imported.n?.startsWith('./') || !imported.n.endsWith('.js')) continue
    const moduleId = basename(imported.n)
    if (!knownModules.has(moduleId)) {
      throw new Error(`Unknown deferred module: ${imported.n}`)
    }
    if (imported.d >= 0) {
      replacements.push({
        start: imported.ss,
        end: imported.se,
        value: `globalThis.__genofficeImport(${JSON.stringify(moduleId)})`,
      })
    } else {
      replacements.push({
        start: imported.s,
        end: imported.e,
        value: `genoffice-static:${moduleId}`,
      })
    }
  }
  let transformed = source
  for (const replacement of replacements.sort((left, right) => right.start - left.start)) {
    transformed =
      transformed.slice(0, replacement.start) +
      replacement.value +
      transformed.slice(replacement.end)
  }
  // All renderer stylesheets are already inlined into the single-file HTML.
  transformed = transformed.replace(/__vite__mapDeps\(\[[^\]]+\]\)/g, '[]')
  return transformed
}

const inlineModuleVaultBootstrap = `(function () {
  const dependencyNode = document.querySelector('script[data-tandemfolio-module-dependencies]');
  const dependencies = JSON.parse(dependencyNode.textContent);
  dependencyNode.remove();
  const payloadNodes = document.querySelectorAll('script[type="application/x-tandemfolio-module"]');
  const payloads = new Map();
  let entryModule = '';
  for (const node of payloadNodes) {
    const moduleId = node.dataset.module;
    if (!moduleId) continue;
    payloads.set(moduleId, node.textContent || '');
    if (node.dataset.entry === 'true') entryModule = moduleId;
    node.remove();
  }
  const factories = new Map();
  const pendingFactories = new Map();
  const modules = new Map();
  globalThis.__genofficeDefine = function (moduleId, factory) {
    factories.set(moduleId, factory);
  };
  async function inflateText(encoded) {
    const binary = atob(encoded.trim());
    const bytes = new Uint8Array(binary.length);
    for (let index = 0; index < binary.length; index += 1) bytes[index] = binary.charCodeAt(index);
    const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('gzip'));
    return new Response(stream).text();
  }
  async function ensureSingleFactory(moduleId) {
    if (factories.has(moduleId)) return;
    const inflight = pendingFactories.get(moduleId);
    if (inflight) return inflight;
    const task = (async function () {
      const encoded = payloads.get(moduleId);
      if (!encoded) throw new Error('Missing embedded module: ' + moduleId);
      const code = await inflateText(encoded);
      const script = document.createElement('script');
      script.textContent = 'globalThis.__genofficeDefine(' + JSON.stringify(moduleId) + ',function(require,module,exports){\\n' + code + '\\n});';
      document.head.appendChild(script);
      script.remove();
      if (!factories.has(moduleId)) {
        throw new Error('Failed to register module factory: ' + moduleId);
      }
    })();
    pendingFactories.set(moduleId, task);
    try {
      await task;
    } finally {
      pendingFactories.delete(moduleId);
    }
  }
  function collectReachable(rootId) {
    const visited = new Set();
    const stack = [rootId];
    while (stack.length > 0) {
      const current = stack.pop();
      if (visited.has(current)) continue;
      visited.add(current);
      const deps = dependencies[current];
      if (!Array.isArray(deps)) throw new Error('Missing module dependencies: ' + current);
      for (const dep of deps) {
        if (!visited.has(dep)) stack.push(dep);
      }
    }
    return [...visited];
  }
  function execModule(moduleId) {
    const cached = modules.get(moduleId);
    if (cached) return cached.exports;
    const factory = factories.get(moduleId);
    if (!factory) throw new Error('Missing module factory: ' + moduleId);
    const mod = { exports: {} };
    modules.set(moduleId, mod);
    function req(specifier) {
      const depId = specifier.startsWith('genoffice-static:') ? specifier.slice(17) : specifier;
      return execModule(depId);
    }
    factory(req, mod, mod.exports);
    return mod.exports;
  }
  globalThis.__genofficeImport = async function (moduleId) {
    const reachable = collectReachable(moduleId);
    await Promise.all(reachable.map(ensureSingleFactory));
    return execModule(moduleId);
  };
  globalThis.__genofficeModuleVaultReady = globalThis.__genofficeImport(entryModule);
  globalThis.__genofficeModuleVaultReady.catch(function (error) { console.error(error); });
})();`

/**
 * Packages a single-entry Vite renderer bundle with all CSS and JS inlined
 * without `blob:` script URLs, making it compatible with strict MCP App CSP.
 */
export async function inlineSingleFileEditor(dist) {
  let html = await readFile(join(dist, 'index.html'), 'utf8')
  for (const match of [...html.matchAll(/<link[^>]+href="([^"]+\.css)"[^>]*>/g)]) {
    const cssPath = resolve(dist, match[1])
    const css = await readFile(cssPath, 'utf8')
    html = html.replace(match[0], () => `<style>${css}</style>`)
  }
  for (const match of [...html.matchAll(/<script[^>]+src="([^"]+\.js)"[^>]*><\/script>/g)]) {
    const jsPath = resolve(dist, match[1])
    const js = (await readFile(jsPath, 'utf8')).replaceAll('</script', '<\\/script')
    html = html.replace(match[0], () => `<script type="module">${js}</script>`)
  }
  return html
}

/**
 * Packages a split-chunk Vite renderer bundle into an inline-script module vault
 * that inflates gzip payloads and registers factories via `<script>` elements
 * without `URL.createObjectURL` or `script-src blob:`.
 */
export async function buildInlineModuleVaultHtml(dist, format = 'XLSX') {
  await init
  let html = await readFile(join(dist, 'index.html'), 'utf8')

  for (const match of [...html.matchAll(/<link[^>]+href="([^"]+\.css)"[^>]*>/g)]) {
    const cssPath = resolve(dist, match[1])
    const css = await readFile(cssPath, 'utf8')
    html = html.replace(match[0], () => `<style>${css}</style>`)
  }
  html = html.replace(/<link[^>]+rel="modulepreload"[^>]*>/g, '')

  const entryTag = html.match(/<script[^>]+src="([^"]+\.js)"[^>]*><\/script>/)
  if (!entryTag) throw new Error(`Missing ${format} entry module.`)
  const entryPath = resolve(dist, entryTag[1])
  const entryModule = basename(entryPath)
  const assetDir = dirname(entryPath)
  const moduleIds = (await readdir(assetDir)).filter((fileName) => fileName.endsWith('.js'))
  const knownModules = new Set(moduleIds)
  const payloads = []
  const dependencies = {}
  let entryPayload = ''

  for (const moduleId of moduleIds.sort()) {
    let source = await readFile(join(assetDir, moduleId), 'utf8')
    source = replaceModuleSpecifiers(source, knownModules)
    dependencies[moduleId] = [
      ...new Set(
        parse(source)[0]
          .filter((entry) => entry.d === -1 && entry.n?.startsWith('genoffice-static:'))
          .map((entry) => entry.n.slice('genoffice-static:'.length)),
      ),
    ]
    const transformed = await transform(source, {
      format: 'cjs',
      loader: 'js',
      target: 'es2022',
      minifyWhitespace: true,
    })
    const encoded = gzipSync(transformed.code, { level: 9 }).toString('base64')
    if (moduleId === entryModule) {
      entryPayload = `<script type="application/x-tandemfolio-module" data-module="${moduleId}" data-entry="true">${encoded}</script>`
    } else {
      payloads.push(
        `<script type="application/x-tandemfolio-module" data-module="${moduleId}">${encoded}</script>`,
      )
    }
  }
  if (!entryPayload) throw new Error(`The ${format} entry module was not packaged.`)
  html = html.replace(
    entryTag[0],
    () =>
      `${payloads.join('')}${entryPayload}<script type="application/json" data-tandemfolio-module-dependencies>${JSON.stringify(dependencies)}</script><script data-tandemfolio-module-bootstrap>${inlineModuleVaultBootstrap}</script>`,
  )
  return html
}
