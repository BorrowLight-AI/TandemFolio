# ADR 0018: Support Antigravity host packaging alongside Codex

- Status: Accepted
- Date: 2026-12-02
- Upstream baseline: `genspark-ai/genoffice@dc4d7e5927864498913b7ba42d0da06cc7cf628e`

## Context

TandemFolio originally shipped only as a Codex plugin (`plugins/tandemfolio/`) targeting Codex
inline/fullscreen MCP App iframes. Supporting Antigravity alongside Codex surfaces four
host-specific constraints without changing document behavior or breaking Codex packaging:

1. Antigravity enforces a 64-character `^[a-zA-Z0-9_-]{1,64}$` limit on generated tool names
   (`mcp_<server>_<tool>`) and defaults plugin MCP tools to lazy discovery unless marked
   `eager: true` in `mcp_config.json`.
2. Antigravity's `aux_pane` entrypoint keeps an interactive side-pane editor open without
   sending `ui/resource-teardown` on inline card collapses, whereas Codex mounts show-tool
   resources inline. Calling `office_show_*` without a `sessionId` in Antigravity can also
   occur from UI panel actions, requiring an optional `sessionId` that creates an isolated
   blank session instead of failing schema validation.
3. Antigravity's sandboxed MCP App iframe loads each HTML document via a `blob:` URL under
   `sandbox="allow-scripts"` (no `allow-same-origin`) and `default-src 'none'; script-src 'unsafe-inline'`
   without `blob:` in `script-src`:
   - `import(blobUrl)` in XLSX/PPTX module vaults and `new Worker('blob:...')` / `import('data:...')`
     in PDF.js are blocked by strict CSP.
   - `localStorage` access without `try/catch` throws `SecurityError`.
   - `new URL(relative, base)` with `import.meta.url` (Vite CSS `?inline` `url(...)` assets in
     Markdown KaTeX CSS) or `document.baseURI` (PDF `ASSET_BASE`) throws `TypeError: Failed to construct 'URL': Invalid URL`
     when `base` is a `blob:https://...` document URL.
   - The host may omit `availableDisplayModes` and cap concurrent `callServerTool` calls at 4.
4. Both platforms share the exact same live-session MCP server, operation registries, and
   five format-owned renderers; maintaining separate forks would drift behavior and parity.
5. Both a source checkout and the recommended release extraction path use `~/Documents/TandemFolio`,
   which collided with the default `DocumentSaveStore` root and risked writing `<format>-<hash>/`
   directories into a repository checkout or release bundle.

## Decision

- Use a **Shared Core + Host Packaging Shell** architecture:
  - Keep `plugins/tandemfolio/` and `.agents/plugins/marketplace.json` purely for Codex with zero
    breaking changes.
  - Keep Antigravity manifest, icon, skill wording, and `mcp_config.json` (`tf` server alias,
    `TANDEMFOLIO_HOST_PROFILE=antigravity`, `TANDEMFOLIO_STATE_DIR=${PLUGIN_DATA}/recovery`, and
    `eager: true` on the 11 public tools) isolated under `hosts/antigravity/`.
- Parameterize runtime differences in the broker and shared host bridge cleanly:
  - `apps/mcp-server/src/host-profile.ts` selects `'codex'` (default, unchanged) or
    `'antigravity'` via `TANDEMFOLIO_HOST_PROFILE`. Under `'antigravity'`, the five
    `office_show_*` tools advertise `com.google.antigravity/ui.entrypoints: [{ "type": "aux_pane", "title": "TandemFolio · ..." }]`
    and accept optional `sessionId` (creating an isolated blank session when omitted).
  - `apps/mcp-server/src/document-save-store.ts` exports `resolveSafeDefaultOutputDirectory`:
    when `TANDEMFOLIO_OUTPUT_DIR` is unset and `~/Documents/TandemFolio` already contains
    non-output files (such as `.git` or `checksums.json`), new document saves automatically
    redirect to a sibling directory (`~/Documents/TandemFolio-Documents`, or `-2`, etc.) and reuse
    it safely across sessions.
  - `packages/host-bridge` exports `safeBrowserStorage` / `readSafeStorageItem` /
    `writeSafeStorageItem` (falling back to per-frame memory only when browser `localStorage` is
    inaccessible or throws, instead of masking clears), limits in-flight `callServerTool` calls to
    4 with a reserved poll slot via `tool-call-limiter.ts`, syncs host theme/CSS variables, and
    treats omitted `availableDisplayModes` in inline mode as `fullscreenAvailable: false`.
  - Renderers remain safe under opaque `blob:` sandboxed frames: bare `localStorage` calls in
    DOCX, Markdown, XLSX, PPTX, and PDF route through `safe-storage`; Markdown print CSS imports
    `katex/dist/katex.min.css?raw` instead of `?inline` (avoiding top-level `new URL(..., import.meta.url)`);
    PDF statically binds `globalThis.pdfjsWorker = pdfjsWorker` (removing `?url` `blob:`/`data:`
    worker loads) and wraps `ASSET_BASE` with a `./pdfjs/` fallback in `view-config.ts`.
- Introduce `tools/lib/inline-module-vault.mjs` and `tools/package-antigravity-plugin.mjs` to
  package strict-CSP single-file Antigravity HTMLs (<= 10 MB per format) by using compressed
  inline-script CJS module vaults (`esbuild` CJS transform + gzip/base64 + runtime `<script>`
  factory registration) for XLSX and PDF and direct single-file inlining for PPTX, DOCX, and
  Markdown, without altering `tools/package-plugin.mjs` or `plugins/tandemfolio/`.
- Extend `tools/package-distribution.mjs`, `distribution/verify.mjs`, `distribution/install.sh`,
  and `distribution/install.ps1` conditionally to stage and verify `antigravity/tandemfolio/`
  alongside `plugins/tandemfolio/` when `hosts/antigravity/` exists, and support
  `--target=codex|antigravity|all` (`-Target` in PowerShell) while keeping `codex` as the
  default.

## Consequences

- Codex workflows, bundle layout, default installer behavior, and existing Codex distribution
  tests remain unchanged.
- All five Antigravity formats render inside `default-src 'none'; script-src 'unsafe-inline'`
  with zero `blob:` script loads and under 10 MB per resource, verified in headless Chromium.
- Dual-host changes touch `hosts/antigravity`, `tools/lib/inline-module-vault.mjs`, and
  `tools/package-antigravity-plugin.mjs`, which are included in
  `tools/release-gate/fingerprint.ts`. Source-current release evidence remains fail-closed and
  must be recaptured through the canonical release gate rather than altered manually.
