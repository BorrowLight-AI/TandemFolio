# Release evidence verification

## December 8 migration-start feature batch, v0.1.0-beta.6

The source-current capture ran at `2026-12-08T09:18:30.560Z` against fingerprint `235bc4e1b317820bc0018143262a839614d63981b68a2cd5da37eee1ff3e0f5d`. Both `approved` and `ready` are true. The gate independently recomputed the fingerprint. Each format supplied 21 cold mounts, 21 opens for each of the three fixture sizes and 21 interactions. The previous `v0.1.0-beta.5` tag resolves to `c6a58331`, so the root, lockfile, Codex manifest and Antigravity manifest use `0.1.0-beta.6` for this candidate.

| Format | Cold start p95 (ms) | Open small / medium / large p95 (ms) | Interaction p95 (ms) | Split-view difference |
| --- | ---: | ---: | ---: | ---: |
| DOCX | 364.992 | 85.5 / 160 / 329.3 | 5.9 | 0.8% |
| Markdown | 282.31 | 14.7 / 71.1 / 498 | 2.7 | 1.1% |
| XLSX | 758.748 | 66.7 / 104.3 / 271.6 | 31.6 | 1.3% |
| PPTX | 302.572 | 129.4 / 160 / 229.1 | 24.5 | 2.0% |
| PDF | 426.562 | 23.8 / 24.3 / 76 | 32.7 | 1.5% |

The 21-sample capture measured a Markdown small-file open median of 13.9 ms and a p95 of 14.7 ms against the 20 ms ceiling. XLSX bootstrap p95 was 421 ms against the 500 ms ceiling. [Raw measurements](release-evidence.json)

Verification covers native Word review copies, Excel table design and What-If samples, PowerPoint DiagramML, Markdown block references and paper palettes, and PDF AcroForm batches. Full per-format behavior and exclusions are in the [December migration record](../docs/migration/upstream-review-2026-12-03.md#12-月-8-日按迁移开始快照补齐五格式缺口).

`npm run check` passed the pinned-source check, operation manifest, types, 5,743 workspace tests, evidence gate, five resource budgets, stdio MCP smoke and production licenses. The standalone DOCX and PPTX engines and PPTX renderer added 2,409 passing tests. One DOCX round-trip test requires a private sample absent from this checkout. Nine macOS distribution tests and both Antigravity strict-CSP checks passed, including mounting the five packaged editors.

The previous candidate passed 278/278 packaged Chromium scenarios locally in 23.1 minutes with zero retries. Its Linux CI run retried three XLSX save-and-reopen scenarios. A controlled cold start reproduced the cause: a queued edit was acknowledged against Untitled.xlsx while the file selected in the editor was still being read. The fix waits for that selected workbook. The new regression checks the acknowledged file name, native Undo and Redo, and the saved worksheet XML. All three affected scenarios, the new regression and the save-reopen ordering regression passed five runs each with retries disabled (25/25). The complete packaged suite now contains 279 scenarios. The Word startup and chart-selection regressions also passed 20/20, and the PowerPoint clipboard regressions passed 15/15. [Main CI](../.github/workflows/ci.yml)

The macOS archive checks extracted both formats into paths containing spaces, verified all 118 manifest entries and exercised the check-only installer for both targets. Each extracted host exposed 26 MCP tools and returned `ready: true` along with the expected migrated operation for each format. Both local archives contain the same 119 files, including `checksums.json`. A byte-for-byte comparison found zero AppleDouble entries. The local ZIP SHA-256 is `1fc8c751a443a1ccd495b7eadf71a881bbba7e663859911e4244faf422aaa03c`. The local tar.gz SHA-256 is `b6ced02d55f8810d1cf737e3ff684c157432617191e525b70abb289f75ec6829`. The GitHub tag workflow performs the Windows and macOS release jobs before publication. [Distribution workflow](../docs/distribution.md)

## December 2 evidence for v0.1.0-beta.5

The five-format formal capture completed at `2026-12-02T08:46:39.038Z` with
`approved: true` and `ready: true`. Its source fingerprint is
`d22d70f517d149c1df94d3401a282041c494e58fac1f447be42e6dda8824d3b6`.
Root `package.json`, `package-lock.json`, Codex `plugin.json`, and Antigravity
`plugin.json` versions are `0.1.0-beta.5`. Captured on `darwin-arm64-chromium`
(Apple M4, 10 logical CPUs, 16 GiB RAM, Chromium `140.0.7339.16`) with
7 cold starts, 7 opens per fixture size, and 21 interactions across all five formats.

| Format | Cold start p95 | Open small / medium / large p95 | Interaction p95 | Visual diff |
| --- | ---: | ---: | ---: | ---: |
| DOCX | 335.483 ms | 90 / 140.8 / 316.8 ms | 6.2 ms | 0.8% |
| Markdown | 375.27 ms | 16.3 / 76.6 / 475.2 ms | 2.8 ms | 0.7% |
| XLSX | 806.759 ms (bootstrap: 469.2 ms < 500 ms) | 73.2 / 142.9 / 376.4 ms | 37.2 ms | 1.3% |
| PPTX | 266.202 ms | 107.2 / 138.5 / 227.8 ms | 24.5 ms | 2.0% |
| PDF | 407.289 ms | 18.4 / 25 / 77.6 ms | 33 ms | 1.3% |

This release adds dual-host Antigravity support (`hosts/antigravity`, strict CSP inline
module vault for XLSX and PDF, `blob:` URL and sandboxed `localStorage` compatibility across
all five renderers, `TANDEMFOLIO_HOST_PROFILE=antigravity`, safe default output directory
collision avoidance, dual-host installers/verifier, ADR 0018, and bilingual Agent install prompts).
Verified by `npm run check`, `npm run test:distribution`, `npm run test:antigravity`, and live
Antigravity `aux_pane` five-format end-to-end checks.

## v0.1.0-beta.4

The repaired five-format formal capture completed at `2026-10-26T03:00:05.330Z` with
`approved: true` and `ready: true`. Its source fingerprint is
`3fc36a39f4158fc7d283da23b1e0b2cd880dccd03df322dc7141be2754952c64`.
Root package, lockfile and plugin manifest versions are `0.1.0-beta.4`.
Every format retains 7 cold starts, 7 opens per fixture size and 21 interactions.
XLSX bootstrap p95 is 458.7 ms under 500 ms; total cold start is 798.208 ms
under 1,400 ms. All five screenshots were reviewed and pass the unchanged
3% comparison ceiling. This release includes the PPTX image and bold CJK layout
repairs described below. GitHub's tag workflow checks the final source and host
suite, then verifies the archive on Windows and macOS before publication.

The first beta.4 workflow (`40255314479`) rejected the browser gate: the PPTX
CJK painted-width fixture differed by 4 px on Linux, and ten XLSX save/undo cases
needed retries. The PPTX fixture now uses 30 pt (40 px) to avoid cumulative
system-font hinting at 42⅔ px; exact one-em bold advances and fractional-size
native metrics remain asserted. The 0.5 px tolerance is unchanged.
Final review also routes the reopen through the existing bounded renderer-commit
helper so a hidden editor cannot strand the new readiness fence. The final
deterministic regression holds the save response and actual workbook data read.
XLSX now fences following commands for the complete Save/reopen lifecycle,
including load-time decoration and native history restoration. A deterministic
browser test reproduced premature ACK while the save reopen was held, then passed
with the fix. The affected ten scenarios plus that regression passed 33/33 across
three no-retry repetitions before final integration verification.
The local complete no-retry host run passed 187/188 scenarios; the remaining
PPTX typed-title scenario exposed Ribbon focus surviving a file picker. Focusing
the File button reproduced it deterministically. The driver now restores body
focus before the native Tab selection shortcut and retains the selection-ready
assertion. That case and the bold CJK browser case then passed 20/20 across ten
no-retry repetitions. Native PPTX render tests pass 249/249.
`npm run check` and the six distribution tests pass. After the final bounded
commit wait, Sheets typecheck and the delayed-save/formula-view browser cases
pass; the formal source-current gate and final archive verification pass again.

## Historical 2026-10-24 verification

### October 24 PPTX repair approval

The source-current five-format capture for the PPTX image/spacing repair is approved. The
unchanged release gate passes and generates `ready: true`. Every format has seven cold starts,
seven opens for each fixture size, and twenty-one interactions. All five split-view artifacts
were reviewed against the existing pinned-source references; no masks or ceilings changed.

- Capture completed: `2026-10-24T11:24:35.186Z`.
- Source fingerprint: `aaa5535a387be49e8acc364ec23cab6d5d1ce38d0fad7a9782ee759c66c9d6ff`.
- Local plugin version: `0.1.0-beta.3+codex.20261024pptx1` (base release version unchanged).
- XLSX bootstrap p95: **401.8 ms < 500 ms**; total cold-start p95: **722.222 ms < 1,400 ms**.
- Production dependency audit: **zero vulnerabilities** after compatible dependency updates.

| Format | Cold start p95 | Open small | Open medium | Open large | Interaction p95 | Visual difference |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| DOCX | 324.73 | 83.9 | 135.6 | 315.7 | 5.2 | 0.9% |
| Markdown | 265.846 | 15.3 | 59.2 | 382.8 | 2.1 | 0.7% |
| XLSX | 722.222 | 74.7 | 110.3 | 366 | 33.2 | 1.3% |
| PPTX | 258.917 | 113.3 | 133.2 | 209.9 | 22.8 | 2.0% |
| PDF | 406.405 | 103.8 | 103.7 | 135.6 | 33.7 | 1.3% |

Times are milliseconds. PPTX now resolves native package images for slide and master rendering,
and full-width bold fallback text no longer gains artificial four-percent advances. Image
replacement/history, inherited decoration, background fills, actual canvas/thumbnail paint, and
save/reopen have focused regressions. This remains a modified community renderer, without a
claim of WPS-identical font substitution or pixel layout.

The initial unapproved capture was rejected because one XLSX bootstrap sample reached
7,326.9 ms, exceeding the existing 500 ms ceiling. Its JSON, log, and artifacts are retained in
`.scratch/pptx-release-validation/`. It was not approved or substituted for the later complete
formal capture. The final capture followed the compatible dependency updates and full unit run;
all fixed budgets pass without a performance-source or threshold change.

The initial production audit found nine vulnerable packages. The final lock uses MCP SDK 1.32.2,
Zod 4.6.7, fast-uri 3.1.9, grpc-js 1.14.6, body-parser 2.4.0, Hono 4.13.13,
ip-address 10.7.4, prosemirror-view 1.42.8, and proxy-addr 2.0.8. No forced major upgrade,
renderer replacement, source pin change, or additional product account/AI flow was introduced.

The complete browser run covered 187 scenarios: 185 passed initially and two exposed missing
readiness guards in the test drivers (PPTX selection before typing; XLSX file-open completion
before the next command). Both cases passed in isolation. The drivers now wait for their existing
native UI state, and each case passed ten subsequent no-retry repetitions. Assertions and editor
behavior were not weakened. Logs retain the initial failures and the twenty successful repetitions.
The native PPTX engine and render suites pass 836 and 247 tests; six distribution tests also pass.

Security-patched direct inlining reached 4,005,437 PPTX bytes and was rejected by package checking.
The existing embedded gzip module vault now carries the complete entry in 1,615,904 bytes under the
unchanged 4 MB ceiling. Its decompressed source and graph checks pass; the final five-format
capture above includes this actual packaged resource. The earlier approved pre-compression
performance capture was invalidated, rather than reused after the packaging source changed.

Final validation completed successfully: `npm run check` (source/manifest checks, all workspace
typechecks and 4,920 assertions with one designed skip, source-current gate, full build, asset
budgets, packaged MCP smoke, and licenses), the separate 836-test PPTX engine and 247-test render
suites, six distribution tests, and the browser coverage/repetitions described above. The final
gate was run again after rebuilding and still passed.

The Codex CLI installed `tandemfolio@personal` as `0.1.0-beta.3+codex.20261024pptx1` at
`/Users/cc/.codex/plugins/cache/personal/tandemfolio/0.1.0-beta.3+codex.20261024pptx1`.
The installed manifest, server, and PPTX resource match the validated repository bytes exactly;
installed-root MCP smoke passes with all 26 tools. The prior installed plugin is backed up in
`.scratch/pptx-release-validation/previous-installed-plugin`. The presentation's SHA-256 was
unchanged by installation. Its separate six-slide update during validation was preserved, not
replaced with the earlier five-slide diagnostic copy. No public release/tag was created.

## Historical approved capture — 2026-09-20

The `v0.1.0-beta.3` source-current five-format capture records `approved: true` and
`ready: true`, including the shared UI-language selector. XLSX bootstrap p95 is
**445.1 ms < 500 ms** (54.9 ms headroom), and total cold-start p95 is
**776.443 ms < 1,400 ms**. No fixed ceiling, sample minimum,
visual reference, or mask was relaxed.

- Capture completed: `2026-09-20T09:23:14.026Z`.
- Source fingerprint: `8582379c493ae56e2b36483d16f058cec3b140b8d4abc4a4b7e59076bbc87ec7`.
- Host: macOS arm64, Apple M4, 10 logical CPUs, 16 GiB RAM.
- Browser: Playwright Chromium `140.0.7339.16`; editor 720 × 900, scale factor 1.
- Every format: 7 cold starts, 7 opens per small/medium/large fixture, 21 interactions.
- All five visual comparisons pass the unchanged 3% limit without masks; the
  reviewed screenshots show each retained editor surface mounted and nonblank.

The first pre-dependency-patch capture attempt timed out waiting for the XLSX first poll.
A subsequent complete unapproved 7/7/21 diagnostic capture, focused XLSX host test,
and formal capture passed. After a clean dependency installation, two captures exceeded
the fixed XLSX bootstrap ceiling while macOS Spotlight indexed the new files. Once that
background load subsided, an independent seven-sample XLSX diagnostic and this final
five-format formal capture passed. Failed captures were never approved or substituted.
The package lock pins patched `fast-uri` 3.1.6, Univer's `nanoid` 5.1.16, and `qs` 6.16.0;
the production `npm audit --omit=dev` result is zero vulnerabilities.
The final-lock `npm run check`, six distribution tests, plugin validation, and staged
`install.sh --check` pass. The locally verified beta.3 ZIP and tar.gz SHA-256 hashes are
`9f9bfbc8404ba6cbe2b4ede0781facad47c958caf3fb63ed6ac5174327d15f6b` and
`f4f6b4ed5c7fab73b3cc313d284367f52db528c6cfdd6583915bc8bf46cfdb98`,
respectively; CI will build and checksum its own platform-independent release archives.

## Historical measurements — 2026-09-20

Times below are nearest-rank p95 in milliseconds. Full summaries, fixture hashes,
memory measurements, phase breakdowns and visual artifact hashes are in the JSON.

| Format | Cold start | Open small | Open medium | Open large | Interaction | Visual difference |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| DOCX | 343.871 | 111.1 | 158.0 | 338.5 | 5.9 | 0.8% |
| Markdown | 273.860 | 16.4 | 63.5 | 395.6 | 3.1 | 0.7% |
| XLSX | 776.443 | 74.7 | 136.4 | 388.0 | 38.5 | 1.3% |
| PPTX | 334.687 | 128.2 | 147.5 | 239.9 | 25.6 | 2.0% |
| PDF | 427.005 | 107.8 | 133.2 | 145.9 | 33.4 | 1.3% |

All five visual comparisons pass the existing 3% limit with no masks. XLSX total
cold start passes its 1,400 ms limit. Bootstrap p95 is 445.1 ms; the exact
phase summaries remain in the JSON evidence.
The capture's other non-fixed ceilings follow the existing p95-plus-20% rule;
the fixed XLSX ceilings and three-percent visual ceiling were unchanged.

## 2026-09-08 XLSX blank-entry optimization and TDD

The XLSX blank-editor entry no longer evaluates the EMF/WMF converter or command-only dialog
surfaces. Metafile decoding remains embedded and loads when workbook media requires it. Formatting,
pivot, formula, page-layout, advanced-filter, chart, equation, screenshot, symbol, and icon dialogs
remain embedded and load when their existing command state opens. A UI-independent symbol helper
keeps Agent and user insertion on the same mounted cell mutation.

RED/GREEN package tests require the metafile converter and 17 named dialog chunks to remain outside
the initial entry but inside the complete self-contained graph. Mounted browser regressions cover
media save/reopen and representative deferred dialogs. The entry fell from about 8.40 MB to
7,860,540 bytes. The complete Sheets suite passes 1,991 tests with one designed skip; the approved
21-sample capture records bootstrap p95 450.9 ms under the unchanged 500 ms ceiling.

## 2026-09-07 XLSX startup-block fix and TDD

The packaged Blob module previously awaited a deferred locale import during module
evaluation and could stall forever with a workbook installed but no canvas. The
locale catalog now loads from `LocaleProvider` after mount and increments a catalog
revision when ready. Required font aliases remain complete before Univer's first
measurement, while the App graph is statically linked into the identity entry and
the operation registry loads on first command dispatch. This removes the circular
Blob-module wait and avoids a second 8.39 MB Blob creation/import without changing
renderer authority or retained languages.

RED/GREEN coverage first reproduced the packaged startup and module-graph failure,
then requires a sub-11 MB identity entry with no startup App chunk, preserved lazy
locale/package modules, and a real staged workbook open. The focused real-browser
suite passes 3/3, the complete XLSX unit suite passes 1,990 assertions in 174 files
with one designed skip, and the seven-sample XLSX candidate records bootstrap p95
491.9 ms before the current approved all-format capture records 467.6 ms.

## 2026-09-07 hidden-renderer command settlement fix

A captured Codex task showed a correct 9×8 XLSX range write remaining active for more than a minute
after an earlier malformed matrix had been rejected. The mounted renderer had received the command
from an already-issued long poll, then waited only for `requestAnimationFrame`; an occluded MCP App
can suspend that callback indefinitely, preventing ACK and making a replayed view's cooperative
handoff fail because the Broker still owns an active command.

The shared renderer-commit boundary now uses the animation frame when available and a 250 ms timer
fallback when painting is suspended. `xlsx.range.set_values` also rejects matrices whose height or
width differs from the target range before calling Univer. RED/GREEN coverage includes the complete
Host Bridge ACK chain with a permanently suspended animation frame, a malformed-then-valid XLSX
registry sequence, and a packaged Playwright case that receives and acknowledges a range command
while the XLSX canvas is offscreen. The full root run passes 4,904 assertions with one designed skip;
Host Bridge passes 49/49, XLSX passes 1,990 plus one skip, and MCP Server passes 392/392.

## 2026-09-08 blank XLSX stylesheet/theme save repair

Task `01a07e95-a365-7e30-bc21-1e0916b5aacb` reached revision 123 with six sheets,
validation, conditional formatting, notes, styles, number formats, and two charts. Save then failed
with `The workbook stylesheet is missing; formatting cannot be saved`. The same package rejected
`xlsx.document.set_theme` because it had no editable theme part. The blank/CSV package generator now
includes standard `styles.xml` and `theme1.xml` parts with their relationships and content types.
The browser package adapter repairs pre-R6-20 blank packages when exact recovery reopens them.

RED/GREEN coverage first reproduced the missing-stylesheet save path, then requires a blank workbook
to add a sheet, data, a native chart, named style, currency number format, and Office theme before a
successful save. The saved ZIP must contain the chart, stylesheet, and theme. The complete XLSX suite
passes 1,991 tests with one designed skip; a 14-sample diagnostic records bootstrap p95 at 494.9 ms,
and the approved five-format capture records 432.0 ms without changing any fixed ceiling.

## Historical 2026-09-04 XLSX startup experiment

Two changes affect only TandemFolio-owned packaging and the browser adapter:

1. Build the embedded modules' static dependency index at packaging time. Inflate
   dependency-free modules directly to a UTF-8 Blob, avoiding a large runtime
   string decode, dependency scan and Blob re-encode. Keep all lazy modules and
   their cached module identity inside the same self-contained resource.
2. Load the ZIP/XML package adapter with `import()` inside the existing async
   `openBuffer`. The native blank worksheet needs no package parsing. First-open
   work remains measured in open-document timing; no renderer is replaced.
3. Keep the critical entry as identity-encoded text in the vault. The vault creates
   its single importable Blob URL without startup base64 or gzip work, so lazy
   chunks can still import the entry's shared exports without a second evaluation.

RED/GREEN: the packaged graph test failed without metadata, then passed; the
on-demand package-I/O test failed while ZIP/XML stayed in the entry, then passed.
A real-browser regression checks concurrent lazy locale imports share the same
module and retain the visible, once-mounted worksheet. Existing open/save/reopen
tests cover the deferred package adapter. No preset, locale, operation, undo path,
startup timing boundary, fixed budget or sample requirement was removed/changed.
For the identity-entry slice, the first data-URL implementation passed all static
package assertions but timed out all three focused browser tests; three isolated
cold repros measured bootstrap at 650.9–699.0 ms. The tightened identity-entry
contract failed first, then the minimal vault change passed 13/13 package tests,
3/3 focused browser tests, and the full 72-case XLSX browser matrix.

| Capture | Scope | Bootstrap median | Bootstrap p95 | Small open p95 |
| --- | --- | ---: | ---: | ---: |
| Before changes | Full five formats | 489.7 | 512.2 | 40.7 |
| Byte path only | XLSX candidate | 491.6 | 510.6 | — |
| Byte path + deferred package I/O | XLSX candidate | 468.6 | 487.6 | 54.1 |
| Same changes, canonical recapture | Full five formats | 477.2 | 521.4 | 50.0 |
| Direct data-URL entry | Three cold repros | 650.9–699.0 | — | — |
| Identity entry, first candidate | XLSX candidate | 421.0 | 423.5 | 66.9 |
| Identity entry, repeat candidate | XLSX candidate | 417.5 | 422.7 | 47.4 |
| Identity entry, approved capture | Full five formats | 420.2 | 432.5 | 50.1 |

All candidate rows use seven cold starts except the explicitly labelled three-run
data-URL repro. The two independent identity candidates agree within 0.8 ms at p95;
the complete approved capture remains below the fixed ceiling with 67.5 ms headroom.
The failed data-URL experiment is not retained. First-open work remains visible in
the open-document columns rather than being shifted outside the measured contract.

The [pre-change bundle](before-xlsx-bootstrap.tar.gz) preserves the previous
JSON, actual images, source manifest and inherited references. The
[targeted candidates](xlsx-startup-candidates.tar.gz) preserve both diagnostic
JSON/image sets at their original relative paths. These archives are historical
evidence, not plugin distribution packages or current release authority.
The two passing identity candidates and their visual artifacts are preserved in
[identity candidates](xlsx-identity-candidates.tar.gz); the approved five-format
JSON remains the sole current release authority.

The rebuilt XLSX HTML is 12,818,430 bytes (budget 21,000,000); its rewritten entry
inflates to 9,944,299 bytes (budget 11,000,000). All 197 embedded modules have
resolvable static dependency metadata. The post-build source fingerprint still
matches the canonical capture; rebuilding did not invalidate the evidence.

## Historical beta.2 verification and TDD changes

- RED: the retained XLSX print-area Ribbon scenario intermittently kept the
  host selection at `A1` after the Name Box submitted `B2:D8`. The Go To kernel
  started `endEditingAsync(true)` without awaiting it, so a late edit completion
  could restore the old selection. GREEN: Name Box and Go To now await the edit
  commit before setting the active range. The ordering regression passes, the
  complete Sheets suite passes **1,992 tests with one designed skip**, and the
  original browser scenario passes **5/5** with retries disabled.
- RED: the complete browser gate exposed a second XLSX test race: reopened
  persistence checks wrote the source value back to `A1`, so Univer could
  correctly deduplicate the no-op and leave Save disabled. GREEN: every such
  persistence trigger now writes a distinct `B2` value. The failing print-scale
  scenario passes **10/10** with retries disabled; this hardens 14 tests sharing
  the same pattern without changing product behavior.
- The real-host Playwright gate now uses one worker. Its lifecycle cases restart
  the shared Broker, so cross-file execution could cancel another format's file
  picker or leave XLSX save/undo controls disabled. The fixed per-test timeout
  remains unchanged; serialization removes the shared-state race instead of
  hiding it with a larger timeout.
- RED: a capture launched by the macOS Codex app inherited background scheduling
  and pushed XLSX bootstrap beyond its fixed ceiling. GREEN: the release capture
  process removes only that inherited background policy with `taskpolicy -B` on
  macOS; other platforms remain unchanged. The approved 21-sample capture passes
  the original 500 ms bootstrap ceiling without discarding samples.
- Restored the upstream source/visual manifest and retained the existing 28 PNG
  references by removing their accidental ignore rule. No snapshots were updated.
  See [visual review](visual-review.md) for their provenance and limitations.
- RED: `capture --describe` failed when the visual manifest was missing. GREEN:
  defer manifest loading until actual capture; the CLI regression now executes in
  an isolated checkout with no release files.
- RED: `upstream:check` found the configured source pin missing from `AGENTS.md`.
  GREEN: record the existing pin, without changing it or any product rule.
- RED: PDF/XLSX recovery tests counted the newly required clean-import checkpoint
  as the first edit. GREEN: await that checkpoint, then require exactly one more
  per dirty version and no repeat after the recovery interval.
- RED: the capabilities integration test required unconditional `ready: true` even
  with failed evidence. GREEN: assert the public capability response follows the
  generated all-format decision. The release gate and archiver remain fail-closed;
  this changes a stale test expectation, not release authority or product behavior.
- Release CLI/provenance/gate tests: 20 passed. Distribution tests: 6 passed.
- The Name Box repair run completed **179 passed plus one flaky retry**
  in 12.9 minutes and captured the exact stale-selection failure. The prior
  complete release-host run passed **180/180** with one worker; the repaired
  scenario passes 5/5 without retries. A subsequent complete run passed all
  product scenarios but exposed the separate print-scale no-op trigger above;
  that focused case passes 10/10 without retries. The final source-current
  browser gate passes **180/180 in 12.5 minutes with retries disabled**.
- Post-optimization `npm run check` passed end to end: upstream configuration,
  operation manifest, all-workspace typecheck, and all workspace unit/integration
  suites passed (**4,909 passed, one designed skipped test**, including
  MCP-server 395/395); release gate, five-format build, resource ceilings,
  packaged MCP smoke (26 tools), and dependency licenses also passed.
- Before the identity-entry slice, the full browser run passed **176/176** in
  7.9 minutes. Against the rebuilt identity-entry resource, all **72/72** XLSX
  community browser cases passed in 8.8 minutes, and the three focused startup,
  lazy-module, and offscreen-resume cases passed separately. These cover real
  open/save/reopen, native Ribbon and MCP operations, shared undo, package
  structure, and the single mounted runtime. No snapshot was updated.
- The rebuilt source fingerprint equals the newly approved evidence fingerprint.
  The staged package verifier and documented macOS `bash ./install.sh --check`
  path pass. Final `v0.1.0-beta.2` SHA-256 hashes are
  `565fe4b80e4d5cc965c1afbd51d556c617575ebee05c564c0b197346acf0157f`
  for ZIP and
  `758386c167e49d8247112a52ae2a50e68ffc9a67e132279b811cfe45ebf625c3`
  for tar.gz.
- In the earlier verification, DOCX password protection timed out while suites
  ran concurrently; isolated rerun passed without code/timeout changes. The current
  full unit run passed and was not run concurrently with the browser suite.
- The source fingerprint, all ten baseline/current PNG hashes, and every format's
  actual 7/7/21 measurement counts were independently checked after capture.
- `release:gate` exits 0 with `ready: true` and writes an all-format true projection.

### Remaining work at the beta.2 verification date

Keep the release source frozen and ensure the final build retains fingerprint
`8582379c493ae56e2b36483d16f058cec3b140b8d4abc4a4b7e59076bbc87ec7`.
The Windows/macOS native installation jobs still require a real GitHub Actions
run; local macOS checks do not certify Windows. The release tag workflow must
pass those platform jobs before its GitHub prerelease is treated as published.
