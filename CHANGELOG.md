# Changelog

All notable changes to `kaos-office` are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Security

- **Minimum versions raised past known vulnerabilities.** `lxml>=6.1.0`, and
  `pillow>=13.0.0` is now a direct requirement, because `python-pptx` reads
  embedded pictures through it and accepts any version. The lock file also
  moves to fixed releases of `certifi` and `pyjwt`.

## [0.1.7] — 2026-09-23

### Fixed

- **`[mcp]` extra now requires `kaos-mcp>=0.1.5`.** Earlier kaos-mcp releases
  leave `mcp` unbounded, so an install could resolve `mcp` 2.x, which removed
  `mcp.server.fastmcp`, and `import kaos_mcp` failed. kaos-mcp 0.1.5 pins
  `mcp<2`.

## [0.1.6] - 2026-06-26

### Added

- **PPTX embedded image bytes.** `parse_pptx` now inlines each embedded
  picture's bytes as a `data:image/<fmt>;base64,...` URI by default, instead
  of emitting a bare `pptx://name.ext` placeholder. This brings PPTX to parity
  with the DOCX reader so downstream OCR / VLM / writers can reach the image
  content. A new `image_src_builder` keyword on `parse_pptx`
  (`(bytes, fmt, index) -> str`, the same contract as
  `kaos_office.docx.reader.parse_docx`) lets callers route bytes to out-of-band
  storage (e.g. a VFS / artifact store) instead. When a picture's bytes can't
  be read, the reader falls back to the previous `pptx://name.ext` reference.

## [0.1.5] - 2026-06-23

### Changed

- Demote routine "wrote ..." success logs in the DOCX, PPTX, and XLSX
  writers from `INFO` to `DEBUG`. Writing a document is an expected,
  per-call operation, so it should not log at `INFO` by default. The
  benign "image src not embeddable, emitting alt text" fallback notice is
  likewise demoted to `DEBUG`. Combined with the `kaos-core` logging fix,
  `write_docx`/`write_pptx`/`write_xlsx` now produce no console output
  unless an application configures logging.

## [0.1.4] — 2026-05-29

DOCX redline generation (`compare_docx`, `write_redline`, CLI, MCP) plus
reader fixes for tracked changes after lists and inside headings. Raises
the `kaos-content` floor to `>=0.1.3` for `compare_documents`.

### Changed

- **`kaos-content` dependency floor raised to `>=0.1.3,<0.2`** — the
  redline surface is built on `kaos_content.compare_documents`, added in
  kaos-content 0.1.3.

### Added

- **DOCX redline generation: `compare_docx` and `write_redline`.** Compare
  two Word documents and produce a `ContentDocument` whose differences are
  expressed as native tracked changes — word-level insertions/deletions
  inside changed paragraphs, block-level insertions/deletions, and
  (by default) move detection. `write_redline(original, revised, output)`
  writes the result straight to a `.docx` Word opens with tracked changes.
  Both are re-exported at the package top level and from
  `kaos_office.docx`. Built on the new `kaos_content.compare_documents`
  engine (pure Python, no new dependencies).
- **CLI: `kaos-office redline ORIGINAL REVISED OUTPUT`.** Writes a
  tracked-changes redline DOCX. Flags: `--author`, `--no-moves`,
  `--force`, and `--json` (envelope reports revision counts by type).
- **MCP tool `CompareDocxTool` (`kaos-office-redline-docx`).** Compares
  two DOCX inputs (filesystem paths, `kaos://artifacts/<id>` URIs, or
  session-VFS paths) and writes a redline DOCX, registering it as an
  artifact. Joins the `authoring` tool group, bringing
  `register_office_tools` to **18 tools** (4 writers).

### Fixed

- **DOCX reader: headings now preserve inline structure.** Headings were
  built from a flattened plain-text string, which discarded all inline
  content — silently dropping tracked changes inside an edited heading (a
  redlined heading showed no change and accept/reject could not reproduce
  either side) and losing run formatting (bold, links) in headings. The
  reader now builds headings from their collected inlines, so heading
  redlines round-trip and heading formatting survives. Plain headings are
  unchanged (still a single text run).
- **DOCX reader: a body-level tracked-change block (`w:ins` / `w:del` /
  `w:moveFrom` / `w:moveTo`) immediately following a list now closes the
  list before opening its revision wrapper.** Previously the revision
  `Div` was spliced into the still-open `OrderedList` / `BulletList` as a
  stray child and failed `ListItem` validation on build — surfaced by
  redline output that places block revisions next to lists. The reader
  now flushes open lists at the revision boundary, mirroring the table
  and section-break handling.

## [0.1.3] — 2026-05-26

Corpus-stress S19 / S16 fix: XLSX reader now handles all three OPC
relationship-target forms (absolute, parent-relative, source-relative)
via a shared resolver. Before this change, openpyxl-produced workbooks
(which use absolute relationship targets) were silently dropped — every
sheet vanished and `parse_xlsx` returned `tables=[]` on a valid file.

Closes corpus-stress Failure 1 in
`kaos-modules/docs/plans/2026-05-26-corpus-stress-5-failure-resolution.md`.

### Added

* `kaos_office.opc.path.resolve_part_target(source_part, target)` —
  ECMA-376 §9.3.2 OPC part-name resolver. Handles absolute
  (`/xl/...`), parent-relative (`../media/...`), and source-relative
  (`worksheets/sheet1.xml`) targets uniformly. Raises
  `InvalidRelationshipTarget` for malformed inputs and parent-walks
  above the package root. Public so other OOXML readers (in this
  package and downstream) can use the same logic.

### Fixed

* `kaos_office.xlsx.native.parse_xlsx_native` — previously did
  `f"xl/{rel.target}"` which produced
  `xl//xl/worksheets/sheet1.xml` when `target` was absolute (the form
  openpyxl emits). The naive concat failed `pkg.has_part` and the
  sheet was silently skipped. Now routes through
  `resolve_part_target` so absolute / relative / parent-relative all
  resolve correctly.
* `kaos_office.xlsx.reader.list_sheets` — same bug, same fix.
* `kaos_office.pptx.smartart` — re-uses `resolve_part_target` instead
  of an inline copy of the same resolver logic. Behaviour-preserving.

### Tests

* `tests/unit/test_opc_path.py` (15 tests) — pin the resolver
  contract on all three target forms, source-dir edge cases (package
  root, empty source), parent-walks-above-root error path, and the
  openpyxl-style absolute regression.
* `tests/unit/test_xlsx_reader.py::test_openpyxl_workbook_round_trips`
  — end-to-end regression: build a workbook with openpyxl, parse via
  the native reader, assert table + cell values survive. Skips
  cleanly when openpyxl is not installed (it lives in the optional
  `[xlsx]` extra).

## [0.1.2] — 2026-05-25

CS-B1 fix: drop suffix-driven MIME allowlist in office path resolver
so DOCX/PPTX/XLSX files saved under a wrong extension are accepted
and content-sniffed downstream instead of being rejected up front.

### Changed — `resolve_office_input` no longer passes `allowed_mime_types`

Mirrors the kaos-pdf 0.1.2 fix (commit 406ba2a). The kaos-core
resolver guesses MIME from the filename SUFFIX only, so a real DOCX
saved as ``contract.pdf`` (which attorneys do constantly) was
rejected with ``"appears to be 'application/pdf'; this tool requires
DOCX"`` even though the bytes were valid OOXML. The suffix-driven
gate is the wrong layer — actual content sniffing happens downstream
in the docx/pptx/xlsx parsers and in `kaos_nlp_core.content_type`.

Surfaced by the corpus-stress suite (S10) on 2026-05-24:
extension-spoofed DOCX content inside a `.pdf` filename now parses
successfully when the agent routes to `kaos-office-parse-docx`.

`_MIMES_BY_FORMAT` mapping retained for callers that want to
content-sniff bytes post-resolve and emit a friendlier
"try kaos-pdf-extract-parse instead" error when bytes don't match.

## [0.1.1] — 2026-05-23

audit-04 remediation bundle: F-001 PPTX base dep, F-002 writer re-export, Family D classifier.

### Changed — `python-pptx` promoted to a base dependency

Closes audit-04/kaos-office.md F-001. `pyproject.toml` previously
kept `python-pptx>=1.0` only under the `[pptx]` extra (scoped to the
writer at 0.1.0a1). But `parse_pptx()` is part of the package's
advertised core surface — the README lists PPTX alongside DOCX and
XLSX in the quick-start, 5 read-only PPTX MCP tools call into
`kaos_office.pptx`, and the kaos-ui SPA upload parser invokes
`parse_pptx()` directly. Users on the documented base install hit
`ImportError: python-pptx` before any file validation.

Now declared as a base runtime dep. `[pptx]` remains a (no-op)
backwards-compatible alias; existing `pip install
'kaos-office[pptx]'` install commands still work.

README quick-start + concept section updated to describe four base
deps (was three) and to clarify `[pptx]` is a no-op alias.

Behavioral break: zero. The base install gets ~1.5 MB larger; nothing
that previously worked stops working.

### Changed — F-002 writer re-export

- **audit-04 F-002 writer re-export.** Top-level `kaos_office.__all__`
  now exposes the four writer / list helpers that the parser side
  already used: `write_docx`, `write_pptx`, `write_xlsx`, and
  `list_sheets`. Pre-fix the parser surface (`parse_docx`,
  `parse_pptx`, `parse_xlsx`) was re-exported at the top level while
  the matching writers were reachable only via the subpackages — an
  asymmetric facade the audit flagged as Family E `__all__` drift.
  Re-exports go through `kaos_office.docx`, `kaos_office.pptx`, and
  `kaos_office.xlsx` so the existing lazy `python-pptx` ImportError
  wrapper for `write_pptx` is preserved.

### Tests

- `tests/unit/test_writer_reexport.py` — pins identity (top-level IS
  the subpackage object), `__all__` membership, and the parser /
  writer symmetry contract so a future refactor can't quietly reopen
  the asymmetry.


## [0.1.0] — 2026-05-20

### Released

- 0.1.0 GA — WU-L of GA plan. First stable release. Public API frozen.
- Pin floor raised to `>=0.1.0,<0.2` across all kaos-* runtime and
  optional dependencies. Refreshed `uv.lock` to pick up the 0.1.0
  line of every upstream.

### Internal

- WU-L of the 0.1.0 GA plan
  (`kaos-modules/docs/plans/2026-05-20-0.1.0-ga-plan.md`).


## [0.1.0rc1] — 2026-05-20

### Changed

- Pin floor raised to `>=0.1.0rc1,<0.2` across kaos-* runtime and
  optional dependencies (`kaos-core`, `kaos-content[markdown]`,
  `kaos-mcp`, `kaos-nlp-core`). Refreshed `uv.lock` to pick up the
  rc1 line of every upstream.

### Internal

- WU-J of the 0.1.0 GA plan
  (`kaos-modules/docs/plans/2026-05-20-0.1.0-ga-plan.md`).
  Release candidate; freezes the public API for `kaos-office`
  ahead of 0.1.0 GA.


## [0.1.0a8] — 2026-05-20

### Changed

- Bumped minimum `kaos-core` to `0.1.0a12` (post-URI-redesign +
  Capability type). kaos-office does not use the URI redesign
  directly — the bump aligns the supported floor with the rest of
  the kaos-* DAG ahead of 0.1.0 GA.
- Refreshed `uv.lock` to pick up `kaos-core 0.1.0a12` and
  `kaos-nlp-core 0.1.0a8`.

### Internal

- WU-F.5 of the 0.1.0 GA plan
  (`kaos-modules/docs/plans/2026-05-20-0.1.0-ga-plan.md`):
  catch-up to kaos-core 0.1.0a12.

## [0.1.0a7] — 2026-05-18

### Added

- **`kaos_office.docx.numbering` is now a package**, replacing the
  single-file module of the same name. New public surface:
  - `NumberingDefinitions` — the parsed schema. Resolves
    `(num_id, ilvl)` to a `LevelDefinition`, honoring
    `<w:lvlOverride>` / `<w:startOverride>`.
  - `NumberingState` — running counter machine. Emits the rendered
    visible label (`"11."`, `"(a)"`, `"11(a)(i)"`) for each numbered
    paragraph as the reader streams the document.
  - `parse_numbering_xml(numbering_xml_bytes) -> NumberingDefinitions`
    — replaces ad-hoc XML parsing scattered across the resolver.
  - `format_number(value, num_fmt)` and `format_lower_letter`,
    `format_lower_roman`, `format_upper_letter`, `format_upper_roman`,
    `format_ordinal`, `format_decimal_zero` — converters for visible
    numerals. Excel-style letter wraparound (`z → aa`) and Roman
    boundary cases are explicitly tested.
  - `is_ordered_format`, `BULLET_CHAR` re-exported for convenience.
- **`NumberingResolver`** preserves its 0.1.0a6 public API
  (`from_xml`, `is_ordered`, `get_format`, `has_numbering`) as a thin
  shim over `NumberingDefinitions` so existing callers continue to
  work unchanged. New code should prefer `NumberingDefinitions` +
  `NumberingState` because they expose the rendered label, not just a
  list-type boolean.
- **OOXML namespace constants** for the newly-parsed elements:
  `W_LVL_TEXT`, `W_START`, `W_LVL_RESTART`, `W_LVL_OVERRIDE`,
  `W_START_OVERRIDE`, `W_IS_LGL`, `W_SUFF`, `W_LVL_JC`.
- **`<w:pStyle>`-linked numbering** — paragraphs that inherit
  numbering through their paragraph style (no inline `<w:numPr>`)
  now pick up the rendered label. Firm templates routinely link
  "Heading 1" to a numbering definition so document authors get
  "Article 1.", "Article 2." automatically without manual numPr
  maintenance; before this change those headings parsed without
  labels. `NumberingDefinitions.resolve_pstyle(style_id)` does the
  lookup; `_handle_paragraph` consults it when no inline numPr is
  present.
- **International numbering formats** added to the converter table:
  `hebrew1`, `arabicAlpha`, `chineseCounting` (also
  `chineseCountingThousand`), `aiueo`, and `iroha`. Each is
  exercised by the formatter unit tests and the `format_number`
  dispatch test. Remaining Word formats (`hindi*`, `korean*`,
  `thai*`, `vietnamese*`, `ordinalText`, etc.) fall through to the
  decimal fallback with a structured warning, ready for incremental
  addition when fixtures surface.
- **`kaos-office-search` and `kaos-office-search-pptx` result dicts**
  now include `path: list[str]` per hit — the structural breadcrumb
  (root-first, INCLUDING the immediate section) for the matched
  paragraph or slide. Empty list is the explicit "no enclosing
  heading" contract; downstream agents MUST NOT invent section
  identifiers for hits with empty `path`. See
  `kaos-modules/docs/plans/persona-matrix-followups.md` §4.

### Changed

- **kaos-content floor raised to `>=0.1.0a12`** to pick up the
  structural-breadcrumb contract on `SearchResult.path` /
  `DocumentView.block_path()` AND the new `numbering_label` field on
  `Paragraph` / `Heading` / `ListItem`. The DOCX reader populates
  `numbering_label` with the rendered visible numeral from
  `word/numbering.xml` (e.g. `"Section 11."`, `"(a)"`, `"11(a)(i)"`),
  the writer round-trips them as plain-text run prefixes, and the
  serializers in kaos-content emit them verbatim.
- **DOCX reader populates `numbering_label`** on `Heading`,
  `Paragraph`, and `ListItem` AST nodes. `ParseContext` now carries
  a `NumberingState` alongside the existing `NumberingResolver`; for
  each paragraph carrying `<w:numPr>` with a non-zero `numId`, the
  rendered visible label is resolved in document order and attached
  to the AST node. Headings that inherit numbering through Word's
  auto-numbering machinery (the common legal pattern: `Section 11.
  GOVERNING LAW`) now carry the attorney-citable label that the
  previous reader silently dropped. List items receive the same
  treatment, replacing the silent fall-through to position-based
  recomputation downstream.
- **DOCX writer preserves `numbering_label` round-trip.** When a
  `Heading`, `Paragraph`, or `ListItem` carries a rendered numbering
  label (set by the reader from `numbering.xml`), the writer bakes
  the label as a plain-text run prefix on the paragraph so the
  round-tripped DOCX renders the same attorney-citable token. The
  pragmatic trade-off (versus reconstructing a full `<w:abstractNum>`
  per pattern) is that Word's edit-time renumbering no longer
  applies to imported sections — acceptable for review / redline
  workflows where the document is the source of truth, not a
  regenerable template. Round-trip tests under
  `tests/unit/test_docx_numbering_roundtrip.py` exercise all three
  fixture shapes (decimal / NDA / legal-outline).

Stages 1c (search-path) + 2-7 (docx-numbering-resolution) of the
respective plans under `kaos-modules/docs/plans/`.

## [0.1.0a6] — 2026-05-17

### Changed

- **kaos-core floor raised to `>=0.1.0a10`** to pick up the URI
  contract redesign (bare names route through
  `context.default_vfs_namespace`; `file://` and `vfs://` schemes).
  See `kaos-modules/docs/plans/uri-contract-redesign.md`. The 15
  file-input tools route through `resolve_input_path` as
  pass-throughs; no synthetic bare names internally.
- **Tests migrated to the new URI contract.** Test fixtures and
  nonexistent-path literals in `tests/unit/test_tools.py`,
  `tests/unit/test_pptx_tools.py`,
  `tests/integration/test_mcp_office_pipeline.py`, and
  `tests/integration/test_mcp_xlsx_pipeline.py` now supply
  `file:///abs/path` URIs (via `Path.as_uri()`) instead of bare
  absolute strings, mirroring how MCP clients will pass
  trusted-source filesystem paths under the new contract. No
  production code change in `kaos-office` itself — `tools.py` was
  already a pure pass-through to `resolve_input_path`.

## [0.1.0a5] — 2026-05-17

### Changed

- **All 15 file-input MCP tools now route their `path` parameter
  through `kaos_core.path_resolver.resolve_input_path()`** via a new
  internal adapter `kaos_office._path_resolver.resolve_office_input()`.
  Previously every tool ran `Path(path_str).exists()` against the
  process CWD, which made files uploaded into `KaosRuntime.vfs` by a
  host UI (e.g. `kaos-ui`'s single-user-chat SPA) invisible — agents
  saw an unbroken sequence of "File not found" errors and were at risk
  of hallucinating answers from zero successful reads. Affected tools:
  `kaos-office-parse-docx`, `kaos-office-get-text`,
  `kaos-office-get-markdown`, `kaos-office-metadata`,
  `kaos-office-search` (DOCX); `kaos-office-parse-pptx`,
  `kaos-office-list-slides`, `kaos-office-get-slide`,
  `kaos-office-search-pptx`, `kaos-office-get-slide-notes` (PPTX);
  `kaos-office-parse-xlsx`, `kaos-office-list-sheets-xlsx`,
  `kaos-office-get-sheet-xlsx`, `kaos-office-xlsx-metadata` (XLSX);
  and `kaos-office-write-pptx`'s optional `template_path`. Each tool's
  `path` schema description now advertises that
  `kaos://artifacts/<id>` URIs and session-VFS paths are accepted in
  addition to filesystem paths. Parse-* tools that materialise a new
  derived artifact now thread `source_artifact_id` / `source_body_uri`
  into their `structuredContent` when the input came from the
  artifact store, so the SPA's ArtifactCard renders the original
  upload's id rather than a fresh derived one. Stage 1 of
  `kaos-modules/docs/plans/vfs-blind-tools-audit-and-fix-plan.md` —
  upstream fix for the production hallucination incident where every
  SPA-uploaded `.docx` was invisible to the entire office tool set.
  Behavior for absolute filesystem paths is unchanged (the resolver's
  filesystem branch is a passthrough). New unit tests:
  `tests/unit/test_vfs_path_resolution.py` (15 cases — one per
  affected read tool plus the WritePptx template path).
- **Pinned `kaos-core>=0.1.0a9,<0.2`** (was `>=0.1.0a1`). The 0.1.0a9
  release ships `kaos_core.path_resolver`, which the new adapter
  depends on.

## [0.1.0a4] — 2026-05-15

### Added — documents + authoring registration entry points (PRD PR 1)

- **`register_office_documents_tools(runtime)`** — registers the 14
  read-only Office tools (DOCX / PPTX / XLSX parsers, listers,
  getters, metadata inspectors, BM25 searchers). Pins the
  SessionToolSet `documents` group entry point.
- **`register_office_authoring_tools(runtime)`** — registers the 3
  Office writers (`kaos-office-write-docx` /
  `kaos-office-write-pptx` / `kaos-office-write-xlsx`). Pins the
  SessionToolSet `authoring` group entry point: denied by default
  at the ceiling and opted into per-session for drafting workflows.
- **`register_office_tools(runtime)`** is now a backward-compatible
  union — every existing caller continues to see the same 17 tools
  with the same names and schemas.

Motivated by `kaos-modules/docs/internal/dynamic-tool-planning-prd.md`
§4 ("PR 1 — catalog expansion"). Purely additive: no tool name,
schema, or behavior changes.

## [0.1.0a3] — 2026-05-15

### Fixed

- **`kaos-office-parse-xlsx`'s `sheets` parameter now declares its
  element type.** Previously the schema was `type=array` with no
  `items`, which OpenAI's strict JSON Schema validator rejected
  with HTTP 400 `invalid_function_parameters`. The whole tool
  catalog for the turn was lost. Now `items: {type: "string"}` so
  the LLM gets a precise contract for sheet names. kaos-core
  0.1.0a7's defensive `items: {}` floor is belt + suspenders.

### Added

- **`[mcp]` extra restored.** kaos-office's pyproject originally
  declared the `[mcp]` extra absent at 0.1.0a1 because `kaos-mcp`
  wasn't on PyPI yet and `uv lock` refuses to resolve unresolvable
  declared extras (F009 #4). `kaos-mcp` shipped (now at 0.1.0a3), so
  the extra is back: `pip install kaos-office[mcp]` (or
  `uv add kaos-office[mcp]`) now pulls in
  `kaos-mcp>=0.1.0a3,<0.2` for the FastMCP-backed
  `kaos-office-serve` runner and the MCP integration tests.

### Fixed

- **CI: nightly integration tests now install the `mcp` extra.** The
  scheduled-only `integration tests` job in `security.yml` failed
  collection on `test_mcp_office_pipeline.py` /
  `test_mcp_xlsx_pipeline.py` with
  `ModuleNotFoundError: No module named 'kaos_mcp'` because the
  job ran `uv sync --group dev` without the (then-missing) extra.
  Now syncs with `--group dev --extra mcp` so the MCP-bridge tests
  can import `kaos_mcp`. Push/PR runs are unchanged (the integration
  job is `if: github.event_name == 'schedule' || workflow_dispatch`).


### Fixed

- **Tests: Windows-x64 leg failed on hardcoded POSIX tempfile path.**
  ``tests/unit/test_reader.py::_parse_from_body`` wrote its synthetic
  DOCX to ``Path("/tmp/test_reader.docx")``. On Windows this resolved
  to ``\\tmp\\test_reader.docx`` (a non-existent drive-root path) so
  every DOCX reader test failed with ``FileNotFoundError``. Switched
  to ``tempfile.mkstemp(suffix=".docx")`` so the path lives under
  ``%TEMP%`` on Windows and ``/tmp`` on POSIX. No production code
  change. Files: ``tests/unit/test_reader.py``.
### Security

- **vulture (dead-code scan) now runs in pre-commit + CI alongside
  the existing bandit job.** New `vulture` hook in
  ``.pre-commit-config.yaml`` mirrored by a new ``vulture (dead-code
  scan)`` job in ``security.yml``. `--min-confidence 100` with the
  shared `--ignore-names` list for names vulture can't infer from
  the import graph (framework callbacks, OAuth/OIDC field names,
  signal handlers, MCP `_meta` keys). Also lands the existing
  bandit hook in pre-commit (it was only in CI before). Both pass
  clean. Mirrors the rollout from kaos-core.
### Changed

- **uv.lock is now tracked in git.** Previously gitignored at v0.1.0a1
  because the ``[mcp]`` optional extra (and the ``kaos-mcp`` dev
  dependency) referenced a sibling not yet on PyPI; ``uv lock``
  couldn't resolve them. ``kaos-mcp`` shipped (0.1.0a2), so the
  original gating reason no longer applies. Tracking the lockfile
  gives reproducible local dev environments, lets Dependabot surface
  sibling-version bumps as PRs, and makes the supply-chain pin set
  publicly auditable. Mirrors the org-wide convention being adopted
  across all 16 kaos-* repos.

## [0.1.0a2] — 2026-05-08

CI supply-chain hardening (audit-02 F7) and SECURITY.md polish (audit-02
F8). No source code or public API changes.

### Security

- **F7: CI supply-chain hardening.** `.github/workflows/security.yml`
  pins the gitleaks Docker image to `v8.21.2` (no longer tracking
  `:latest`), adds a Bandit static-analysis job (medium severity /
  medium confidence; `B101,B404,B603,B607` skipped), and runs the
  integration suite on `schedule` and `workflow_dispatch` so
  cross-package regressions surface against `main` even though the
  unit gate stays the PR fast path. SHA-pinning of GitHub Actions
  themselves remains a follow-up; the existing
  `.github/dependabot.yml` `github-actions` ecosystem PRs continue to
  keep tag-pinned actions current.

### Changed

- **F8: `SECURITY.md` scope polished.** Added a one-paragraph preamble
  describing what `kaos-office` does, listed the actual Tool boundary
  (`ParseDocxTool`, `WriteDocxTool`, `ParseXlsxTool`, …), called out
  that MCP transport security lives in `kaos-mcp` rather than here.
  Existing OPC / OOXML / writer-path scope kept verbatim — it was
  already accurate for this module.

## [0.1.0a1] — 2026-05-07

First public alpha. Office document extraction (DOCX, PPTX, XLSX) into
the kaos-content typed AST, with native lxml round-trip writers and 17
MCP tools. Closes every finding in `docs/audit-01/kaos-office.md`
(KO-001..KO-008).

### Added

- **`LICENSE`, `NOTICE`, `CHANGELOG.md`** seeded for the public
  release. License flips from `LicenseRef-Proprietary` to Apache-2.0
  via PEP 639 (`license = "Apache-2.0"`, `license-files =
  ["LICENSE", "NOTICE"]`). PEP-639-superseded `License ::` classifier
  removed.
- **Aggregate `[xlsx]` extra** — `python-calamine` + `openpyxl`. The
  default native lxml reader needs no extras; this aggregate is for
  callers who want the calamine fast-path *and* openpyxl-backed
  formula extraction in one install. Closes audit-01 KO-004.
- **`kaos_office.pptx.OverflowMode` re-export** plus `parse_pptx`,
  `get_slide_count`, `get_slide_text`, `get_slide_notes`, and
  `list_slides` at the `kaos_office.pptx` package level.
  `kaos_office.xlsx` now also re-exports `parse_xlsx` + `list_sheets`
  next to the writer entry points. Closes audit-01 KO-007.
- **External fixtures opt-in mechanism** — `tests/conftest.py`
  exposes `external_fixture()` + `skip_without_external_fixture()`
  driven by the `KAOS_OFFICE_EXTERNAL_FIXTURES_DIR` env var, for
  real-world documents too large to vendor in-repo
  (e.g. multi-MB legal decks). Closes audit-01 KO-006.
- **`IEO2021_ChartLibrary_Industrial.pptx`** vendored under
  `tests/fixtures/pptx/` (447 KB; previously read from an absolute
  `kelvin-modules` path on the maintainer's workstation). Same
  reproducibility fix.

### Changed

- **`parse_docx()` resolves the input path before `Path.as_uri()`.**
  Pre-fix, any relative DOCX path crashed the reader with
  `ValueError: relative path can't be expressed as a file URI` —
  ordinary CLI / MCP usage that handed a filename in the current
  working directory was broken before the file was even opened.
  Mirrors the existing PPTX/XLSX behavior. Closes audit-01 KO-001.
  Regression coverage: `tests/unit/test_reader.py::TestRelativePaths`.
- **`kaos_office.pptx` writer entry points are typed lazy wrappers.**
  The previous `try/except ImportError: write_pptx = None` pattern
  failed `ty check` (`invalid-assignment` — `None` is not assignable
  to a callable returning `Path` / `bytes`) and exposed `None`
  callables when `python-pptx` was absent. Replaced with thin
  wrappers that defer the writer import until call time and raise
  `ImportError` with the `[pptx]` install hint instead. Public
  signatures and behavior are unchanged when `python-pptx` is
  installed. Closes audit-01 KO-002. Regression coverage:
  `tests/unit/test_pptx_writer.py::TestPptxLazyWrappers` (including
  a monkeypatched missing-dep path).
- **DOCX vMerge continuation cells use a typed marker class.**
  `_handle_table` previously emitted `Cell(content=(), row_span=0,
  col_span=col_span)` for `<w:vMerge/>` continuation cells. The
  `row_span=0` sentinel was rejected after kaos-content 0.1.0a1
  tightened `Cell` validation to require span ≥ 1, so real-world
  documents with vertical merges (e.g. the audit's Toro 2022 Term
  Loan and MCS Redline fixtures) failed to parse. Continuation cells
  now carry `row_span=1` and `attr=Attr(classes=("vmerge-continue",))`,
  preserving the grid geometry while letting downstream consumers
  detect the merge without a magic-value sentinel. Closes audit-01
  KO-003.
- **XLSX tool errors follow the KAOS three-part contract.** Every
  `ToolResult.create_error()` site in the four XLSX tools
  (`ParseXlsxTool`, `ListSheetsXlsxTool`, `GetSheetXlsxTool`,
  `XlsxMetadataTool`) now states what went wrong, how to fix it, and
  which sibling tool to try next. Shared `_XLSX_IMPORT_ERROR` and
  `_xlsx_file_not_found()` helpers keep the messages consistent and
  unit-testable. Errors no longer falsely claim that "XLSX requires
  python-calamine" — the default native lxml reader has no extras.
  Closes audit-01 KO-008.
- **`xlsxwriter`** is no longer a published `[xlsx-write]` extra; it
  remains in `[dependency-groups].dev` where it belongs (it is the
  cross-validator the test suite uses to verify the native lxml
  writer's output, not a production code path). The reference
  implementation in `kaos_office.xlsx._xlsxwriter_reference` (private
  per the leading underscore) updates its docstring + ImportError to
  point at the dev group. Closes audit-01 KO-005.
- **`tests/conftest.py`** rewritten to use in-repo vendored fixture
  roots as primary; the legacy `KELVIN_FIXTURES` /
  `KELVIN_PPTX_FIXTURES` symbols are preserved as aliases pointing at
  the local copies so existing test imports keep working. The two
  benchmark scripts under `tests/` are env-overridable
  (`KAOS_OFFICE_BENCHMARK_{DOCX,PPTX}_DIR`) and default to the
  vendored corpora. No `/home/<user>/...` paths remain in tracked
  files. Closes audit-01 KO-006.

### Project metadata

- `[project.urls]` adds `Issues` + `Changelog`; `Repository` switches
  to `https://github.com/273v/kaos-office`.
- `keywords` populated; `Operating System :: OS Independent`
  classifier added.
- `[tool.hatch.build.targets.sdist]` includes `LICENSE`, `NOTICE`,
  and `CHANGELOG.md`.
- `[mcp]` extra (which depended on `kaos-mcp`, not yet on PyPI) is
  stripped from the per-module repo's `pyproject.toml` per
  `docs/oss/checklists/per-package-release.md` Phase B5; it will be
  re-added in `0.1.0a2` once `kaos-mcp` ships.

[Unreleased]: https://github.com/273v/kaos-office/compare/v0.1.0a1...HEAD
[0.1.0a1]: https://github.com/273v/kaos-office/releases/tag/v0.1.0a1
