# Changelog

All notable changes to Paiban are recorded here. The version in `pyproject.toml` is the
single source of truth; `docs/demo-results.json` and `web/site.json` are asserted against it
by `tests/test_version_lockstep.py`.

## 0.3.0 — 2026-12-30

Ten correctness and safety fixes found by reviewing the shipped v0.2.0 source. No new CLI
flags and no new template families.

### Fixed

- **`verify` counts pictures inside picture placeholders.** `_count_pictures` only matched
  `PICTURE` shapes (`shape_type == PICTURE`), while a filled picture placeholder serialises as
  `<p:pic>` + `<p:ph type="pic"/>` with `shape_type` `PLACEHOLDER`. `real_shapes` reported
  zero pictures and the deck passed the delivery gate. It now counts any shape whose XML
  element is `<p:pic>` (regular pictures and filled picture placeholders) while keeping
  `GroupShape` recursion.
- **`fix` keeps existing latin / cs font slots for East Asian fonts outside the alias table.**
  When `resolve_font()` missed, the unlisted branch overwrote an existing `latin="Arial"` and
  `cs="Arial"` with the East Asian font name, and `verify` still reported `font_alias` ok. The
  unlisted branch now preserves the run's existing `latin` / `cs` slots and only fills `ea`
  with the template family's font; alias-table hits and the Symbol-only path (`latin` absent)
  keep their documented behavior.
- **`build` refuses an output path that resolves to the input document.** `paiban build
  fixtures/sample-longdoc.md -o fixtures/sample-longdoc.md` used to exit 0 and replace the
  markdown source with an OOXML package. The check runs before reading or saving and raises a
  user error (exit code 2), so the source bytes and SHA-256 stay intact.
- **`build` and `fix` save atomically.** Both now go through `deck.save_atomic()`: write a
  same-directory temporary file, then `os.replace()` the target. A save that fails partway
  (for example `OSError(28)` during `zipfile` writing) leaves the previous deck byte-for-byte
  intact and removes the temporary file instead of truncating the target to a broken zip.
- **Frontmatter stripping requires a YAML-like block.** `_strip_frontmatter` no longer treats
  any pair of `---` lines as frontmatter. It strips only a non-empty candidate block with at
  least one top-level `key:` line and no markdown heading, horizontal rule or bullet line;
  separators at the top of a document keep the H1 and intro text.
- **Markdown and txt are decoded as UTF-8 with BOM handling (`utf-8-sig`).** A leading U+FEFF
  no longer defeats the first-line heading / chapter / frontmatter patterns; BOM and non-BOM
  copies of the same text produce identical titles, blocks and slide plans.
- **Malformed DeepSeek slide payloads fall back to rules.** `_parse_slides` now rejects
  non-object entries, non-string `title` / `notes`, non-list or non-string `bullets`, and
  entries with all three fields empty, and raises `ValueError`. `plan_slides` reuses its
  existing exception path, so the deck is planned by document-structure rules with a non-empty
  `fallback_reason` instead of silently dropping content.
- **DeepSeek requests have an explicit short timeout.** `_default_client` passes
  `timeout=30.0` and `max_retries=0` (`(max_retries + 1) * timeout <= 60` s), so an upstream
  that hangs after accepting the connection falls back to rules within the documented
  60-second build budget instead of blocking for the SDK default (about 30 minutes).
- **`fix` applies run font sizes before computing the paragraph first-line indent.**
  `_apply_paragraph` used to compute `size_pt` / `indent_emu` before `_apply_run` wrote the
  template font size, so a 12 pt defRPr or mixed-size paragraph got a 22 pt run with a 12 pt
  indent and failed `verify` immediately after `fix` exited 0. Run sizes are now written first
  and the indent is derived from the final effective size.
- **Invalid or corrupt packages share the CLI error boundary.** `verify`, `build`, `fix` and
  template loading now go through `_run_or_fail`, which maps `pptx` / `docx`
  `PackageNotFoundError`, `zipfile.BadZipFile`, `KeyError` and `ValueError` to the
  documented user-error exit code 2 with an `错误：` message and no traceback. `verify --json`
  writes no non-JSON text to stdout for those inputs; the 0 / 1 lint exit-code semantics are
  unchanged.

### Changed

- Regression tests for the ten fixes were added to `tests/test_typography.py`,
  `tests/test_golden_pptx.py`, `tests/test_deck_planning.py`, `tests/test_build_safety.py`
  and `tests/test_cli_errors.py`; the bilingual READMEs, the demo recording record and the
  site metadata were refreshed for this release.

## 0.2.0 — 2026-11-25

Fixes found by reading the shipped v0.1.0 source, plus the one roadmap item that could be
delivered and verified in a single bump.

### Fixed

- **The six-bullets-per-slide cap now applies to the model path too.** `_parse_slides` put
  every bullet the model returned on one slide; only the rules path went through `_chunk`.
  Both sources now share `_paginate`, so a page with more than six bullets becomes a page
  plus a 「（续）」 page. This is what README.md and the site already promised.
- **A numbered list in a `.txt` is no longer parsed as section headings.** `_PLAIN_SECTION`
  accepted the ASCII list marker `1.`, and heading detection ran before bullet detection, so
  every numbered item became a level-2 heading (one near-empty section page per item). ASCII
  `1.` / `1)` now belongs to `_BULLET`; `一、` and `1、` are still chapter headings.
- **`verify`'s `punct_compress` check now checks the compression it audits.** It used to pass
  whenever any run in the paragraph had a negative `spc`, even if the consecutive full-width
  punctuation itself carried none. It now requires every run that holds squeezable punctuation
  to carry negative spacing.

### Added

- **`paiban verify --json`** — the same lint report as machine-readable JSON on stdout
  (`path` / `scope` / counts / `ok` / `findings` / `wps_unverified`). Exit codes are unchanged
  (0 when every check is `ok`, 1 on any `warn`), so `paiban verify deck.pptx --json | jq -e .ok`
  works as a delivery gate.

### Changed

- `docs/demo-results.json`, `web/site.json` (`meta.content_version`, `meta.source_version`,
  `generated_at`) and the READMEs are kept in lockstep with `pyproject.toml`; a regression test
  fails if they drift.

## 0.1.0 — 2026-10-21

First release.

- Chinese typography engine written to OOXML attributes: font alias fallback across the
  `latin` / `ea` / `cs` slots, full-width punctuation compression via negative `spc`, kinsoku
  via `eaLnBrk` / `hangingPunct`, two-character first-line indent and 1.5 line spacing.
- Long document → deck (`build`), layout lint (`verify`), and the same pass over an existing
  deck (`fix`). DeepSeek does semantic segmentation only; layout is always code.
- Built-in `report` and `courseware` template families, a bilingual README, an Agent Skill,
  and a golden attribute regression over `fixtures/sample-longdoc.md`.
