# Academic Slide Builder

A SciMaster/Agent skill for generating and editing **editable, accountable academic slide decks** (`.pptx` + per-slide speaker notes + page-level evidence map + template compliance + native tables/chart redraw + real rendered previews & export check + page diff/rollback).

Task: *学术 PPT 生成与编辑* (Agentic Science Playground, challenge `ppt-6ad93034`).

## What it does

Given a paper PDF and optional template deck / starting deck, the skill:

1. **Reads the contract** (`/input/case.json`, `output_contract`, constraints such as `max_slides`, language, audience, template path).
2. **Extracts verbatim source** — `extract_source.py` produces `source.json` with page/line-numbered text, embedded images, page renders.
3. **Profiles the template** — `template_profile.py` reads layouts, placeholder types/indices/geometry, theme fonts & colours, footer/slide-number placeholders, master/layout/theme SHA-256 hashes, role→layout mapping and the starting deck.
4. **Writes facts** — every number/caption that will appear on a slide is copied verbatim with a `P<page>:L<line>` citation.
5. **Plans slides** — `plan_skeleton.py` proposes a page budget (from `max_slides` or `total_minutes`), detects sections, lists candidate numbers and figure captions with sources, and lays out a skeleton; the agent fills claim / bullets / notes / evidence.
6. **Builds** — `build_deck.py` clones the template (never edits master/layout/theme; SHA-256 asserted before/after), selects layouts from the profile, inherits template typography (theme fonts + size hierarchy) unless `override_template` is set, **and checks each slide's placeholder geometry against the inherited size: if the text would overflow, only that slide gets an explicit fitted size (body ≥14 pt, title ≥20 pt) recorded in the build log**; fits images with aspect ratio into placeholders (no `srcRect` crop, explicit pic frame), refuses to exceed `max_slides` (exit 3), inserts **native editable tables** (`slides[].table`: `ref` → `facts.tables[].id` or verbatim `headers/rows`) in both engines, and supports full **adapt** edits (9 actions: `set_title`, `set_body`, `set_notes`, `set_caption`, `replace_picture`, `delete_slide`, `set_style`, `add_slide`, `move_slide`) in both python-pptx and a pure-stdlib OOXML fallback.
7. **Checks content** — `verify_deck.py` mechanically verifies every numeric token (including table cells) is verbatim in the source/facts, caption verbatimness, structure, notes, and estimates text overflow using the **inherited per-layout template font sizes** (`--profile`) and any explicit fitted run sizes written by the build; it also emits `quality` advisory warnings (bullet density >4 or too long, notes <12 / >150 words, missing narrative kinds, unknown/out-of-order figure refs, table+bullets overlap).
8. **Forces real previews and checks export** — `verify_export.py` verifies template integrity (part hashes, layout membership), explicit fonts (⊆ template/allowed set), image `srcRect` crop / aspect / bounds / placeholder-frame inheritance, and — given a rendered PDF via `--pdf` (platform office-renderer or local soffice) — page count, per-slide text coverage (case-insensitive alnum+CJK multiset), and out-of-page word boxes; or, given per-slide PNGs from a platform renderer via `--png-dir`, copies them as previews + contact sheet (`render.status=png_only`, count mismatch warning). SKILL.md requires using the platform render tools in `environment/resources.yaml` to produce real previews in `/app/output/previews/`; only when no renderer exists does it report `render=skipped` (status not downgraded) and list the gap in `result.json` uncertainty.
9. **Diffs and rolls back** — `diff_decks.py` reports per-slide `unchanged/modified/added/removed` with word-level diffs and template-part consistency; `--rollback` restores a previous version and records it.
10. **Finalises** — `evidence_map.py` + `stage_log.py` + `finalize.py` (+ optional `pipeline.py`): robust `output_contract` parsing (dict / field list / object list / nested `fields|required|properties`), copies all artefacts to `/app/output`, registers `template_profile.json`, `export_check.json`, `diff_*.json`, `run_log.jsonl`, and writes `result.json` (case_id + all contract fields + status + checks + uncertainty + change records).

The default path is six stages 0–6 (contract → extract/profile → facts → plan → build → verify/preview/evidence/finalize). `plan_skeleton.py`, `render_chart.py`, `pipeline.py`, `diff_decks.py` are optional helpers used when useful; a real rendered PDF/PNG preview is required whenever a renderer is available.

## Scripts

| Script | Purpose |
| --- | --- |
| `scripts/extract_source.py` | PDF → `source.json` (per-page text + line numbers, embedded images, page PNGs) |
| `scripts/template_profile.py` | template/starting deck → `template_profile.json` (layouts, placeholders, theme, part hashes, role→layout map) |
| `scripts/plan_skeleton.py` | source + case → `plan_skeleton.json` (page budget, sections, candidate numbers/captions, slide skeleton) |
| `scripts/build_deck.py` | plan (+profile) → `deck_vN.pptx`; template clone, page guard, template hash assertion, per-slide size fit, native tables, 9 adapt actions (python-pptx + stdlib fallback) |
| `scripts/verify_deck.py` | content verification: structure, verbatim numbers (incl. tables), captions, notes, template-aware overflow estimate, `quality` advisory checks |
| `scripts/verify_export.py` | export check: template integrity, fonts, image crop/aspect/bounds, PDF page count/text coverage/bbox, `--png-dir` previews |
| `scripts/render_chart.py` | redraw a chart PNG from real numeric `facts.tables[].cells` (bar/hbar/line/scatter; refuses non-numeric tables) |
| `scripts/pipeline.py` | one-call mechanical pipeline build → verify_deck → evidence_map → verify_export → previews/finalize |
| `scripts/diff_decks.py` | per-slide diff vs previous version; rollback |
| `scripts/evidence_map.py` | page-level evidence map (`P<page>:L<line>` → slide) |
| `scripts/stage_log.py` | append stage records to `run_log.jsonl` |
| `scripts/finalize.py` | assemble `/app/output` artefacts + `result.json` from `output_contract` |
| `scripts/schemas.md` | JSON schemas, rules, failure-handling table |
| `examples/` | synthetic demo paper/template generator + demo case/facts/plan + `gold_standard.json` with per-slide `page_gold` (text only; fixtures generated at runtime) |
| `tests/test_skill.py` | portable self-test in a temp dir (pipeline, tables, adapt actions, `--png-dir`, quality, chart redraw end-to-end) |
| `tests/test_stress.py` | stress matrix: Chinese no-template (pptx+stdlib), 4:3 template, broken layout_map, missing figure, repeated-build diff, max_slides exit 3, tampered template, missing template fallback |
| `benchmark/` | naive single-shot baseline + `run_benchmark.py` + measured `report.md` / `report.json` (with per-slide gold results) |

## Quick start

```bash
python3 scripts/extract_source.py --pdf paper.pdf --out-dir work/source --label paper
python3 scripts/template_profile.py --template template.pptx --out work/template_profile.json
python3 scripts/plan_skeleton.py --case case.json --source work/source/source.json --out work/plan_skeleton.json
# agent writes facts.json and plan.json (from the skeleton)
python3 scripts/build_deck.py --plan plan.json --out decks/deck_v1.pptx --template template.pptx \
  --facts facts.json --profile work/template_profile.json --version 1
python3 scripts/verify_deck.py --deck decks/deck_v1.pptx --plan plan.json --facts facts.json \
  --source work/source/source.json --out-dir verify --profile work/template_profile.json --render
python3 scripts/verify_export.py --deck decks/deck_v1.pptx --profile work/template_profile.json \
  --out-dir export_check [--pdf rendered.pdf | --png-dir previews/] [--allow-font "Noto Sans CJK SC"]
python3 scripts/evidence_map.py --plan plan.json --facts facts.json --source work/source/source.json --out-dir work
python3 scripts/finalize.py --case case.json --result-fields work/result_fields.json \
  --deck decks/deck_v1.pptx --evidence work/evidence_map.json --verify verify/verify_report.json \
  --change-log work/change_log.json --previews export_check/slides --facts facts.json --plan plan.json \
  --profile work/template_profile.json --export-check export_check/export_check.json \
  --run-log work/run_log.jsonl --out-dir output

# or run the mechanical pipeline in one call (build → verify → evidence → export → previews/finalize):
python3 scripts/pipeline.py --case case.json --plan plan.json --facts facts.json --work work --out output \
  --profile work/template_profile.json --pdf rendered.pdf  # or --png-dir previews/ or --no-render
```

See `SKILL.md` for the full six-stage workflow 0–6 (with budgets) and `scripts/schemas.md` for every JSON schema.
Runnable synthetic demo: `cd examples && python3 make_demo_fixtures.py` then follow `examples/README.md`; self-test `python3 tests/test_skill.py`; benchmark `python3 benchmark/run_benchmark.py`.

## Validation (local synthetic fixtures, not official cases)

- Template profile on an 11-layout template: 11 layouts, 1 master, 13 part hashes, 1 starting slide, 7-role map.
- Template build: 8 slides, `template_ok=True`; body runs inherit sizes (no explicit `sz`) while borderline long titles get a mild fitted size (44→42/38 pt); with 4 injected long bullets slide 3 falls back to `body 32→23pt; title 44→42pt`, `verify_deck` reports `passed=True warnings=0`, and a real WPS render keeps all text inside the box (`cov_min=1.0`, `bbox_out=0`).
- Export semantics: `--no-render` on a warning-free deck → `status=ok render=skipped`; real PDF via `--pdf` → `render=ok`, page count match, `cov_min=1.0`, `bbox_out=0`; WPS real export of template/adapt/Chinese decks → all `cov_min=1.0`, `images=2 bad=0 crop=0`.
- Negative tests: 13 slides > max 12 → exit 3; tampered master → template integrity critical; squished image → critical; `srcRect` crop → critical; image off-page → critical; 7-page PDF vs 8 slides → critical; unknown font → warning; contract field missing → `missing_fields` + `missing_hints`, exit 1.
- Clean-room end-to-end (extract → profile → skeleton → build → verify → export → evidence → finalize): rc=0, `status=complete`, 8 previews, `checks={content, template_export}`, 8-line run log.
- v4 features: native tables on both engines (`table.ref` → `facts.tables[].id` or verbatim cells) pass `verify_deck` with `warnings=0` and render in WPS; adapt `add_slide` / `move_slide` / `set_style` produce identical 8-slide order and styled title runs in python-pptx and stdlib; `--png-dir` with 8 PNGs → `status=ok render=png_only`, with 7 → `partial` + count warning; `quality` flags over-dense bullets / very short notes without changing `passed`; `render_chart.py` refuses non-numeric tables (exit 2); stdlib fallback title/caption fixes raise WPS export coverage from 0.63 to 1.0.
- Portable self-test `tests/test_skill.py`: all 9 groups pass in a temp dir (incl. redraw end-to-end: table → chart → slide → verify warnings=0).
- Stress matrix `tests/test_stress.py`: all 8 cases pass (Chinese no-template on pptx+stdlib, 4:3 template warnings=0, invalid layout_map fallback, missing figure produces quality warning + coverage critical while build survives, repeated builds diff all slides unchanged, max_slides exit 3, tampered template critical, missing template path falls back to default theme).
- Benchmark `benchmark/run_benchmark.py` (synthetic demo, naive single-shot baseline vs skill pipeline): 8 vs 3 slides, template parts preserved True vs False, notes coverage 1.0 vs 0.0, narrative kinds 6/6 vs 1/6, max bullets per slide 3 vs 16, evidence citations 15 vs 0, contract fields 4/4 vs 0/4, per-slide gold 8/8 vs 0/8; both find 10/10 required numbers (recorded as measured).
- Pre-submit hardening found and fixed a real silent content-loss bug: on layouts without a body placeholder (`blank` conclusions, `section`) the python-pptx path dropped bullets; the stdlib path also dropped `section` bullets. `build_deck` now falls back to textboxes for bullets/subtitles, and `verify_deck` adds `plan_coverage` (plan title/bullets/caption missing from the corresponding slide → CRITICAL, `plan_coverage_missing`). Clean-room `numbers_checked` rose 26→30 with `warnings=0`.

## Known limits

- No bundled renderer: without platform office-renderer / pdf-render-tool or soffice, `verify_export` reports `render=skipped` (status stays `ok` if there are no warnings) and says so in `result.json` uncertainty; when a renderer exists, real previews are required (see SKILL.md stage 5).
- Template-aware overflow estimates use inherited placeholder lvl-1 sizes; fine word wrapping is approximate.
- Scanned PDFs depend on external OCR; vector figures without tabular data are embedded as page screenshots (never redrawn with fabricated data).
- Chart redraw is limited to numeric tables explicitly present in `facts.tables`; non-numeric tables are refused rather than parsed.
- Adapt mode now supports 9 actions including `add_slide` / `move_slide` / `set_style`; newly added slides use the template layout map and inherit typography, but complex bespoke layouts may still need generate mode.

## Changes in v4 (relative to v3)

- `verify_export.py`: `--png-dir DIR` copies platform-rendered per-slide PNGs as previews + contact sheet (`render.status=png_only`, count mismatch warning, no status downgrade).
- `verify_deck.py`: table cell text included in verbatim number checks and overflow boxes skipped; new `quality` section (bullet density, notes length/seconds, narrative kinds, figure refs/order, table+bullets overlap) — advisory warnings only.
- `build_deck.py`: native editable tables (`a:tbl`) in python-pptx and stdlib engines; `latin_override` now also applied to runs when template present; adapt adds `add_slide` / `move_slide` / `set_style` (both engines, 9 actions); stdlib fallback `_mk_sp` bullet flag (titles/captions have no bullet) and caption box/width fixes (WPS coverage 0.63 → 1.0); stdlib new-slide sldId collision avoidance; build passes loaded facts dict to builders (fixes `table.ref` resolution).
- `finalize.py`: skip self-copy when source and destination resolve to the same file (fixes Windows `PermissionError` when pipeline finalizes into the same output dir).
- `pipeline.py`: one-call mechanical pipeline with source/profile auto-discovery, previews copied to `output/previews/`, optional finalize.
- `render_chart.py`: numeric `facts.tables` → matplotlib chart (bar/hbar/line/scatter), exit 2 on missing/non-numeric tables.
- Added `examples/`, `tests/test_skill.py`, `tests/test_stress.py`, `benchmark/`, `LICENSE.txt` (MIT), `CHANGELOG.md`; docs updated to six-stage path and new features.
- Post-v4 hardening: python-pptx bullet/subtitle textbox fallback when a layout lacks the placeholder; stdlib `section`/`title` no longer drop bullets; `verify_deck` `plan_coverage` critical; SKILL budget guard for `examples/tests/benchmark` and explicit status semantics; `gold_standard.json` per-slide `page_gold` + benchmark per-slide table; dry-run validated before submission.

## Changes in v3 (relative to v2)

- `build_deck.py`: template size inheritance now has a per-slide fit fallback — if the inherited size would overflow the slide's placeholder box, that slide gets an explicit fitted size (body ≥14 pt, title ≥20 pt) logged in the build log; the stdlib fallback no longer clamps to 28/36 pt and applies the same fit rule.
- `verify_deck.py`: overflow estimation uses explicit run sizes written by the build when present (no duplicate overflow warnings after a fit fallback).
- `verify_export.py`: `render=skipped` no longer downgrades status (`critical→failed`, `warnings→partial`, otherwise `ok`).
- `SKILL.md` rewritten shorter: six-stage default path; `plan_skeleton.py`, `verify_export.py`, `diff_decks.py` are optional enhancements.

## Changes in v2 (relative to the first public version)

- Added `template_profile.py`, `plan_skeleton.py`, `verify_export.py`, `diff_decks.py`, `stage_log.py`.
- `build_deck.py`: `--profile`/`--max-slides`, template part hash assertion, template typography inheritance, explicit image frames without crop, stdlib OOXML adapt for all actions, `replace_picture` actually replaces.
- `verify_deck.py`: template-aware per-layout overflow estimation (`--profile`).
- `verify_export.py`: UTF-8 safe subprocess decoding, case-insensitive text coverage, image `srcRect` crop / inherited-frame checks, external PDF recovery via `--pdf`.
- `finalize.py`: four `output_contract` shapes, missing-field hints, registers profile/export check/run log/diff files.
