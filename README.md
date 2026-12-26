# Academic Slide Builder

Repository: **https://github.com/8731030lu/academic-slide-builder**

A SciMaster/Agent skill for generating and editing **editable, accountable academic slide decks** (`.pptx` + per-slide speaker notes + page-level evidence map + template compliance + export check + page diff/rollback).

Task: *学术 PPT 生成与编辑* (Agentic Science Playground, challenge `ppt-6ad93034`).

> **Status.** The best-scoring version on the platform so far is v3 (73/100, attempt `171346`). This `main` branch is **v3.3**, the version just submitted as attempt `183087` on 2026-12-26 (score pending; this is the highest-quality validated candidate). It includes the v3 package plus low-risk bugfixes: on layouts without a body placeholder (e.g. `Blank` or `Section Header`), `build_deck.py` falls back to a bullet/subtitle textbox instead of silently dropping content, reads the template master's title/body placeholder geometry and text styles, inherits the master title/body sizes (e.g. 44/32pt), writes real `a:buChar` bullets via XML (no literal `• ` prefix), centers the title per the master title style, and fits long fallback text down to the ≥14/≥20pt floors; the pure-stdlib path no longer drops bullets on `title`/`section` roles. Independent-agent A/B trials on the Blank-slide task showed v3 needed a manual post-fix script to restore dropped bullets in 4/4 runs while the candidate needed none (v3.1 3/3, v3.2 1/1, v3.3 1/1); blind judges preferred the v3.3 fallback style over v3.1 (8.58 vs 7.83) and the master-geometry/alignment fix over v3.2 (69.15 vs 67.50 /90). Deterministic regression, 4:3/real-render checks and dry-run passed. Tags: `v3.1-candidate`, `v3.2-candidate`, `v3.3-candidate`, `v3.3`; the later v4 experiment (68.67/100) is archived on branch `v4-experimental`.

## What it does

Given a paper PDF and optional template deck / starting deck, the skill:

1. **Reads the contract** (`/input/case.json`, `output_contract`, constraints such as `max_slides`, language, audience, template path).
2. **Extracts verbatim source** — `extract_source.py` produces `source.json` with page/line-numbered text, embedded images, page renders.
3. **Profiles the template** — `template_profile.py` reads layouts, placeholder types/indices/geometry, theme fonts & colours, footer/slide-number placeholders, master/layout/theme SHA-256 hashes, role→layout mapping and the starting deck.
4. **Writes facts** — every number/caption that will appear on a slide is copied verbatim with a `P<page>:L<line>` citation.
5. **Plans slides** — `plan_skeleton.py` proposes a page budget (from `max_slides` or `total_minutes`), detects sections, lists candidate numbers and figure captions with sources, and lays out a skeleton; the agent fills claim / bullets / notes / evidence.
6. **Builds** — `build_deck.py` clones the template (never edits master/layout/theme; SHA-256 asserted before/after), selects layouts from the profile, inherits template typography (theme fonts + size hierarchy) unless `override_template` is set, **and checks each slide's placeholder geometry against the inherited size: if the text would overflow, only that slide gets an explicit fitted size (body ≥14 pt, title ≥20 pt) recorded in the build log**; fits images with aspect ratio into placeholders (no `srcRect` crop, explicit pic frame), refuses to exceed `max_slides` (exit 3), and supports full **adapt** edits (`set_title`, `set_body`, `set_notes`, `set_caption`, `replace_picture`, `delete_slide`) in both python-pptx and a pure-stdlib OOXML fallback.
7. **Checks content** — `verify_deck.py` mechanically verifies every numeric token is verbatim in the source/facts, caption verbatimness, structure, notes, and estimates text overflow using the **inherited per-layout template font sizes** (`--profile`) and any explicit fitted run sizes written by the build.
8. **Checks export (optional, recommended when a real PDF exists)** — `verify_export.py` verifies template integrity (part hashes, layout membership), explicit fonts (⊆ template/allowed set), image `srcRect` crop / aspect / bounds / placeholder-frame inheritance, and — given any rendered PDF via `--pdf` (platform office-renderer or local soffice) — page count, per-slide text coverage (case-insensitive alnum+CJK multiset), and out-of-page word boxes; rasterises previews and a contact sheet. Without a renderer it reports `render=skipped` without downgrading the status, and the gap is listed in `result.json` uncertainty.
9. **Diffs and rolls back** — `diff_decks.py` reports per-slide `unchanged/modified/added/removed` with word-level diffs and template-part consistency; `--rollback` restores a previous version and records it.
10. **Finalises** — `evidence_map.py` + `stage_log.py` + `finalize.py`: robust `output_contract` parsing (dict / field list / object list / nested `fields|required|properties`), copies all artefacts to `/app/output`, registers `template_profile.json`, `export_check.json`, `diff_*.json`, `run_log.jsonl`, and writes `result.json` (case_id + all contract fields + status + checks + uncertainty + change records).

The default path is six stages (contract → extract/profile → facts → plan → build → verify/evidence/finalize). `plan_skeleton.py`, `verify_export.py`, `diff_decks.py` are optional enhancements used when budget allows or a rendered PDF is available.

## Scripts

| Script | Purpose |
| --- | --- |
| `scripts/extract_source.py` | PDF → `source.json` (per-page text + line numbers, embedded images, page PNGs) |
| `scripts/template_profile.py` | template/starting deck → `template_profile.json` (layouts, placeholders, theme, part hashes, role→layout map) |
| `scripts/plan_skeleton.py` | source + case → `plan_skeleton.json` (page budget, sections, candidate numbers/captions, slide skeleton) |
| `scripts/build_deck.py` | plan (+profile) → `deck_vN.pptx`; template clone, page guard, template hash assertion, adapt actions (python-pptx + stdlib fallback) |
| `scripts/verify_deck.py` | content verification: structure, verbatim numbers, captions, notes, template-aware overflow estimate |
| `scripts/verify_export.py` | export check: template integrity, fonts, image crop/aspect/bounds, PDF page count/text coverage/bbox, previews |
| `scripts/diff_decks.py` | per-slide diff vs previous version; rollback |
| `scripts/evidence_map.py` | page-level evidence map (`P<page>:L<line>` → slide) |
| `scripts/stage_log.py` | append stage records to `run_log.jsonl` |
| `scripts/finalize.py` | assemble `/app/output` artefacts + `result.json` from `output_contract` |
| `scripts/schemas.md` | JSON schemas, rules, failure-handling table |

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
  --out-dir export_check [--pdf rendered.pdf] [--allow-font "Noto Sans CJK SC"]
python3 scripts/evidence_map.py --plan plan.json --facts facts.json --source work/source/source.json --out-dir work
python3 scripts/finalize.py --case case.json --result-fields work/result_fields.json \
  --deck decks/deck_v1.pptx --evidence work/evidence_map.json --verify verify/verify_report.json \
  --change-log work/change_log.json --previews export_check/slides --facts facts.json --plan plan.json \
  --profile work/template_profile.json --export-check export_check/export_check.json \
  --run-log work/run_log.jsonl --out-dir output
```

See `SKILL.md` for the full 7-stage workflow (with budgets) and `scripts/schemas.md` for every JSON schema.

## Validation (local synthetic fixtures, not official cases)

- Template profile on an 11-layout template: 11 layouts, 1 master, 13 part hashes, 1 starting slide, 7-role map.
- Template build: 8 slides, `template_ok=True`; body runs inherit sizes (no explicit `sz`) while borderline long titles get a mild fitted size (44→42/38 pt); with 4 injected long bullets slide 3 falls back to `body 32→23pt; title 44→42pt`, `verify_deck` reports `passed=True warnings=0`, and a real WPS render keeps all text inside the box (`cov_min=1.0`, `bbox_out=0`).
- Export semantics: `--no-render` on a warning-free deck → `status=ok render=skipped`; real PDF via `--pdf` → `render=ok`, page count match, `cov_min=1.0`, `bbox_out=0`; WPS real export of template/adapt/Chinese decks → all `cov_min=1.0`, `images=2 bad=0 crop=0`.
- Negative tests: 13 slides > max 12 → exit 3; tampered master → template integrity critical; squished image → critical; `srcRect` crop → critical; image off-page → critical; 7-page PDF vs 8 slides → critical; unknown font → warning; contract field missing → `missing_fields` + `missing_hints`, exit 1.
- Clean-room end-to-end (extract → profile → skeleton → build → verify → export → evidence → finalize): rc=0, `status=complete`, 8 previews, `checks={content, template_export}`, 8-line run log.

## Known limits

- No bundled renderer: without soffice or an external PDF, `verify_export` reports `render=skipped` (status stays `ok` if there are no warnings) and says so in `result.json` uncertainty.
- Template-aware overflow estimates use inherited placeholder lvl-1 sizes; fine word wrapping is approximate.
- Scanned PDFs depend on external OCR; vector figures without tabular data are embedded as page screenshots (never redrawn with fabricated data).
- Adapt mode edits text/notes/caption/picture/deletion only; it does not add new slides.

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
