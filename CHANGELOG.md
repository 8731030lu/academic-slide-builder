# CHANGELOG

## v4 — 2026-12-25

- **强制真实预览与 PNG 直通**：`verify_export.py` 新增 `--png-dir DIR`（复制平台渲染器的逐页 PNG 为预览+contact sheet；无 PDF 时 `render.status=png_only` 不降级，张数≠页数告警）；SKILL.md 阶段 5 改为强制用 `environment/resources.yaml` 的 office-renderer / pdf-render-tool 产出真实 PDF/PNG 并落盘 `output/previews/`，只有确实无渲染能力才允许 `skipped` + uncertainty。
- **内容质量检查**：`verify_deck.py` 新增 `quality`（要点密度 >4 条或超长、讲稿 <12 词/>150 词/>150 秒、叙事角色缺失、figure_refs 未知/乱序、table+bullets 冲突），告警不改变 passed；表格单元格文本纳入数字逐字核对。
- **原生表格 + 数据表重绘**：`build_deck.py` 两引擎（python-pptx / 纯标准库 `a:tbl`）支持 `slides[].table`（`ref`→`facts.tables[].id` 或逐字 `headers/rows`，可带 caption/font_pt）；新增 `scripts/render_chart.py`（bar/hbar/line/scatter，只读 `facts.tables[].cells`，非数值/缺表 exit 2）。
- **adapt 扩展**：新增 `add_slide` / `move_slide` / `set_style`，两引擎同语义，共 9 种动作；python-pptx 路径修正 `latin_override` 作用于正文/表格 run；标准库新页 sldId 冲突自动避让。
- **标准库后备显示修复**：`_mk_sp` 增 `bullet` 开关（标题/副标题/图注/表注不再带 •）；caption 按栏宽预留高度并按 `caption_box` 落位、字号上限 14pt，修复 WPS 下长图注溢出被裁（真实 8 页导出 cov_min 0.63→1.0）。
- **管线与交付**：新增 `scripts/pipeline.py`（extract/profile 若缺 → build → verify_deck → evidence_map → verify_export → 预览/交付件，给 `--result-fields` 时含 finalize）；`finalize.py` 修复源/目标同路径复制 (`PermissionError`)。
- **示例/测试/基准**：新增 `examples/`（make_demo_fixtures.py、demo_case/facts/plan、gold_standard.json、README）、`tests/test_skill.py`（临时目录便携自测）、`benchmark/`（baseline_naive.py、run_benchmark.py、实测 report.md/report.json）；根目录补 `LICENSE.txt`、`CHANGELOG.md`。
- **文档**：SKILL.md / SUBMISSION.md / schemas.md 统一六阶段主路径，补 table / 9 动作 / quality / png_only / render_chart / pipeline 说明。
- **预检加固（同日）**：修复 python-pptx 路径无正文占位符版式（`blank`/`section` 等）静默丢要点、无副标题占位符丢副标题（自动文本框回退）；标准库 `section/title` 不再丢弃 bullets；`verify_deck` 新增 `plan_coverage`（plan 标题/要点/图注未上屏 → CRITICAL）；SKILL 增加「examples/tests/benchmark 正式运行不要执行」预算护栏与 status 口径；新增 `tests/test_stress.py`（中文无模板、4:3 模板、版式名失效、缺图、重复构建、超页、模板篡改、模板缺失 8 项）；`gold_standard.json` 增加 `page_gold` 逐页金标准，benchmark 输出逐页结果（Skill 8/8）。

## v3 — 2026-12-19

- 有模板时字号继承 + 逐页占位符几何估算溢出，放不下才对单页写显式适配字号（body ≥14pt、title ≥20pt）；标准库后备去掉 28/36 截断。
- SKILL.md 精简为六阶段主路径（21.5KB→17.0KB）；plan_skeleton/verify_export/diff 标为可选增强。
- `verify_export` 汇总语义：critical→failed，warnings→partial，其余（含 `render=skipped`）→ok。

## v2 — 2026-12-16

- 新增 `template_profile.py`（版式/占位符/字号/哈希/role→layout）；build 克隆模板版式不动母版/版式/主题，构建前后 sha256 断言（exit 4）；超 `max_slides` exit 3。
- 新增 `verify_export.py`（模板完整性、字体、图片裁切/纵横比/越界；`--pdf` 页数/文本覆盖/越界）；`diff_decks.py`（页级 diff + rollback）；`plan_skeleton.py`；`stage_log.py`；`finalize.py` 四形状 contract 解析。
- adapt 纯标准库后备支持全部动作；WPS Office 真实 PDF 回检并修复 4 个真实缺陷（UTF-8 解码、capture=all 大小写、图片 `a:srcRect` 裁切/无自身 xfrm、replace_picture 语义）。

## v1 — 2026-12-15

- 首版：extract_source / build_deck（python-pptx + 纯标准库后备）/ verify_deck（数字逐字核对、结构、溢出估算）/ evidence_map / finalize；SKILL.md、schemas.md、SUBMISSION.md。
