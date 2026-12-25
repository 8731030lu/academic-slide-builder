# schemas.md — 本 Skill 的 JSON 数据模式（Agent 写作参考）

所有 JSON 均为 UTF-8（读入用 utf-8-sig 兼容 BOM，写出用 utf-8 无 BOM）。字段名固定，未知字段可忽略。`P3:L5` 表示 source.json 中第 3 页第 5 行（行号来自 extract_source.py 输出的 lines[].n）。

## 1. source.json（由 extract_source.py 生成，只读）

```json
{
  "pdf": "/app/work/source/paper.pdf",
  "label": "paper",
  "pages": [{"page": 1, "text": "逐页原始文本", "lines": [{"n": 1, "text": "该行文本"}]}],
  "full_text": "全文",
  "images": [{"id": "p03_emb1", "page": 3, "file": "/app/work/source/images/p03_emb1.png", "bbox": null, "kind": "embedded"}],
  "page_pngs": [{"page": 1, "file": "/app/work/source/pages/page001.png"}],
  "tools_used": ["fitz"],
  "warnings": []
}
```

## 1b. template_profile.json（由 template_profile.py 生成，只读；模板合规的唯一依据）

```json
{
  "schema": "template-profile/v1",
  "source": "/input/materials/template.pptx",
  "label": null,
  "slide_size": {"cx": 12191695, "cy": 6858000, "width_in": 13.333, "height_in": 7.5},
  "part_hashes": {"ppt/slideMasters/slideMaster1.xml": "sha256…", "ppt/slideLayouts/slideLayout1.xml": "…", "ppt/theme/theme1.xml": "…"},
  "template_fonts": ["Calibri", "…（模板主题/run 中出现的字体族）"],
  "theme": {"fonts": {"major": {"latin": "Calibri Light", "ea": "", "cs": ""},
                      "minor": {"latin": "Calibri", "ea": "", "cs": ""}},
            "colors": {"dk1": "#000000", "lt1": "#FFFFFF", "accent1": "#4472C4"}},
  "layouts": [
    {"part": "ppt/slideLayouts/slideLayout1.xml", "name": "Title Slide", "type": "title",
     "has_footer": true, "has_slide_number": true, "has_date": true,
     "placeholders": [{"type": 3, "type_name": "CENTER_TITLE", "raw_type": "ctrTitle", "idx": 0, "name": "Title 1",
                       "box": {"x": 685800, "y": 2130425, "cx": 7772400, "cy": 1470025}}]}
  ],
  "masters": ["ppt/slideMasters/slideMaster1.xml"],
  "role_layout_map": {"title": "Title Slide", "section": "Section Header", "content": "Title and Content",
                      "two_content": "Two Content", "picture": "Picture with Caption",
                      "title_only": "Title Only", "blank": "Blank"},
  "starting_deck": {"slide_count": 1, "slides": [{"index": 1, "part": "ppt/slides/slide1.xml", "layout": "Title and Content",
                                                   "title_preview": "…", "text_count": 2}]},
  "warnings": []
}
```

规则：
- `role_layout_map` 是 build 选版式的默认依据：plan.template.layout_map 省略时按 role 取此映射；映射给出的版式名必须在 `layouts[].name` 中。
- `part_hashes` 是母版/版式/主题的 sha256；build 构建后、verify_export 都会比对，任何改动/缺失即 critical（禁止改模板部件）。
- 页脚/页码规范：`layouts[].has_footer/has_slide_number/has_date` 表明模板是否带这些占位符；generate 模式新建页不主动写页脚（继承版式占位符的显示由母版控制），不得删除版式里的占位符定义。
- `starting_deck.slide_count > 0` 说明输入是"起始稿要改"：用 adapt 模式，复制后仅改指定页。

## 2. facts.json（Agent 从 source.json 提炼；数字/图注必须逐字复制）

```json
{
  "paper_title": "...", "authors": "...", "venue_year": "...",
  "main_line": ["研究问题一句话", "方法与数据", "核心结果1", "核心结果2", "限制", "结论/意义"],
  "numbers": [
    {"text": "94.2%", "quote": "原文含该数字的完整句（逐字）", "source": "P5:L12", "meaning": "精度"}
  ],
  "figures": [
    {"id": "fig3", "paper_label": "Fig. 3", "caption_verbatim": "图注逐字原文", "source": "P7:L3",
     "image": "/app/work/source/images/p07_emb2.png", "use": "embed", "note": "位图，禁止重绘"}
  ],
  "tables": [{"id": "tab2", "paper_label": "Table 2", "cells": [["列头", "..."], ["行", "值(逐字)"]], "source": "P8"}]
}
```

规则：
- numbers[].text 与 quote 必须能从 full_text 中找到（空白归一化后逐字一致）；找不到的数字不要放进 slides。
- 图片 use 取值：`embed`（嵌入原图/页面截图，禁止凭空画曲线）；`redraw`（仅当 tables 中有真实数据且案例要求时，用 matplotlib 画并注明数据来源）；`omit`（不放图，说明原因）。
- 无法确定的内容写 `note` 或省略，不允许按印象补数字。

## 3. plan.json（Agent 编排页级内容；build_deck.py 的输入）

### 3a. plan_skeleton.json（plan_skeleton.py 生成，供改写；不是最终 plan）

```json
{
  "mode": "generate", "_skeleton": true,
  "deck_meta": {"title": "…", "audience": "…", "language": "en", "total_minutes": 20, "max_slides": 12},
  "slides": [{"role": "title", "kind": "cover", "title": "…", "subtitle": "…", "notes": "…",
              "_hints": {"source_pages": [1]}},
             {"role": "content", "kind": "method", "title": "2. Method", "claim": "", "bullets": [], "notes": "",
              "numbers": [], "figure_refs": [], "evidence": [],
              "_hints": {"source_pages": [2, 3], "candidate_numbers": [{"text": "94.2%", "source": "P5:L12", "context": "…"}],
                         "candidate_figure": [{"id": "fig3", "caption_verbatim": "Figure 3. …", "source": "P6:L2"}]}}],
  "_meta": {"page_budget": 12, "constraints": {"max_slides": 12, "total_minutes": 20, "audience": "…", "language": "en"},
            "sections": [{"name": "2. Method", "kind": "method", "pages": [2, 3]}],
            "candidate_numbers": [...], "candidate_figures": [...],
            "hints": ["…"]}
}
```
规则：页数不超过 `_meta.page_budget`；title/claim/bullets/notes/evidence 需 Agent 重写；numbers 只能从 `candidate_numbers` 逐字复制；figure_refs 只能用 `candidate_figures` 的 id、caption 逐字。下划线开头的键（`_skeleton/_hints/_meta`）build 会忽略。

### 3b. generate 模式（从论文/材料生成整稿）

```json
{
  "mode": "generate",
  "deck_meta": {"title": "汇报标题", "audience": "评审", "language": "zh",
                "total_minutes": 20, "max_slides": 12},
  "font": {"latin": "Arial", "east_asian": "Noto Sans CJK SC", "size_body": 18, "size_title": 28,
           "override_template": false, "latin_override": ""},
  "template": {"path": "/input/materials/template.pptx",
               "layout_map": {"title": "Title Slide", "content": "Title and Content", "picture": "Picture with Caption"}},
  "allowed_extra_numbers": ["20", "12"],
  "slides": [
    {
      "role": "title", "kind": "cover", "title": "论文题目", "subtitle": "作者 · 期刊年份 · 汇报人",
      "notes": "开场讲稿：一句话点题"
    },
    {
      "role": "section", "kind": "context", "title": "研究问题",
      "notes": "本节讲稿"
    },
    {
      "role": "content", "kind": "context",
      "title": "一句话页标题（可为主张）",
      "claim": "本页唯一主张（一句话）",
      "bullets": [{"level": 0, "text": "要点1（数字必须逐字）"}, {"level": 1, "text": "支撑细节"}],
      "figure_refs": ["fig3"],
      "caption": "Fig. 3: 图注逐字原文",
      "numbers": ["94.2%"],
      "evidence": ["P5:L12", "P7:L3"],
      "notes": "本页讲稿：先讲 claim，再展开要点，最后指图"
    },
    {
      "role": "picture", "kind": "result",
      "title": "核心结果页标题", "claim": "...", "figure_refs": ["fig4"],
      "caption": "Fig. 4: ...", "numbers": ["0.87"], "evidence": ["P9:L2"], "notes": "..."
    },
    {"role": "blank", "kind": "takeaway", "title": "结论与限制", "bullets": [...], "notes": "..."}
  ]
}
```

约束：
- `role` ∈ title/section/content/two_content/picture/title_only/blank；`kind` 为叙事角色标签（cover/context/method/result/limit/takeaway 等，可自取但每页必填）。
- 每页 ≤1 条 claim、≤4 条要点、每条 ≤25 字（中文）/≤15 词（英文）；一页一个数字主张更稳。
- `numbers[]` 必须是 facts.numbers[].text 中已有的条目；`figure_refs[]` 必须是 facts.figures[].id。
- `evidence[]` 用 `P页:L行` 键指向 source.json 行号；允许 `P页`（整页）。
- 页序默认遵循论文主线：cover → 问题 → 方法(压缩) → 结果(每个核心结果一页) → 限制 → 结论；图按论文编号顺序出现。
- 所有幻灯片文本必须用论文语言 + case 指定语言；max_slides 必须满足 case 约束（build 超页 exit 3）。
- **模板字号/字体的继承规则（v3）**：
  - 有模板时，`size_body`/`size_title` 默认**不应用**（继承模板 txStyles/占位符字号层级）；build 逐页按占位符几何估算溢出：**放得下则不写 sz（继续继承）；放不下才对该页写显式适配字号**（body 从继承值逐级下调到 ≥14pt、title ≥20pt），并记 build log `slide N (...): template size fit → body 32->23pt`。要强制整体覆盖才设 `"override_template": true` 并记入 build log。
  - 标准库后备同规则：继承 master 字号（不再截到 28/36），正文用 `_fit_bullets`、标题按 `LayoutBox.title_box()` 逐级下调（≥20pt）；标题/图注不带项目符号，图注宽度按栏宽预留行高（不再溢出页面）。
  - 有模板时，run 不写 `a:latin`（继承主题 minor 字体）；要强制西文字体用 `"latin_override": "Arial"`（v4：同时作用于正文 run 与表格 run）。
  - `east_asian` 若给出，会显式写入每个 run 的 `a:ea`（中文字体需要它）；没有模板时 `latin` 会写入每个 run。
  - 无模板时 `size_body`/`size_title`/`latin` 正常应用。
- **表格（v4，可选）**：页对象加 `"table"` 即插入**原生可编辑 pptx 表格**（两引擎均支持，替代 bullets 或单独成页；不要与 bullets 同页，verify 会报 `table_with_bullets` 警告）：
  ```json
  "table": {"ref": "tab2", "caption": "Table 2. 逐字表题"},
  // 或直接给逐字单元格（等价、便于小表）：
  "table": {"headers": ["Model", "Accuracy"], "rows": [["Ours", "94.2%"], ["Prior", "91.1%"]],
            "caption": "Table 2. ...", "font_pt": 14}
  ```
  `ref` 指向 `facts.tables[].id`，单元格 `cells[0]` 为表头、`cells[1:]` 为数据行，逐字取自原文；`caption` 缺省用 `paper_label`。表格单元文字同样被 verify_deck 纳入逐字数字核对。
- **按数据表重绘（v4）**：`figures[].use="redraw"` 时用 `render_chart.py --facts facts.json --table <id> --out figures/fig.png --type bar|hbar|line|scatter --x 0 --y 1`（只读 facts.tables[].cells 的真实数值，非数值报错 exit 2）。图注仍需逐字；`numbers`/`evidence` 标出数据表来源页。

### 3c. adapt 模式（修改已有起始稿）

```json
{
  "mode": "adapt",
  "deck_meta": {"max_slides": 12},
  "allowed_extra_numbers": ["12", "20", "2026"],
  "template": {"path": "/input/materials/start.pptx"},
  "edits": [
    {"slide": 3, "actions": [
      {"type": "set_title", "text": "新标题"},
      {"type": "set_body", "paragraphs": [{"level": 0, "text": "..."}]},
      {"type": "set_notes", "text": "新讲稿"},
      {"type": "replace_picture", "file": "/app/work/source/images/p07_emb2.png"},
      {"type": "set_caption", "text": "Fig. 3: ..."},
      {"type": "set_style", "target": "title", "bold": true, "color": "1F4E79", "font_pt": 28}
    ],
     "evidence": ["P7:L3"], "numbers": ["94.2%"]},
    {"slide": 7, "actions": [{"type": "delete_slide"}]},
    {"actions": [{"type": "add_slide", "role": "content", "title": "新增页标题",
                  "bullets": ["要点（数字逐字）"], "notes": "讲稿"}]},
    {"actions": [{"type": "move_slide", "slide": 7, "to": 2}]}
  ]
}
```

约束：只改 plan 指定的页/占位符；**v4 支持 9 种动作**（两引擎同语义）：`set_title` / `set_body` / `set_notes` / `set_caption` / `replace_picture` / `delete_slide` / `set_style`（target=title|body|caption|all，可给 bold/italic/font_pt/color）/ `add_slide`（edits 条目可不带 `slide`，新页追加在末尾，按 role 选版式并写入 title/bullets/notes；新页用 `slide` 序号或 `move_slide` 调整位置）/ `move_slide`（`{"slide": i, "to": j}` 1-based 目标位置）。不动母版与版式；每次改动写进 change_log。`evidence`/`numbers` 挂在 edit 级，由 evidence_map.py 生成修改页的证据映射（数字仍需逐字出自 facts）。起始稿已有的元数据数字（年份、时长、模板固定文字）放进 `allowed_extra_numbers`，否则 verify_deck 会报未匹配。python-pptx 不可用时，纯标准库后备同样支持全部 9 种动作。

## 4. export_check.json（由 verify_export.py 生成，只读）

```json
{
  "schema": "export-check/v1",
  "deck": "/app/work/decks/deck_v1.pptx",
  "profile": "/app/work/template_profile.json",
  "slide_count": 8,
  "status": "ok|partial|failed",
  "checks": {
    "template_integrity": {"source": "profile", "ok": true, "changed_parts": [], "missing_in_deck": [],
                           "layouts_used": ["Title Slide", "…"], "unknown_layouts": [],
                           "footer_layouts": 11, "slide_number_layouts": 11},
    "fonts": {"explicit_fonts": [], "allowed_sample": ["…"], "unknown": [], "missing_in_system": [],
              "system_fonts_probe": "dir", "ok": true},
    "images": {"count": 2, "bad_aspect": [], "cropped": [], "out_of_bounds": [],
               "frame_from_layout_placeholder": [],
               "items": [{"slide": 5, "name": "Picture 4", "src_px": [1275, 1650], "placed_in": [3.48, 4.5],
                          "crop": {}, "cropped": false, "frame_from_layout_placeholder": false,
                          "ratio_diff": 0.0, "aspect_ok": true, "in_bounds": true}],
               "note": null, "ok": true},
    "render": {"attempted": true, "status": "ok|skipped|failed|png_only", "pdf": "…", "renderer": "soffice|external(--pdf)|external(--png-dir)",
               "pngs": [], "contact_sheet": "…", "pdf_pages": 8, "pdf_page_count_source": "pypdf",
               "png_count": 8, "reason": null},
    "bbox": {"pages": 8, "words": 176, "out_of_page": [], "near_edge_count": 0, "error": null},
    "text_coverage": {"per_slide": [{"slide": 1, "chars": 82, "coverage": 1.0}], "min": 1.0,
                      "error": null, "opener": "python-pptx"},
    "export": {"attempted": true, "ok": true, "pdf_pages": 8, "slides": 8}
  },
  "critical": [],
  "warnings": []
}
```

判定规则（v2）：
- `template_integrity`：母版/版式/主题 sha256 与 profile.part_hashes 不一致（`changed_parts`）、部件缺失（`missing_in_deck`）、或用了 profile 里没有的版式（`unknown_layouts`）→ critical。未传 `--profile` 时 `ok: null`（不检查）。
- `fonts`：deck 中显式 `a:latin`/`a:ea` 字体族 ⊆ 模板主题字体 ∪ template_fonts ∪ {Arial, Calibri, Times New Roman} ∪ `--allow-font`；否则警告。系统字体缺失（`missing_in_system`）仅警告。
- `images`（直接解析 slide XML，含占位符图片）：`items[]` 每张 `p:pic` 给出 `src_px`（源图像素）、`placed_in`（显示框英寸）、`crop`（`srcRect` 边裁比例，l/t/r/b）、`frame_from_layout_placeholder`（是否无自身 xfrm、继承版式占位符几何）。显示框宽高比与「裁切后有效源图比例」差 > `--font-tol`（默认 0.005，即拉伸/压扁）→ `bad_aspect` critical；`srcRect` 非零裁切 → `cropped` critical（图片被裁掉）；`in_bounds` 为 false → `out_of_bounds` critical；`frame_from_layout_placeholder` 非空 → 警告（WPS 等渲染器可能不绘制这种 p:pic，应写显式 xfrm）。
- `render`：`--no-render` 或找不到 soffice 且未给 `--pdf` → skipped（**不降级 status**，记 `checks.render.status=skipped` 与 `note`；须在 uncertainty 说明未做渲染回检）；给了 `--pdf` 直接回检该 PDF（`renderer: "external(--pdf)"`）；**v4 新增 `--png-dir DIR`**：把平台渲染器（office-renderer / pdf-render-tool）已产出的逐页 PNG 复制为预览并生成 contact sheet；无 PDF 时 `render.status="png_only"`（不降级 status）、`png_source="external(--png-dir)"`，PNG 张数与页数不一致 → `png previews count(N) != slides(M)` 警告（不做文本覆盖/越界回检，需在 uncertainty 说明未做 PDF 回检）；渲染失败（有 soffice 但转换报错）仍记 warning。
- `status`（v3）：critical 非空 → failed（exit 1）；有 warnings → partial；否则（含 render=skipped 且无告警）→ ok；`png_only` 同 skipped 不降级。
- `export`：PDF 页数 ≠ pptx 页数 → critical（`page_count_ok` 语义即 `ok`）。
- `bbox`：词框越出页面 → critical（注意 poppler 会把越界词裁到页边，此时靠 text_coverage 捕获丢失）。
- `text_coverage`：逐页把 pptx 文本与 PDF 文本归一到 alnum+CJK 字符，`per_slide[].coverage` 覆盖率 <0.90 → critical；0.90–0.99 → 警告；≥0.99 → ok。`near_edge_count` >0 提示贴边，可能被裁。
- `status`：critical 非空 → failed（exit 1）；仅警告或无渲染 → partial；全过 → ok。

## 5. diff_vN.json（由 diff_decks.py 生成，只读）

```json
{
  "schema": "deck-diff/v1",
  "base": "deck_v1.pptx", "new": "deck_v2.pptx", "opener": {"base": "python-pptx", "new": "python-pptx"},
  "slide_count": {"base": 8, "new": 7},
  "slides": [
    {"index": 7, "status": "modified",
     "changes": {"title": {"before": "Limitations", "after": "Limitations (Revised)"},
                 "body": {"before": ["..."], "after": ["..."],
                          "diff": {"added": ["Next: uncertainty quantification"], "removed": ["…"]}},
                 "notes": {"before_len": 154, "after_len": 74}}},
    {"index": 8, "status": "removed"},
    {"index": 1, "status": "unchanged"}
  ],
  "modified_slides": [7, 8], "unchanged_slides": [1, 2, 3, 4, 5, 6],
  "template_parts": {"unchanged": true, "changed_parts": [], "part_count": 14},
  "masters_layouts_themes_identical": true,
  "other_slides_unchanged": true
}
```

规则：`unchanged_slides` 是未改页逐页比对后（标题/正文/备注/图片/版式全同）的未改页号清单，`other_slides_unchanged` 为 true 即证明只有 modified_slides 被动了；`masters_layouts_themes_identical` 必须为 true（模板部件哈希全同）。`--change-log FILE --version N` 会自动向 change_log 追加一条 `structure_diff` 记录；`--rollback N --decks-dir DIR --out FILE --change-log FILE --why TXT` 复制第 N 版并追加 rollback 记录。

## 6. build_log_vN.json / run_log.jsonl（运行记录）

```json
// build_log_vN.json（build_deck.py 生成）
{"version": "1", "engine": "python-pptx|stdlib-ooXML|python-pptx(adapt)|stdlib-ooXML(fallback)",
 "log": ["slide added: role=content layout=Title and Content title=…", "…"],
 "template_integrity": {"checked": true, "ok": true, "changed_parts": [], "missing_parts": []},
 "actual_slides": 8, "max_slides": 12, "profile": "template_profile.json"}
```
```jsonl
{"time": "2026-12-16T08:00:00Z", "stage": "p4_build", "status": "ok", "detail": "deck_v1 8 slides engine=python-pptx template_ok=True"}
{"time": "2026-12-16T08:00:05Z", "stage": "p5_verify_export", "status": "skipped", "detail": "no soffice in PATH; use platform office-renderer to provide PDF"}
```
`stage_log.py --log FILE --stage NAME --status ok|failed|skipped|warning --detail TEXT` 追加一行（JSONL，utf-8）。

## 6b. verify_report.json（verify_deck.py 生成，只读）

```json
{
  "deck": "decks/deck_v1.pptx", "opener": "python-pptx", "slide_count": 8,
  "passed": true,
  "checks": [{"name": "structure", "slides": 8}, {"name": "plan_coverage", "missing": 0},
             {"name": "numbers", "checked": 26, "unmatched": 0}],
  "critical": [], "warnings": [],
  "font_estimate": {"body_pt": 32.0, "title_pt": 44.0, "source": "template_master_txStyles|plan.font|plan.font(override_template)",
                    "template": "/input/materials/template.pptx"},
  "overflow": [{"slide": 3, "text": "…", "est_lines": 19, "font_pt": 32.0}],
  "quality": {"bullets_over": [], "notes_short": [], "notes_long": [], "notes_seconds": [],
              "kinds_present": ["cover", "method", "result", "limit", "takeaway"], "kinds_missing": [],
              "figure_refs_unknown": [], "figure_order_unusual": [], "table_with_bullets": []},
  "render": {"status": "ok|skipped|failed", "pdf_pages": 8, "pngs": []}
}
```

规则（v3）：有模板且未 `override_template` 时，`font_estimate.source=template_master_txStyles`，溢出估算逐页取该页正文占位符在版式/master 中继承的字号（如 Section Header 20pt、Title and Content 32pt）；若该页文本框有显式 run 字号（build 的 fit 回退），**优先用该显式字号**（`collect_texts_pptx` 的 `boxes[].sz_pt`），因此 fit 回退后不会重复报溢出。`overflow` 命中只产生 warning（不改变 passed），提示需要删字/拆页；无模板或 override 时用 plan.font 字号。`critical` 非空 → passed=false、exit 1。

规则（v4）：新增 `plan_coverage`（plan → deck 内容覆盖）：generate 模式每页 plan 的 `title`、每条 `bullets[].text`、`caption` 归一化去空白后必须出现在 deck 对应页文本中；任一缺失记 CRITICAL（`plan_coverage_missing` 列出 slide/what/text），防止无正文占位符版式静默丢要点/图注。adapt 模式 plan_slides 为空跳过。

规则（v4）：新增 `quality` 内容质量检查（只产生 warning，不改变 passed；检查对象为 plan 与生成的 deck 文本，adapt 模式仅查讲稿/结构）：
- `bullets_over`：一页 >4 条要点，或单条 >25 CJK 字 / >15 词（中英按字符统计）。
- `notes_short` / `notes_long` / `notes_seconds`：讲稿 <12 词（约 <4 秒）、>150 词或预计 >150 秒（CJK 3.5 字/秒、英文 2.4 词/秒）；`notes_seconds` 记录每页预估秒数。
- `kinds_missing`：≥5 页 generate 稿缺少 cover/context/method/result/limit/takeaway 中的某些叙事角色。
- `figure_refs_unknown` / `figure_order_unusual`：cite 了 facts 里没有的图 id，或图编号（Fig. 1, 2, 3…）未按升序出现。
- `table_with_bullets`：同页既有 table 又有 bullets（会重叠）→ 应二选一或拆页。
- 表格单元格文字（`a:tbl`）也计入数字逐字核对；表格框跳过正文溢出估算。
- `--render` 若用外部渲染 PNG，可把 `--png-dir` 传给 verify_export 生成预览（见 §4）。

## 6c. 辅助脚本：render_chart.py / pipeline.py（v4）

```bash
# 按 facts.tables[].cells 的真实数值重绘（仅 use=redraw 时使用；非数值/缺表 exit 2）
python3 render_chart.py --facts facts.json --table tab2 --out figures/fig_tab2.png \
  --type bar|hbar|line|scatter --x 0 --y 1 [--title ...] [--xlabel ...] [--ylabel ...] [--dpi 200]

# 机械管线：extract/profile（若缺）→ build → verify_deck → evidence_map → verify_export → 复制交付件；可选 finalize
python3 pipeline.py --case case.json --plan plan.json --facts facts.json --work work --out output \
  [--paper paper.pdf] [--template template.pptx] [--profile template_profile.json] [--max-slides N] \
  [--pdf rendered.pdf | --png-dir previews/ | --no-render] [--allow-font FONT ...] \
  [--result-fields result_fields.json]
```
`pipeline.py` 把 build/verify/evidence/export 四步串成一次调用（结果写 `work/pipeline_results.json`，预览从 `export_check/slides` 或 `verify/slides` 复制到 `output/previews/`；提供 `--result-fields` 时自动跑 finalize）。无真实 PDF/PNG 时务必加 `--no-render`，并在 uncertainty 注明未做渲染回检。

## 7. result_fields.json（finalize.py 的输入，Agent 按 output_contract 填写）

case.json 中的 `output_contract`（或 outputContract/contract/outputs/result_schema 键）列出平台要求的全部字段，支持四种形状：dict（字段→spec）、字段名列表、对象列表（`name|field|key|id|path`）、嵌套包装（`fields|required|properties|schema`）。Agent 逐个填值：

```json
{
  "status": "complete",
  "<contract字段1>": "deck_final.pptx",
  "<contract字段2>": ["previews/slide-01.png"],
  "uncertainty": ["该页图 2 为矢量图，只能整页截图"]
}
```

取值规则：文件类字段填相对 /app/output 的路径；数值类填数字；文本类填字符串。填不出如实留空并在 uncertainty 说明；finalize 会报 `missing_fields` + `missing_hints` 并以 exit 1 提示补齐。contract 缺失时只填 status 与 uncertainty。finalize 的 result.json 额外登记 `export_check.json`、`template_profile.json`、`run_log.jsonl`、`diff_*.json`，`checks` 里汇总 `content`（verify_report，仅 critical 使 passed=false，warnings 不影响）与 `template_export`（export_check）。
**status 口径（v4）**：critical 未修复（数字/图注不匹配、空页/无讲稿、模板完整性破坏、导出 PDF 覆盖 <0.90/越界/页数不符）或必需文件/契约字段缺失 → `partial`/`failed`；**仅有 warning（quality 告警、系统缺字体、`render=skipped` 或 `png_only`）且 `verify_report.passed=true` 时用 `complete`**，并在 `uncertainty` 逐条写明未闭环告警与未做 PDF 回检；不得把 skipped 写成已渲染。

## 8. change_log.json（版本记录，数组，每轮构建追加）

```json
[
  {"version": 1, "time": "ISO时间或相对时间", "what": "首版：14页，按论文主线", "why": "案例要求12分钟", "diff": "无"},
  {"version": 2, "time": "...", "what": "第9页数字改为逐字 '94.2%'", "why": "verify 检出未匹配数字", "diff": "plan.json slides[8].bullets[0]"},
  {"version": 2, "time": "...", "kind": "structure_diff", "what": "…", "why": "…", "diff": {"modified_slides": [7, 8], "unchanged_slides": [1, 2, 3, 4, 5, 6]}}
]
```

## 9. 常见失败与处置（脚本均不编造，如实报错）

| 现象 | 处置 |
|-|-|
| 论文缺图/图为位图无法取数 | 嵌入原图或整页截图，caption 逐字；note 说明；禁画替代曲线 |
| 模板槽位不足/版式名不匹配 | 按 template_profile.role_layout_map 选版式；仍不足用 title_only/blank + 手写几何，并在 build log 说明 |
| 模板完整性 critical（母版/版式/主题被改） | 检查是否误改模板或在 generate 模式写了页脚；从原模板重建；误改的产出用 `diff_decks.py --rollback` 回退；绝不允许修改母版/版式/主题部件 |
| 页数超限（build exit 3） | 先合并结果页/压缩方法页/限制页；仍超限则在 result 中如实说明取舍，不改 max_slides 约束 |
| 字体告警（unknown） | 有模板：删掉 plan.font 硬编码走继承，或 plan.font.east_asian 加 `--allow-font`；无模板：换成模板主题/系统可用字体 |
| 图片纵横比 critical | 检查 plan.figure 或 placeholder 几何；用 build 自动等比适配，禁止手动拉伸 |
| PDF 文本覆盖 < 0.90 | 该页文字被裁/丢字：缩短要点、拆页或让 build 自动回退字号；重跑 verify_export |
| 渲染器缺失 | verify 如实记录 skipped/png_only；有平台 PDF 时 `--pdf` 回检、有平台逐页 PNG 时 `--png-dir` 落预览；未做 PDF 回检写进 uncertainty，不谎报已渲染 |
| 表格与要点同页（table_with_bullets） | 同页只有表格或只有要点；大表单独成页 |
| plan 内容未上屏（plan_coverage critical） | 标题/要点/图注没写进 deck：检查版式是否有正文占位符（build 已对 blank/section/title 回退文本框）；仍缺失则重建并查 build_log |
| redraw 非数值/缺表（exit 2） | 只用 facts.tables 真有数值的表；否则改用原文图/页面截图 embed，不放重绘示意图 |
| python-pptx 不可用 | build_deck 自动落到纯标准库 OOXML 路径（generate 与 adapt 全部动作均支持；表格用 a:tbl，标题/图注无项目符号） |
