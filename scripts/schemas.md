# schemas.md — 本 Skill 的 JSON 数据模式（Agent 写作参考）

所有 JSON 均为 UTF-8。字段名固定，未知字段可忽略。`P3:L5` 表示 source.json 中第 3 页第 5 行（行号来自 extract_source.py 输出的 lines[].n）。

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

### generate 模式（从论文/材料生成整稿）

```json
{
  "mode": "generate",
  "deck_meta": {"title": "汇报标题", "audience": "评审", "language": "zh",
                "total_minutes": 20, "max_slides": 12},
  "font": {"latin": "Arial", "east_asian": "Noto Sans CJK SC", "size_body": 18, "size_title": 28},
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
- 所有幻灯片文本必须用论文语言 + case 指定语言；max_slides 必须满足 case 约束。

### adapt 模式（修改已有起始稿）

```json
{
  "mode": "adapt",
  "deck_meta": {"max_slides": 12},
  "template": {"path": "/input/materials/start.pptx"},
  "edits": [
    {"slide": 3, "actions": [
      {"type": "set_title", "text": "新标题"},
      {"type": "set_body", "paragraphs": [{"level": 0, "text": "..."}]},
      {"type": "set_notes", "text": "新讲稿"},
      {"type": "replace_picture", "file": "/app/work/source/images/p07_emb2.png"},
      {"type": "set_caption", "text": "Fig. 3: ..."}
    ],
     "evidence": ["P7:L3"], "numbers": ["94.2%"]},
    {"slide": 7, "actions": [{"type": "delete_slide"}]}
  ]
}
```

约束：只改 plan 指定的页/占位符；不新增页（除非案例要求，则用 generate 模式）；不动母版与版式；每次改动写进 change_log。`evidence`/`numbers` 挂在 edit 级，由 evidence_map.py 生成修改页的证据映射（数字仍需逐字出自 facts）。

## 4. result_fields.json（finalize.py 的输入，Agent 按 output_contract 填写）

case.json 中的 `output_contract`（或 contract/outputs 键）列出平台要求的全部字段。Agent 逐个填值：

```json
{
  "status": "complete",
  "<contract字段1>": "deck_final.pptx",
  "<contract字段2>": ["previews/slide-01.png"],
  "uncertainty": ["该页图 2 为矢量图，只能整页截图"]
}
```

取值规则：文件类字段填相对 /app/output 的路径；数值类填数字；文本类填字符串。填不出如实留空并在 uncertainty 说明。contract 缺失时只填 status 与 uncertainty。

## 5. change_log.json（版本记录，数组，每轮构建追加）

```json
[
  {"version": 1, "time": "ISO时间或相对时间", "what": "首版：14页，按论文主线", "why": "案例要求12分钟", "diff": "无"},
  {"version": 2, "time": "...", "what": "第9页数字改为逐字 '94.2%'", "why": "verify 检出未匹配数字", "diff": "plan.json slides[8].bullets[0]"}
]
```

## 6. 常见失败与处置（脚本均不编造，如实报错）

| 现象 | 处置 |
|-|-|
| 论文缺图/图为位图无法取数 | 嵌入原图或整页截图，caption 逐字；note 说明；禁画替代曲线 |
| 模板槽位不足 | layout_map 换版式；仍不足用 blank + 手写几何，并在 build log 说明 |
| 字体缺失 | 用 font-discovery 找可用 CJK/西文字体写进 plan.font；找不到则报告警告 |
| 页数超限 | 压缩方法页与限制页，合并结果页；仍超限则在 result 中如实说明 |
| 导出失败/渲染器缺失 | verify 如实记录 skipped；预览缺失写进 uncertainty；不谎报已渲染 |
| python-pptx 不可用 | build_deck 自动落到纯标准库 OOXML 路径（generate 模式全支持；adapt 仅文本/备注） |
