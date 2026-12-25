---
name: academic-slide-builder
description: 把论文/研究材料做成可编辑、可核验的学术演示稿（pptx + 逐页讲稿 + 页级证据映射 + 模板约束与字号适配 + 原生表格/按数据表重绘 + 导出回检与真实预览 + 版本 diff/回滚）。当任务要求生成或编辑学术 PPT/演示稿/组会汇报时使用：先读契约与模板画像，数字/图注/表格值逐字取自原文，按既定母版/版式/字号层级成稿（模板字号放不下时按页自动回退适配字号），用脚本构建、内容复核、强制真实 PDF/PNG 预览与导出回检，并产出页级证据映射与可独立复核的 result.json。
---

# Academic Slide Builder

## 目标与承诺

把固定论文/研究材料做成**能讲、能改、能复核**的演示稿：每页一个主张、数字与图注逐字取自原文、图表真实（只嵌原图或按数据表重绘）；**在既定模板约束下成稿**——母版/版式/主题/页脚与页码占位符不被破坏，页数不超上限，**模板字号层级默认继承、估算溢出时按页回退到适配字号**；导出后可用真实 PDF 回检文本覆盖与越界；每页内容可追溯到论文页码行号，多轮修改有页级 diff、可回退。

职责边界：只做模板合规、内容取舍、页序规划、槽位填充、证据映射与检查；不做文献综述、不改写论文事实。

## 硬性规则（每条都影响评分）

1. **逐字事实**：幻灯片上任何数字、图注、表格值必须逐字复制自原文（空白归一化后一致），禁止取整、换算、补造。`verify_deck.py` 会机械核对。
2. **真实图表**：只用论文原图（内嵌位图或页面截图）或按论文数据表真实重绘的图；禁止占位图、示意曲线、凭空数据。图注逐字；图片等比居中适配（不写 `a:srcRect` 裁切，显示框写显式 xfrm，不越出页面）。重绘只用 `render_chart.py` 读取 `facts.tables[].cells` 的真实数值 `<id>`；原生表格（`plan.slides[].table`）单元格文字逐字复制、同样受数字核对。
3. **一页一主张**：每页 ≤1 条 claim、≤4 条要点、每条 ≤25 字（中文）或 ≤15 词（英文）。数字密集页拆页。
4. **模板约束优先**：有模板时先读 `template_profile.json`（版式清单、占位符几何、主题字体配色、页脚/页码占位符、role→layout 映射）；只允许在模板已有版式上建页/改页；**永远不改**母版、slideLayout、主题（构建前后 sha256 断言，改动即 exit 4）。默认继承模板字号层级与主题字体（不写 `a:latin`、不写 28/18pt）；**build 会按每页占位符几何估算溢出，放不下时自动对该页写显式适配字号（body ≥14pt、title ≥20pt）并记入 build log**——不要用 `font.override_template` 当默认解法，仅案例明确要求时使用。页数超 `max_slides` 时 build 直接拒绝（exit 3）。
5. **每页可追溯**：每页填 `evidence`（`P页:L行`，行号来自 source.json）与 `numbers`/`figure_refs`；evidence_map 由脚本生成。
6. **每页写讲稿**（notes）：先讲 claim、再展开、最后指图；建议 30–90 秒口语化讲解（至少 12 词；超过 150 词或预计 >150 秒 `verify_deck` 会告警，见 `quality`）。
7. **导出检查与真实预览（强制性）**：`verify_export.py` 检查模板完整性、显式字体、图片裁切/纵横比/越界；**有平台渲染工具（`environment/resources.yaml` 中的 office-renderer / pdf-render-tool）或 soffice 时，必须产出真实 PDF 或逐页 PNG 做回检并把预览落到 `/app/output/previews/`**：有 PDF → `--pdf`（页数/逐页文本覆盖/越界）；只有逐页 PNG → `--png-dir`（预览+contact sheet，`render.status=png_only`）。result.json 的 `previews` 字段必须指向这些真实渲染图，不得用空图/脚本伪图。**只有环境确实没有渲染能力时**才允许 `render=skipped`（不降级 status），且必须写进 uncertainty，不得谎报。
8. **诚实汇报**：状态只能是 complete/partial/failed；缺材料、缺工具、缺渲染都写进 uncertainty 与运行日志；不虚构文件或数据。
9. **尽早落盘**：关键中间产物（source、template_profile、facts、plan、deck、报告）及时复制到 /app/output，防止超时丢成果。

## 输入（运行环境）

- 输入：`/input/case.json` 与 `/input/task.md`（先完整读）；材料（论文 PDF、模板 pptx、起始稿、数据表）路径在 case.json 中，**实际读文件**。
- 输出目录 `/app/output`；工作目录 `/app/work`；脚本在 `/skills/weekly-skill/scripts/`（先 `ls` 确认实际位置）。
- 预算：64 次模型请求、900 秒、单次回复 ≤16384 tokens。**默认只跑核心路径（下面阶段 0–6）**；可选增强只在剩余预算允许时启用。脚本承担机械工作，模型只做内容判断。

## 脚本清单（scripts/）

| 脚本 | 用途 | 必跑? |
| --- | --- | --- |
| `extract_source.py` | PDF → source.json（逐页文本+行号、内嵌图、页面 PNG） | 是 |
| `template_profile.py` | 模板/起始稿 → template_profile.json（版式、占位符、主题字体配色、部件哈希、role→layout） | 有模板时必跑 |
| `build_deck.py` | plan → deck_vN.pptx；模板克隆、页数保护、模板哈希断言、逐页字号适配、原生表格、adapt 九动作（含标准库后备） | 是 |
| `verify_deck.py` | 内容复核：结构、数字逐字（含表格单元格）、图注、讲稿、要点密度/讲稿时长/叙事角色等内容质量告警、按模板逐版式/显式字号估溢出 | 是 |
| `evidence_map.py` | 页级证据映射（P页:L行 → slide） | 是 |
| `finalize.py` | 汇总产物、写 result.json（契约多形状解析、缺字段提示） | 是 |
| `verify_export.py` | 导出回检：模板完整性、字体、图片裁切/纵横比/越界；`--pdf` 页数/文本覆盖/越界；`--png-dir` 平台渲染预览落盘 | 有 PDF/PNG 时必跑 |
| `render_chart.py` | facts.tables 真实数值 → 重绘图 PNG（仅 use=redraw 时） | 按需 |
| `pipeline.py` | 内容定稿后的机械管线：build→verify→evidence→export→预览/交付件（可选 finalize） | 可选 |
| `diff_decks.py` | 页级 diff 与回滚 | 修改过多版时 |
| `plan_skeleton.py` | source+case → 页数预算/章节/候选数字图注/页序骨架 | 长论文或手工编排费 token 时 |
| `stage_log.py` | 向 run_log.jsonl 追加阶段记录（成本极低，建议保留） | 建议 |
| `schemas.md` | 各 JSON schema、失败处置表、细则 | 参考 |

## 阶段 0 — 读契约（≤2 请求）

1. 读 `/input/case.json` 与 `/input/task.md` 全文，记下 case_id、`output_contract` 全部字段、约束（受众、语言、时长、`max_slides`、模板/起始稿路径、材料路径）。
2. 一条 shell 命令盘点工具与材料：
   ```bash
   ls -R /input; ls /skills/weekly-skill/scripts; python3 --version
   cat /input/environment/resources.yaml 2>/dev/null || true   # 平台资源的调用方式/命令模板（office-renderer、pdf-render-tool 等）
   which soffice libreoffice pdftotext pdftoppm fc-list 2>/dev/null; python3 -c "import pptx" 2>&1 | head -1
   ```
   中文汇报额外 `fc-list :lang=zh family | head -20` 找真实中文字体名写进 `plan.font.east_asian`；不确定就留空让系统回退。**把 resources.yaml 中可产出真实 PDF/逐页 PNG 的工具（office-renderer / pdf-render-tool）记下来，阶段 5 强制调用它们生成预览。**
3. `mkdir -p /app/work/source /app/work/decks /app/work/verify /app/output`

## 阶段 1 — 提取原文与模板画像（1–2 请求）

```bash
cd /app/work && python3 /skills/weekly-skill/scripts/extract_source.py \
  --pdf <论文PDF绝对路径> --out-dir /app/work/source --label paper
# 若 case 给了模板/起始稿 pptx（同一请求内跑）：
python3 /skills/weekly-skill/scripts/template_profile.py \
  --template <模板或起始稿路径> --out /app/work/template_profile.json
```
- source.json：逐页文本+行号、内嵌图片、页面 PNG。只读脚本打印的统计，随后按需读切片。
- template_profile.json：`layouts[]`（占位符类型/索引/几何框、has_footer/has_slide_number/has_date）、`theme.fonts/colors`、`part_hashes`、`role_layout_map`、`starting_deck`。**它是版式决策与 build `--profile` 的唯一依据**；模板自带样例页在 generate 模式下被清掉、母版/版式保留。
- 扫描版 PDF：先跑平台 ocr-tool，把识别文本写入 source.json 的 pages，并在 uncertainty 标注「OCR 文本，数字需回看原图核对」。
- 两个文件复制到 /app/output。

## 阶段 2 — 提炼事实 facts.json（2–4 请求）

按 `schemas.md` 第 2 节写 `/app/work/facts.json`：
- 从 source.json 提取研究问题、方法、每个核心结果、限制、结论 → `main_line`。
- 每个上屏数字写进 `numbers[]`：`text` 逐字（如 `94.2%`、`p < 0.001`），`quote` 是含该数字的原文整句（逐字），`source` 写 `P页:L行`。
- 每个图表写进 `figures[]`：`caption_verbatim` 逐字；`image` 指到 source 的内嵌图或页面截图；位图/矢量无法取数一律 `use: embed`；只有 tables 有真实数据且案例要求时才 `redraw`。
- 自查：每个 `numbers.quote` 都能在 source.json 文本里逐字找到；找不到就删或改。写完复制 facts.json 到 /app/output。

## 阶段 3 — 页级编排 plan.json（2–3 请求）

按 schemas.md 第 3 节写 `/app/work/plan.json`。可直接写，也可先用骨架减少漏字段/超页（可选）：

```bash
python3 /skills/weekly-skill/scripts/plan_skeleton.py \
  --case /input/case.json --source /app/work/source/source.json --out /app/work/plan_skeleton.json
```
- 页序 = 论文主线：cover → 研究问题 → 方法（压缩到 1 页）→ 每个核心结果一页 → 限制 → 结论/展望；图按论文编号顺序上页。
- 每页填 `role`（决定版式：title/section/content/two_content/picture/blank）与 `kind`（cover/context/method/result/limit/takeaway）。
- 页数 ≤ case 的 `max_slides`；无约束时按「总时长分钟 ≈ 页数」估；build 超页会 exit 3。
- 语言 = 论文或 case 指定语言；数字、符号、单位与论文一致（不换算）。
- 有模板：`template.path` 填模板路径，`template.layout_map` 可抄 `role_layout_map`（或省略，build 按版式名匹配）；无模板：`template.path` 留空，用内置默认主题。
- 起始稿要改（adapt）：`edits` 只写要改的页与动作，支持 9 种：`set_title`/`set_body`/`set_notes`/`set_caption`/`replace_picture`/`delete_slide`/`set_style`（target=title|body|caption|all，bold/italic/font_pt/color）/`add_slide`（不带 `slide`，按 role 新建页并写 title/bullets/notes）/`move_slide`（`{"slide": i, "to": j}`）；其余页原样保留；`allowed_extra_numbers` 放由案例约束/起始稿元数据推导的数字并注明来源。
- 表格：页对象加 `"table": {"ref": "tab2", "caption": "逐字表题"}`（引用 `facts.tables[].id`）或直接 `"headers"/"rows"` 逐字单元格；原生可编辑 pptx 表格，与 bullets 二选一（同页会重叠）。
- 重绘图：`figures[].use="redraw"` 时用 `render_chart.py --facts facts.json --table tab2 --out figures/fig_tab2.png --type bar|line|... --x 0 --y 1` 生成，再在 plan 的 `figure.file` 指向它；只读真实数据表，非数值报错。

## 阶段 4 — 构建（1–2 请求）

```bash
cd /app/work && python3 /skills/weekly-skill/scripts/build_deck.py \
  --plan plan.json --out decks/deck_v1.pptx --version 1 \
  [--template <模板或起始稿路径>] [--facts facts.json] \
  [--profile template_profile.json] [--max-slides N]
```
- 自动选 python-pptx，缺失/失败时落到纯标准库 OOXML 后备（generate 与 adapt 全动作）。
- 超页 → FATAL + exit 3（先合并页面再重跑）；用了模板 → 比对输入/输出 `ppt/slideMasters|slideLayouts|theme/*.xml` 的 sha256，改动 exit 4；结果写入 `build_log_vN.json`（`template_integrity`、`actual_slides`、`engine`）。
- 有模板时默认继承主题字体与字号层级；**某页在模板字号下估算溢出时，build 会只对该页写显式适配字号**（日志 `slide N (...): template size fit → body 32->23pt`）；核对 build_log 的告警与 fit 记录即可，一般无需手工改字号。
- 构建成功后马上复制 deck 到 /app/output。

## 阶段 5 — 内容复核（1–3 请求）

```bash
cd /app/work && python3 /skills/weekly-skill/scripts/verify_deck.py \
  --deck decks/deck_vN.pptx --plan plan.json --facts facts.json \
  --source source/source.json --out-dir verify --profile template_profile.json
```
- `--profile` 让溢出估算用模板逐版式字号（如 Section Header 20pt、Title and Content 32pt）；build 的适配字号（显式 run sz）优先采用，因此 fit 回退后不应再有溢出告警。
- 按严重度处理：
  1. **未匹配数字（critical）**：改回 source 逐字原文 / 更新 facts，重建新版本并记 change_log。
  2. **无讲稿/空页（critical）**：补 notes 或删页。
  3. **溢出告警**：该页在现用字号下估算仍溢出 → 删字/拆页（不要默认改 override_template）；fit 回退已由 build 做。
  4. **内容质量告警（v4，`report.quality`）**：`bullets_over`（>4 条或单条过长）→ 删减/拆页；`notes_short`/`notes_long`（<12 词或 >150 词/150 秒）→ 改写到 30–90 秒；`kinds_missing`（缺 cover/context/method/result/limit/takeaway）→ 补叙事角色；`figure_refs_unknown`/`figure_order_unusual` → 修引用或调整页序；`table_with_bullets` → 二选一或拆页。
  5. 其余告警（重复标题、图注等）按报告逐条修，最多 3 轮；未解决项写进 uncertainty。
- **强制真实预览（v4 必做）**：用平台 resources.yaml 的 `office-renderer` 把 deck 转 PDF（或 `pdf-render-tool` 转逐页 PNG），然后跑一次导出回检：
  ```bash
  python3 /skills/weekly-skill/scripts/verify_export.py --deck /app/work/decks/deck_vN.pptx \
    --profile /app/work/template_profile.json --out-dir /app/work/export_check \
    --pdf <平台渲染PDF> --allow-font "<plan.font.east_asian>"
  # 若平台只产出逐页 PNG 目录：--png-dir <png目录>（render.status=png_only）
  ```
  随后看 1–2 张关键页预览（`export_check/slides/*.png` 或 `pdf-render-tool` 产物）确认无溢出、图未裁切，并把预览复制到 `/app/output/previews/`。确实无任何渲染能力时才 `--no-render` 且写 uncertainty。

## 阶段 6 — 证据映射与定稿（2–3 请求）

```bash
cd /app/work && python3 /skills/weekly-skill/scripts/evidence_map.py \
  --plan plan.json --facts facts.json [--source source/source.json] --out-dir /app/work
```
`unresolved` 必须清零或写进 uncertainty。

按 case.json 的 `output_contract` 逐字段写 `/app/work/result_fields.json`（文件类填相对 /app/output 的路径；填不出留空并说明）。

用 `stage_log.py` 记关键阶段（成本极低，建议保留）：
```bash
python3 /skills/weekly-skill/scripts/stage_log.py --log /app/work/run_log.jsonl \
  --stage p5_verify --status ok --detail "passed=True unmatched=0"
```

定稿：
```bash
python3 /skills/weekly-skill/scripts/finalize.py \
  --case /input/case.json --result-fields /app/work/result_fields.json \
  --deck /app/work/decks/deck_final.pptx --evidence /app/work/evidence_map.json \
  --verify /app/work/verify/verify_report.json --change-log /app/work/change_log.json \
  --previews /app/output/previews --facts /app/work/facts.json --plan /app/work/plan.json \
  --profile /app/work/template_profile.json \
  [--export-check /app/work/export_check/export_check.json] [--run-log /app/work/run_log.jsonl] \
  [--diff /app/work/diff_v2.json] --out-dir /app/output
```
`--previews` 指向真实渲染预览目录（`export_check/slides` 或 `/app/output/previews`，优先复制到 output 再传）。
finalize 把 result.json（case_id、contract 全部字段、status、checks、sources、uncertainty、change_records 等）与全部产物落盘，并打印缺失字段/缺失文件（含修复提示）——逐条处理后重跑。`output_contract` 兼容 dict / 字段名列表 / 对象列表 / 嵌套 fields|required|properties 四种形状。`--export-check`、`--run-log`、`--diff` 按是否生成过传入即可。

## 可选增强（在剩余预算内按需启用，不是必跑）

1. **`verify_export.py`（有真实 PDF / PNG 时必跑）**：
   ```bash
   python3 /skills/weekly-skill/scripts/verify_export.py \
     --deck decks/deck_vN.pptx --profile template_profile.json \
     --out-dir export_check [--pdf <平台渲染PDF> | --png-dir <逐页PNG目录>] [--allow-font <plan.font.east_asian>]
   ```
   `--pdf`：页数一致、逐页文本覆盖 ≥0.90（0.90–0.99 警告，大小写不敏感）、无越界词框即通过；同时产出逐页 PNG 预览与 contact sheet。`--png-dir`：复制平台渲染 PNG 为预览并生成 contact sheet（无 PDF 时 `render.status=png_only`，不降级；张数≠页数→警告）。无渲染器时 `render=skipped` 不降级，写 uncertainty。
2. **`pipeline.py`（省请求的机械管线）**：内容定稿后一条命令跑 build→verify_deck→evidence_map→verify_export→预览/交付件复制（给 `--result-fields` 时含 finalize）：
   ```bash
   python3 /skills/weekly-skill/scripts/pipeline.py --case case.json --plan plan.json --facts facts.json \
     --work work --out output --profile work/template_profile.json \
     [--pdf rendered.pdf | --png-dir previews/ | --no-render] [--result-fields work/result_fields.json]
   ```
3. **`render_chart.py`**：`use="redraw"` 时按 `facts.tables[].cells` 真实数值出图（bar/hbar/line/scatter；非数值/缺表 exit 2）。
4. **`plan_skeleton.py`**：长论文/页数受限时先出骨架，再在骨架上填内容。
5. **`diff_decks.py` + 回滚**：多版本修改时证明未改页未动、模板部件一致：
   ```bash
   python3 /skills/weekly-skill/scripts/diff_decks.py \
     --base decks/deck_v1.pptx --new decks/deck_v2.pptx --out diff_v2.json \
     --change-log change_log.json --version 2
   # 回退：
   python3 /skills/weekly-skill/scripts/diff_decks.py --rollback 1 \
     --decks-dir decks --out decks/deck_v3.pptx --change-log change_log.json --why "回退到 v1"
   ```

## 版本与 change_log 纪律

- deck 每次构建用新版本号 `deck_vN.pptx`，旧版保留在 /app/work/decks/，最终版复制为 `/app/output/deck_final.pptx`。
- change_log.json 每轮追加：version / what / why / diff（指到 plan 或 facts 的具体改动）；diff_decks 工具模式自动追加 structure_diff，rollback 追加 rollback 记录。

## 异常与兜底（细则见 scripts/schemas.md 处置表）

- 论文缺图/位图无法取数 → 嵌整页截图 + 逐字图注 + note；禁止画替代曲线。
- 模板缺失 → 内置默认主题（白底黑字 16:9），build log 注明；verify_export 不传 `--profile`。
- 模板有但版式/占位符不匹配 → 按 `role_layout_map` 选版式，或降级到最接近版式并记警告。
- 字体缺失 → fc-list 找可用字体写进 `plan.font.east_asian`；有模板时优先继承主题；找不到如实记警告。
- 扫描版 PDF → OCR + 数字以截图为准 + uncertainty。
- 页数超限 → build 拒绝；压缩方法/限制页/合并结果页；仍超限 → 交付可讲版本并在 result 说明取舍。
- 渲染器缺失 → 先查 resources.yaml 是否有 office-renderer / pdf-render-tool 可调用；确实没有才记 render=skipped + uncertainty，不谎报；有 PDF 用 `--pdf`，只有 PNG 用 `--png-dir`。
- 脚本报错先读报错再修；同一策略失败两次换路径，不空转。

## 完成标准（自查清单）

- [ ] `/app/output/result.json` 含 case_id + output_contract 全部字段 + status/checks/sources/uncertainty/change_records
- [ ] deck_final.pptx 可打开、页数 ≤ max_slides、每页有文字与讲稿、每页有 kind/role
- [ ] 模板完整性 ok：母版/版式/主题 sha256 与输入一致、仅用模板已有版式；字号默认继承，溢出页有 fit 回退记录（或 override 已记录）
- [ ] 每页数字逐字匹配原文（verify 通过，含表格单元格）、图注逐字、图表真实（原图或 facts 数据表重绘）、图片未裁切（无 srcRect）未拉伸未越界、显示框有显式 xfrm
- [ ] 内容质量告警已处理或写入 uncertainty（要点密度、讲稿时长、叙事角色、图表引用）
- [ ] **真实预览**：`/app/output/previews/` 有平台渲染出的逐页 PNG/PDF（office-renderer / pdf-render-tool），且导出回检通过（页数一致、覆盖 ≥0.90、无越界）；无渲染能力时 skipped/png_only 与未回检说明写进 uncertainty
- [ ] 修改有 diff_vN.json（未改页 unchanged、模板部件一致）；change_log 记录每轮修改
- [ ] evidence_map.json 每页有 P页:L行 证据；unresolved 为空或已说明
- [ ] run_log.jsonl 记录关键阶段状态（ok/failed/skipped）
