---
name: academic-slide-builder
description: 把论文/研究材料做成可编辑、可核验的学术演示稿（pptx + 逐页讲稿 + 页级证据映射 + 模板约束校验 + 导出回检 + 版本 diff/回滚）。当任务要求生成或编辑学术 PPT/演示稿/组会汇报时使用：先读模板画像与原文逐字事实，按页级主张在既定母版/版式/字号层级/页脚规范下成稿，再用脚本构建、做内容复核与导出回检（模板完整性、字体、图片纵横比、PDF 文本回检），并产出页级 diff 与可独立复核的结果。
---

# Academic Slide Builder

## 目标与承诺

把固定论文/研究材料做成**能讲、能改、能复核**的演示稿：每页一个主张、数字与图注逐字取自原文、图表真实（嵌原图或按数据表重绘，绝不凭空画）；**在既定模板约束下成稿**——母版/版式/主题/字号层级/页脚与页码占位符不被破坏，页数不超上限；**导出后版式不塌**——模板部件哈希一致、字体有继承或显式落地、图片纵横比未变、用平台渲染的 PDF 回检文本覆盖与越界；每页内容可追溯到论文页码行号，多轮修改有页级 diff、可回退、有运行日志。

本 Skill 的职责边界：只做演示稿的**模板合规、内容取舍、页序规划、槽位填充、证据映射与导出校验**；不做文献综述、不改写论文事实、不开发 PPT 软件本身。

## 硬性规则（每条都影响评分，不得违反）

1. **逐字事实**：幻灯片上的任何数字、图注、表格值必须逐字复制自论文原文（空白归一化后一致）。禁止按印象取整、换算、四舍五入或补造。`verify_deck.py` 会机械核对，查出的未匹配数字必须修正。
2. **真实图表**：只能用论文原图（内嵌位图或页面截图）或按论文数据表真实重绘的图；禁止占位图、示意曲线、凭空数据。图注逐字，不裁切、不拉伸：图片在占位符/几何框内等比居中适配（不写 `a:srcRect` 裁切，显示框显式 xfrm 不依赖版式占位符几何），不越出页面（`verify_export.py` 核对 `srcRect` 裁切、纵横比与越界）。
3. **一页一主张**：每页 ≤1 条 claim、≤4 条要点、每条 ≤25 字（中文）或 ≤15 词（英文）。数字密集的页拆页。
4. **模板约束优先**：先在克隆副本上读 `template_profile.json`（版式清单、占位符、主题字体配色、页脚/页码占位符），只允许在模板已有版式上新建/改页；**永远不改**母版、slideLayout 定义、主题（构建前后对部件做 sha256 断言，改动即构建失败）。有模板时**默认继承模板字号层级与主题字体**，不写死 28/18pt；仅当案例显式要求（`font.override_template: true`）或后备路径几何估计需要时才改，并记入 build log。页数超过 `max_slides` 时构建直接拒绝（exit 3），必须先合并页面。
5. **每页必须可追溯**：每页填 `evidence`（`P页:L行`，行号来自 source.json）与 `numbers`/`figure_refs`；evidence_map 由脚本生成。
6. **每页必须写讲稿**（notes）：30–60 秒口语化讲解，先讲 claim、再展开、最后指图。不讲稿的页会被标为缺项。
7. **导出必须回检**：`verify_export.py` 检查模板完整性、显式字体是否在模板/允许集合、图片 `srcRect` 裁切/纵横比/越界、渲染 PDF 页数/文本覆盖/越界。若运行环境有渲染器（soffice）或平台能给出 PDF（office-renderer / artifact），用 `--pdf` 传入真实导出件；**没有渲染器就如实记 skipped 并写进 uncertainty，不得谎报**。`--pdf` 与渲染解耦：任何来源的真实 PDF 都可回检（文本覆盖按大小写不敏感字符多重集比较，模板 `cap="all"` 渲染成大写不算丢字）。
8. **诚实汇报**：状态只能是 complete/partial/failed；缺材料、缺工具、缺渲染都要写进 uncertainty 与运行日志。产出任何文件都真实存在，不虚构。
9. **尽早落盘**：每完成一个阶段就把中间产物（source、template_profile、facts、plan、deck、报告、run_log）复制到 /app/output，防止超时丢全部成果。

## 输入（运行环境）

- 任务输入：`/input/case.json` 与 `/input/task.md`（事实依据，先完整读取）。
- 材料（论文 PDF、模板 pptx、起始稿、数据表等）路径在 case.json 中给出；**实际读取文件**，不凭文件名猜内容。
- 输出目录：`/app/output`；工作目录：`/app/work`（先创建）。
- 本 Skill 资源目录：`/skills/weekly-skill/`，脚本在 `/skills/weekly-skill/scripts/`（先 `ls` 确认实际位置，与下文不一致时以实际为准）。

预算：64 次模型请求、900 秒、单次回复 ≤16384 tokens。下面每个阶段标注请求配额，务必留余量给修复迭代。脚本承担所有机械工作（提取、画像、构建、核对、导出回检、diff、定稿），模型只做内容判断。

若运行时没有 shell/代码执行工具（罕见）：改用平台 office-renderer/browser-automation 等工具按其自带接口生成与渲染，但 facts.json/plan.json 的逐字事实、页级主张、模板约束、证据映射、诚实状态等数据纪律不变；无法生成的产物如实报 failed，不编造。

## 脚本清单（scripts/）

| 脚本 | 用途 |
| --- | --- |
| `extract_source.py` | PDF → source.json（逐页文本+行号、内嵌图、页面 PNG） |
| `template_profile.py` | 模板/起始稿 → template_profile.json（版式、占位符、主题字体配色、部件哈希、role→layout 映射） |
| `plan_skeleton.py` | source+case → plan_skeleton.json（页数预算、章节检测、候选数字/图注、页序骨架） |
| `build_deck.py` | plan(+profile) → deck_vN.pptx；模板克隆、页数保护、模板哈希断言、adapt 全动作（含标准库后备） |
| `verify_deck.py` | 内容复核：结构、数字逐字、图注、讲稿、溢出估计 |
| `verify_export.py` | 导出回检：模板完整性、字体、图片纵横比/越界、渲染 PDF 页数/文本覆盖/越界 |
| `diff_decks.py` | 页级 diff（新增/删除/修改，未改页哈希证明）与回滚 |
| `evidence_map.py` | 页级证据映射（P页:L行 → slide） |
| `stage_log.py` | 向 run_log.jsonl 追加阶段记录 |
| `finalize.py` | 汇总产物、写 result.json（契约多形状解析） |
| `schemas.md` | 各 JSON schema、失败处置表、模板/渲染细则 |

## 阶段 0 — 读契约（≤2 请求）

1. 读 `/input/case.json` 与 `/input/task.md` 全文。记下：case_id、`output_contract`（result.json 必须包含其全部字段）、约束（受众、语言、时长、页数上限 `max_slides`、模板/起始稿路径、材料路径）、输出要求。
2. 一条 shell 命令盘点工具与材料文件：
   ```bash
   ls -R /input; ls /skills/weekly-skill/scripts; python3 --version; which soffice libreoffice pdftotext pdftoppm fc-list 2>/dev/null; python3 -c "import pptx, fitz" 2>&1 | head -1
   ```
   记下哪些可用；缺失项对应 schemas.md「常见失败与处置」表。中文汇报额外跑 `fc-list :lang=zh family | head -20` 找可用中文字体，把真实存在的字体名写进 plan.font（east_asian），不确定就留空让系统回退。
3. `mkdir -p /app/work/source /app/work/decks /app/work/verify /app/output`

## 阶段 1 — 提取原文与模板画像（2 请求，可并行）

```bash
cd /app/work && python3 /skills/weekly-skill/scripts/extract_source.py \
  --pdf <论文PDF绝对路径> --out-dir /app/work/source --label paper
# 若 case 给了模板/起始稿 pptx：
python3 /skills/weekly-skill/scripts/template_profile.py \
  --template <模板或起始稿路径> --out /app/work/template_profile.json
```
- source.json：逐页文本+行号、内嵌图片、页面渲染 PNG。读完脚本打印的统计行即可；随后只按需读取全文切片。
- template_profile.json：`layouts[]`（每版式占位符类型/索引/几何框、has_footer/has_slide_number/has_date）、`theme.fonts/colors`、`part_hashes`、`role_layout_map`（title/section/content/two_content/picture/title_only/blank → 实际版式名）、`starting_deck`（起始稿页数、每页标题预览）。**这是版式决策的唯一依据**：plan 的 `template.layout_map` 和 build 的 `--profile` 都指向它；模板自带样例页在 generate 模式下会被清掉、母版/版式保留。
- 若 PDF 是扫描版：先跑平台提供的 ocr-tool，把识别文本写入 source.json 的 pages（同构），并在 uncertainty 标注「OCR 文本，数字需回看原图核对」。
- 两个文件都复制到 /app/output。

## 阶段 2 — 提炼事实 facts.json（2–4 请求）

按 `scripts/schemas.md` 第 2 节写 `/app/work/facts.json`。要点：

- 逐段读 source.json 文本（按页切片读，控制上下文），提取研究问题、方法、每个核心结果、限制、结论 → `main_line`。
- 每个打算上屏的数字写进 `numbers[]`：`text` 是**逐字**数字串（如 `94.2%`、`p < 0.001`、`1.2×10⁶` 按原文样式），`quote` 是含该数字的原文整句（逐字），`source` 写 `P页:L行`。
- 每个图表写进 `figures[]`：`caption_verbatim` 逐字；`image` 指到 source 的内嵌图或页面截图；位图/矢量无法取数一律 `use: embed`；只有 tables 里有真实数据且案例要求时才 `redraw`。
- 写完后自查：每个 numbers.quote 都要能在 source.json 文本里逐字找到（归一化空白后）。找不到就删或改。

写完后立即把 facts.json 复制到 /app/output。

## 阶段 3 — 页级编排 plan.json（2–3 请求）

按 schemas.md 第 3 节写 `/app/work/plan.json`。**不要从空白手写整份 plan**：先跑骨架，再在骨架上填内容，既省 token 又避免漏字段/超页：

```bash
python3 /skills/weekly-skill/scripts/plan_skeleton.py \
  --case /input/case.json --source /app/work/source/source.json \
  --out /app/work/plan_skeleton.json
```
骨架给出：`_meta.page_budget`（取自 case 的 max_slides，否则按 total_minutes×0.75）、检测到的章节（`_meta.sections`）、候选数字（`candidate_numbers`，带 P页:L行 与原文句）、候选图注（`candidate_figures`，逐字）、每页占位（role/kind/title/_hints 指到该章节的候选数字与图）。在骨架上写每页 title/claim/bullets/notes/numbers/figure_refs/evidence，然后删除或忽略 `_meta/_hints/_skeleton`（build 不受影响）。

- 页序 = 论文主线：cover(题名页) → 研究问题 → 方法(压缩到 1 页) → 每个核心结果一页 → 限制 → 结论/展望。图按论文编号顺序上页，不跳序颠倒。
- 每页填 `role`（决定版式）与 `kind`（叙事角色：cover/context/method/result/limit/takeaway）。
- 页数 ≤ case 约束的 max_slides；无约束时按「总时长分钟 ≈ 页数」估。build 会在超页时直接拒绝（exit 3）。
- 语言 = 论文语言或 case 指定语言；数字、符号、单位与论文一致（不换算）。
- 有模板：`template.path` 填模板/起始稿路径，`template.layout_map` 抄 template_profile 的 `role_layout_map`（或直接省略，build 会按 profile 的版式名匹配）；无模板：`template.path` 留空，用内置默认主题，plan.font 会应用到正文。
- 案例给的是「起始稿要改」：用 adapt 模式，`edits` 只写要改的页与动作（set_title/set_body/set_notes/set_caption/replace_picture/delete_slide），其余页原样保留；`allowed_extra_numbers` 需包含起始稿已有元数据里的数字（如年份、时长）。
- `allowed_extra_numbers` 只放由案例约束推导的元数据（如时长、页数），并在 plan 里注明来源。

## 阶段 4 — 构建（1–3 请求）

```bash
cd /app/work && python3 /skills/weekly-skill/scripts/build_deck.py \
  --plan plan.json --out decks/deck_v1.pptx --version 1 \
  [--template <模板或起始稿路径>] [--facts facts.json] \
  [--profile template_profile.json] [--max-slides N]
```
- 脚本自动选 python-pptx，缺失或失败时落到纯标准库 OOXML 后备（generate 与 adapt 均支持全动作：文本/备注/图注/换图/删页）。
- 构建前检查：`len(slides) > max_slides`（--max-slides 或 plan.deck_meta.max_slides）→ 打印 FATAL 并 exit 3；先合并页面再重跑。
- 构建后检查：若用了模板，比对输入/输出的 `ppt/slideMasters|slideLayouts|theme/*.xml` sha256，任何改动 → exit 4（绝不允许改母版/版式/主题）；结果写入 `build_log_vN.json` 的 `template_integrity`、`actual_slides`、`engine`。
- 读 build_log：版式选择、字体继承/覆盖说明、字号回退、告警逐条确认。模板槽位不足时按 schemas.md 处置表处理。
- 构建成功后马上复制 deck 到 /app/output（先保住成果）。

## 阶段 5 — 复核与迭代（≤10 请求，通常 3–5 足够）

**5a 内容复核**（有模板时传 `--profile`，溢出估算按模板逐版式继承字号，而非 plan 默认 18pt）：
```bash
cd /app/work && python3 /skills/weekly-skill/scripts/verify_deck.py \
  --deck decks/deck_vN.pptx --plan plan.json --facts facts.json \
  --source source/source.json --out-dir verify --profile template_profile.json --render
```
**5b 导出回检**（有模板必跑；无模板也建议跑）：
```bash
python3 /skills/weekly-skill/scripts/verify_export.py \
  --deck decks/deck_vN.pptx --profile template_profile.json \
  --out-dir export_check [--pdf <平台渲染的PDF>] [--allow-font <plan.font.east_asian>]
```
无渲染器时它会如实记 `render.status=skipped`、`status=partial`；一旦平台能给出真实导出 PDF（office-renderer / artifact），用 `--pdf` 传入即可做页数、逐页文本覆盖（alnum+CJK 字符多重集）、越界词框、near-edge 告警回检，不需要本地 soffice。

读 verify_report.json / export_check.json 与打印摘要，按严重度处理：

1. **未匹配数字（critical）**：把该数字改回 source 中的逐字原文（或从 facts 里取正确值），更新 facts.json/plan.json，重建（版本 +1），把「改了什么、为什么」追加进 change_log.json。
2. **无讲稿/无文字页（critical）**：补 notes 或删除空页。
3. **模板完整性失败（critical）**：说明构建改动了母版/版式/主题或用了模板外的版式 → 改回模板版式，重建；若误改模板，用 `diff_decks.py --rollback` 回退。
4. **字体告警**：显式字体不在模板/允许集合 → 有模板时删掉 plan.font 的硬编码（默认继承），或把 plan.font.east_asian 加进 `--allow-font`；系统缺字体仅是警告，写进 uncertainty。
5. **图片告警/严重**：`srcRect` 裁切（图片被裁）、纵横比变化（拉伸/压扁）、越出页面、或 `p:pic` 没有自身 xfrm 依赖版式占位符几何（WPS 等可能不画）→ 用 build 的等比适配重新生成（勿用 `insert_picture` 直接填占位符，它会裁切且不写 xfrm），重建后再回检。
6. **PDF 回检 critical**：文本覆盖 <0.90（有字丢失/截断）或词框越出页面 → 减少该页文字/拆页/调字号；0.90–0.99 为警告，优先修最差页。
7. **溢出估计告警**：缩短要点或拆页；字号回退已由脚本做，确认即可。有模板时估算字号取自模板逐版式继承值（`verify_report.font_estimate` 记录 body_pt/title_pt 与来源）：告警说明该页在模板大字号下会溢出，优先删字/拆页，而不是把 `override_template` 当默认解法。
8. 每次修改都走「改 plan/facts → 重建新版本 → 再 verify」循环；最多 3 轮，之后未解决项如实写进 uncertainty。
9. 用一次请求浏览 1–2 张关键页 PNG（如结果页、图页），肉眼确认无溢出、图未裁切；发现问题同循环处理。

## 阶段 6 — 修改、diff 与回滚（按需）

```bash
# 修改后的版本与上一版做页级对比（证明未改页未动、模板部件未动）
python3 /skills/weekly-skill/scripts/diff_decks.py \
  --base decks/deck_v1.pptx --new decks/deck_v2.pptx --out diff_v2.json \
  --change-log change_log.json --version 2
# 回退：把 decks/ 里第 N 版复制为指定输出并记入 change_log
python3 /skills/weekly-skill/scripts/diff_decks.py --rollback 1 \
  --decks-dir decks --out decks/deck_v3.pptx --change-log change_log.json --why "回退到 v1"
```
- diff 输出：每页 `unchanged/modified/added/removed`，modified 页给出 title/body（词级增删）/extras/notes/pictures(sha)/layout 的 changes；`unchanged_slides` 给出页号与哈希，证明只动了该动的页；`masters_layouts_themes_identical` 为 true 才算模板未动。
- 适配编辑（adapt）后必跑 diff：确认 delete_slide 之后的页号对齐、其余页 unchanged。
- 每次编辑循环后用 `stage_log.py` 追加一行运行记录（见阶段 7）。

## 阶段 7 — 证据映射与定稿（2–3 请求）

```bash
cd /app/work && python3 /skills/weekly-skill/scripts/evidence_map.py \
  --plan plan.json --facts facts.json [--source source/source.json] --out-dir /app/work
```
unresolved 项必须清零或写进 uncertainty（引用只许真实）。

按 case.json 的 `output_contract` 逐字段写 `/app/work/result_fields.json`（文件类填相对 /app/output 的路径；填不出留空并说明）。

用 `stage_log.py` 记下关键阶段（每阶段一行，供评审回放运行过程）：
```bash
python3 /skills/weekly-skill/scripts/stage_log.py --log /app/work/run_log.jsonl \
  --stage p5_verify_export --status ok --detail "pdf coverage=1.0 template_ok"
```

定稿：
```bash
python3 /skills/weekly-skill/scripts/finalize.py \
  --case /input/case.json --result-fields /app/work/result_fields.json \
  --deck /app/work/decks/deck_final.pptx --evidence /app/work/evidence_map.json \
  --verify /app/work/verify/verify_report.json --change-log /app/work/change_log.json \
  --previews /app/work/verify/slides --facts /app/work/facts.json --plan /app/work/plan.json \
  --profile /app/work/template_profile.json --export-check /app/work/export_check/export_check.json \
  --run-log /app/work/run_log.jsonl [--diff /app/work/diff_v2.json] \
  --out-dir /app/output
```
finalize 会把 result.json（含 case_id、contract 全部字段、status、checks、sources、uncertainty、change_records、export_check/template_profile/run_log/diff_files）与全部产物落盘到 /app/output，并打印缺失字段清单（含修复提示）——逐条处理后再跑一次。`output_contract` 兼容 dict/字段名列表/对象列表(name|field|key)/嵌套 fields|required|properties 等形状。

## 版本与 change_log 纪律

- deck 每次构建用新版本号 `deck_vN.pptx`，旧版保留在 /app/work/decks/，最终版复制为 `/app/output/deck_final.pptx`。
- change_log.json 每轮追加：version / what / why / diff（指到 plan 或 facts 的具体改动）；diff_decks 工具模式会自动追加一条 structure_diff 记录，rollback 会追加 rollback 记录。评审要看「改了什么、为什么、能不能回退」。

## 异常与兜底（简要版，细则见 scripts/schemas.md 第 6 节）

- 论文缺图/位图无法取数 → 嵌整页截图 + 逐字图注 + note；禁止画替代曲线。
- 模板缺失 → 内置默认主题（白底黑字 16:9），并在 build log 注明；verify_export 不传 --profile。
- 模板有但版式/占位符不匹配 → 按 profile.role_layout_map 选版式，或降级到最接近的版式并记警告。
- 字体缺失 → font-discovery 找可用字体写进 plan.font；有模板时优先继承主题；找不到 → 警告如实记录。
- 扫描版 PDF → OCR + 数字以截图为准 + uncertainty 说明。
- 页数超限 → build 拒绝；压缩方法/限制页、合并结果页；仍超限 → 交付可讲版本并在 result 中说明取舍。
- 渲染器缺失 → verify 记录 skipped，预览缺失写进 uncertainty，不谎报；有 PDF 就用 `--pdf` 回检。
- 任何脚本报错先读报错再修；同一策略失败两次换路径（见处置表），不空转。

## 完成标准（自查清单）

- [ ] /app/output/result.json 含 case_id + output_contract 全部字段 + status/checks/sources/uncertainty/change_records
- [ ] deck_final.pptx 可打开、页数 ≤ max_slides、每页有文字与讲稿、每页有 kind/role
- [ ] 模板完整性 ok：母版/版式/主题 sha256 与输入一致、仅用模板已有版式、字号层级/主题字体默认继承（或用 override 并记录）
- [ ] 每页数字逐字匹配原文（verify 通过）、图注逐字、图表为真实原图/数据重绘、图片未裁切（srcRect 为空）未拉伸未越界、显示框有显式 xfrm
- [ ] export_check 已跑：有渲染器/PDF → 页数一致、文本覆盖 ≥0.90、无越界；无渲染器 → skipped 已如实写进 uncertainty
- [ ] 修改有 diff_vN.json（未改页 unchanged、模板部件一致）；需要时可回退；change_log 记录每轮修改
- [ ] evidence_map.json 每页有 P页:L行 证据；unresolved 为空或已说明
- [ ] previews/ 有渲染 PDF 或逐页 PNG（渲染器缺失时已如实说明）
- [ ] run_log.jsonl 记录各阶段状态（ok/failed/skipped）
