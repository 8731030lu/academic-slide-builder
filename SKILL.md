---
name: academic-slide-builder
description: 把论文/研究材料做成可编辑、可核验的学术演示稿（pptx + 逐页讲稿 + 页级证据映射 + 渲染检查 + 版本记录）。当任务要求生成或编辑学术 PPT/演示稿/组会汇报时使用：先精读原文提炼逐字事实，再按页级主张编排，用脚本构建并机械复核数字与渲染，产出可独立复核的结果。
---

# Academic Slide Builder

## 目标与承诺

把固定论文/研究材料做成**能讲、能改、能复核**的演示稿：每页一个主张、数字与图注逐字取自原文、图表真实（嵌原图或按数据表重绘，绝不凭空画）、模板与版式不被破坏、导出件经过渲染检查、每页内容可追溯到论文页码行号，多轮修改保留版本与原因。

本 Skill 的职责边界：只做演示稿的**内容取舍、页序规划、槽位填充、证据映射与导出校验**；不做文献综述、不改写论文事实、不开发 PPT 软件本身。

## 硬性规则（每条都影响评分，不得违反）

1. **逐字事实**：幻灯片上的任何数字、图注、表格值必须逐字复制自论文原文（空白归一化后一致）。禁止按印象取整、换算、四舍五入或补造。`verify_deck.py` 会机械核对，查出的未匹配数字必须修正。
2. **真实图表**：只能用论文原图（内嵌位图或页面截图）或按论文数据表真实重绘的图；禁止占位图、示意曲线、凭空数据。图注逐字。
3. **一页一主张**：每页 ≤1 条 claim、≤4 条要点、每条 ≤25 字（中文）或 ≤15 词（英文）。数字密集的页拆页。
4. **模板不可破坏**：只在克隆副本上新建/修改页面与占位符内容；**永远不改**母版、slideLayout 定义、主题。模板字体配色默认继承；仅当文本溢出或案例显式要求时才改字号，并记入 build log。
5. **每页必须可追溯**：每页填 `evidence`（`P页:L行`，行号来自 source.json）与 `numbers`/`figure_refs`；evidence_map 由脚本生成。
6. **每页必须写讲稿**（notes）：30–60 秒口语化讲解，先讲 claim、再展开、最后指图。不讲稿的页会被标为缺项。
7. **诚实汇报**：状态只能是 complete/partial/failed；缺材料、缺工具、缺渲染都要写进 uncertainty 与日志，**不得谎报**。产出任何文件都真实存在，不虚构。
8. **尽早落盘**：每完成一个阶段就把中间产物（facts.json、plan.json、deck、报告）复制到 /app/output，防止超时丢全部成果。

## 输入（运行环境）

- 任务输入：`/input/case.json` 与 `/input/task.md`（事实依据，先完整读取）。
- 材料（论文 PDF、模板 pptx、起始稿、数据表等）路径在 case.json 中给出；**实际读取文件**，不凭文件名猜内容。
- 输出目录：`/app/output`；工作目录：`/app/work`（先创建）。
- 本 Skill 资源目录：`/skills/weekly-skill/`，脚本在 `/skills/weekly-skill/scripts/`（先 `ls` 确认实际位置，与下文不一致时以实际为准）。

预算：64 次模型请求、900 秒、单次回复 ≤16384 tokens。下面每个阶段标注请求配额，务必留余量给修复迭代。脚本承担所有机械工作（提取、构建、核对、渲染），模型只做内容判断。

若运行时没有 shell/代码执行工具（罕见）：改用平台 office-renderer/browser-automation 等工具按其自带接口生成与渲染，但 facts.json/plan.json 的逐字事实、页级主张、证据映射、诚实状态等数据纪律不变；无法生成的产物如实报 failed，不编造。

## 阶段 0 — 读契约（≤2 请求）

1. 读 `/input/case.json` 与 `/input/task.md` 全文。记下：case_id、`output_contract`（result.json 必须包含其全部字段）、约束（受众、语言、时长、页数上限、模板/起始稿路径、材料路径）、输出要求。
2. 一条 shell 命令盘点工具与材料文件：
   ```bash
   ls -R /input; ls /skills/weekly-skill/scripts; python3 --version; which soffice libreoffice pdftotext pdftoppm fc-list 2>/dev/null; python3 -c "import pptx, fitz" 2>&1 | head -1
   ```
   记下哪些可用；缺失项对应 schemas.md「常见失败与处置」表。中文汇报额外跑 `fc-list :lang=zh family | head -20` 找可用中文字体，把真实存在的字体名写进 plan.font（east_asian），不确定就留空让系统回退。
3. `mkdir -p /app/work/source /app/work/decks /app/work/verify /app/output`

## 阶段 1 — 提取原文（1–2 请求）

```bash
cd /app/work && python3 /skills/weekly-skill/scripts/extract_source.py \
  --pdf <论文PDF绝对路径> --out-dir /app/work/source --label paper
```
产出 `/app/work/source/source.json`（逐页文本+行号、内嵌图片、页面渲染 PNG）。读完脚本打印的统计行即可；随后只按需读取全文切片，不要一次吞入超长文本。

若 PDF 是扫描版：先跑平台提供的 ocr-tool，把识别文本写入 source.json 的 pages（同构），并在 uncertainty 标注「OCR 文本，数字需回看原图核对」。OCR 数字与原文不一致时以页面截图为准并注明。

## 阶段 2 — 提炼事实 facts.json（2–4 请求）

按 `scripts/schemas.md` 第 2 节写 `/app/work/facts.json`。要点：

- 逐段读 source.json 文本（按页切片读，控制上下文），提取研究问题、方法、每个核心结果、限制、结论 → `main_line`。
- 每个打算上屏的数字写进 `numbers[]`：`text` 是**逐字**数字串（如 `94.2%`、`p < 0.001`、`1.2×10⁶` 按原文样式），`quote` 是含该数字的原文整句（逐字），`source` 写 `P页:L行`。
- 每个图表写进 `figures[]`：`caption_verbatim` 逐字；`image` 指到 source 的内嵌图或页面截图；位图/矢量无法取数一律 `use: embed`；只有 tables 里有真实数据且案例要求时才 `redraw`。
- 写完后自查：每个 numbers.quote 都要能在 source.json 文本里逐字找到（归一化空白后）。找不到就删或改。

写完后立即把 facts.json 复制到 /app/output。

## 阶段 3 — 页级编排 plan.json（2–3 请求）

按 schemas.md 第 3 节写 `/app/work/plan.json`。

- 页序 = 论文主线：cover(题名页) → 研究问题 → 方法(压缩到 1 页) → 每个核心结果一页 → 限制 → 结论/展望。图按论文编号顺序上页，不跳序颠倒。
- 每页填 `role`（决定版式）与 `kind`（叙事角色：cover/context/method/result/limit/takeaway）。
- 页数 ≤ case 约束的 max_slides；无约束时按「总时长分钟 ≈ 页数」估。
- 语言 = 论文语言或 case 指定语言；数字、符号、单位与论文一致（不换算）。
- 有模板：读模板版式名（python 一行脚本或解包 ppt/slideLayouts 看 name），填 `template.layout_map`；无模板：`template.path` 留空，用内置默认主题。
- 案例给的是「起始稿要改」：用 adapt 模式，`edits` 只写要改的页与动作，其余页原样保留。
- `allowed_extra_numbers` 只放由案例约束推导的元数据（如时长、页数），并在 plan 里注明来源。

## 阶段 4 — 构建（1–3 请求）

```bash
cd /app/work && python3 /skills/weekly-skill/scripts/build_deck.py \
  --plan plan.json --out decks/deck_v1.pptx --version 1 [--template <模板或起始稿路径>] [--facts facts.json]
```
- 脚本自动选 python-pptx，缺失时落到纯标准库 OOXML 后备（generate 全功能；adapt 后备仅文本/备注，图片替换需 python-pptx）。
- 读 build_log：版式选择、字号回退、告警逐条确认。模板槽位不足时按 schemas.md 处置表处理。
- 构建成功后马上复制 deck 到 /app/output（先保住成果）。

## 阶段 5 — 复核与迭代（≤10 请求，通常 2–4 足够）

```bash
cd /app/work && python3 /skills/weekly-skill/scripts/verify_deck.py \
  --deck decks/deck_vN.pptx --plan plan.json --facts facts.json \
  --source source/source.json --out-dir verify --render
```
读 verify_report.json 与打印摘要，按严重度处理：

1. **未匹配数字（critical）**：把该数字改回 source 中的逐字原文（或从 facts 里取正确值），更新 facts.json/plan.json，重建（版本 +1），把「改了什么、为什么」追加进 change_log.json。
2. **无讲稿/无文字页（critical）**：补 notes 或删除空页。
3. **溢出告警**：缩短要点或拆页；字号回退已由脚本做，确认即可。
4. **渲染失败**：按处置表走（换渲染器/如实记录 skipped）。渲染出的 PDF/PNG 保存为预览件。
5. 每次修改都走「改 plan/facts → 重建新版本 → 再 verify」循环；最多 3 轮，之后未解决项如实写进 uncertainty。
6. 用一次请求浏览 1–2 张关键页 PNG（如结果页、图页），肉眼确认无溢出、图未裁切；发现问题同循环处理。

## 阶段 6 — 证据映射与定稿（2–3 请求）

```bash
cd /app/work && python3 /skills/weekly-skill/scripts/evidence_map.py \
  --plan plan.json --facts facts.json [--source source/source.json] --out-dir /app/work
```
unresolved 项必须清零或写进 uncertainty（引用只许真实）。

按 case.json 的 `output_contract` 逐字段写 `/app/work/result_fields.json`（文件类填相对 /app/output 的路径；填不出留空并说明）。随后：

```bash
python3 /skills/weekly-skill/scripts/finalize.py \
  --case /input/case.json --result-fields /app/work/result_fields.json \
  --deck /app/work/decks/deck_final.pptx --evidence /app/work/evidence_map.json \
  --verify /app/work/verify/verify_report.json --change-log /app/work/change_log.json \
  --previews /app/work/verify/slides --facts /app/work/facts.json --plan /app/work/plan.json \
  --out-dir /app/output
```
finalize 会把 result.json（含 case_id、contract 全部字段、status、checks、sources、uncertainty、change_records）与全部产物落盘到 /app/output，并打印缺失字段清单——逐条处理后再跑一次。

## 版本与 change_log 纪律

- deck 每次构建用新版本号 `deck_vN.pptx`，旧版保留在 /app/work/decks/，最终版复制为 `/app/output/deck_final.pptx`。
- change_log.json 每轮追加：version / what / why / diff（指到 plan 或 facts 的具体改动）。评审要看「改了什么、为什么、能不能回退」。

## 异常与兜底（简要版，细则见 scripts/schemas.md 第 6 节）

- 论文缺图/位图无法取数 → 嵌整页截图 + 逐字图注 + note；禁止画替代曲线。
- 模板缺失 → 内置默认主题（白底黑字 16:9），并在 build log 注明。
- 字体缺失 → font-discovery 找可用字体写进 plan.font；找不到 → 警告如实记录。
- 扫描版 PDF → OCR + 数字以截图为准 + uncertainty 说明。
- 页数超限 → 压缩方法/限制页、合并结果页；仍超限 → 交付可讲版本并在 result 中说明取舍。
- 渲染器缺失 → verify 记录 skipped，预览缺失写进 uncertainty，不谎报。
- 任何脚本报错先读报错再修；同一策略失败两次换路径（见处置表），不空转。

## 完成标准（自查清单）

- [ ] /app/output/result.json 含 case_id + output_contract 全部字段 + status/checks/sources/uncertainty/change_records
- [ ] deck_final.pptx 可打开、页数与 plan 一致、每页有文字与讲稿、每页有 kind/role
- [ ] 每页数字逐字匹配原文（verify 通过）、图注逐字、图表为真实原图/数据重绘
- [ ] evidence_map.json 每页有 P页:L行 证据；unresolved 为空或已说明
- [ ] previews/ 有渲染 PDF 或逐页 PNG（渲染器缺失时已如实说明）
- [ ] change_log.json 记录每轮修改；versions 保留旧版本
