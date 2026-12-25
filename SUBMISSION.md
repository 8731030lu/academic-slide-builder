# 学术 PPT 生成与编辑：Academic Slide Builder（v4 提交说明）

## 好任务

科研人员反复要把同一份研究材料「翻译」成幻灯片：组会、开题、答辩、评审。真正的难点不是复制段落，而是取舍与重排、在既定模板规范下成稿，以及交付后能被复核。现有 Agent 方案集中失败在四类问题上：把摘要整段塞进页面、关键数字凭印象取整或编造、放占位图或凭空生成曲线、改一页时破坏母版与整稿、模板字号层级/配色被覆盖、导出后版式塌陷（字体替换、图片被裁、文字被切）却无记录可查。

本作品要解决的真实问题：**把论文变成每一页一个主张、每一个数字和图注可逐字核对、在既定母版/版式/字号层级/页脚规范下成稿、导出后版式不塌且经过 PDF 回检、修改留痕可 diff 可回退的学术演示稿**，并把过程做成可复跑、可独立验证的流程。

## 好作品

Academic Slide Builder 是一个可被 Agent 调用的 Skill：LLM 负责内容取舍、页级主张与讲稿（模型强项），配套 Python 脚本负责模板画像、数字核对、模板合规构建、导出自检、页级 diff 与证据映射（模型弱项）。全部资源为文本文件，脚本兼容 Python 3.7+，主路径用 python-pptx，缺失时自动落到纯标准库 OOXML 实现（generate 与 adapt 全部动作均可用），不依赖网络安装。

### 流程（详见 SKILL.md：六阶段主路径 0–6 + 可选增强）

0. **读契约**：读 `/input/case.json`（case_id、output_contract、页数/受众/语言/模板约束）、`task.md` 与 `environment/resources.yaml`（平台资源调用方式），盘点材料与渲染器（office-renderer / pdf-render-tool / soffice）；
1. **提取原文与模板画像**：`extract_source.py` 输出逐页文本+行号、内嵌图、页面截图；`template_profile.py` 输出 `template_profile.json`——版式清单与占位符几何、主题字体配色、页脚/页码占位符、母版/版式/主题 sha256、role→layout 映射、起始稿页清单；
2. **提炼事实**：写 `facts.json`——每个上屏数字、图注逐字复制并标注 `P页:L行`，`tables[]` 存数据表单元格；
3. **页级编排**：`plan_skeleton.py`（可选）从 case+source 生成页序骨架，Agent 在骨架上填 claim/要点/讲稿/证据，形成 `plan.json`；数据密集页可用原生 `table`（引用 `facts.tables[].id` 或逐字 headers/rows）；`use=redraw` 用 `render_chart.py` 按真实数值出图；起始稿修改用 `edits`（9 种动作）；
4. **构建**：`build_deck.py` 按 `--profile` 选模板版式克隆建页（不动母版/版式/主题），或按 edits 局部修改起始稿（含 add_slide/move_slide/set_style）；有模板时**默认继承模板字号层级与主题字体**，某页在模板字号下估算溢出时**只对该页自动回退显式适配字号**（body ≥14pt、title ≥20pt，记入 build log）；原生表格两引擎可用；超 `max_slides` 直接拒绝（exit 3）；构建前后对母版/版式/主题做 sha256 断言（改动即 exit 4）；
5. **复核与真实预览**：`verify_deck.py` 机械核对「每页数字（含表格单元格）必须逐字出现在原文」、结构、图注、讲稿、溢出估计（按模板逐版式继承字号，优先采用 build 写入的显式适配字号），并输出 `quality` 内容质量告警（要点密度、讲稿时长、叙事角色、图表引用）；随后**强制用平台渲染工具产出真实预览**：`verify_export.py` 检查模板完整性、显式字体、图片纵横比/越界/裁切，`--pdf` 回检页数、逐页文本覆盖（alnum+CJK 字符多重集）与词框越界，`--png-dir` 直通平台逐页 PNG（`render.status=png_only`，张数≠页数告警），预览落到 `/app/output/previews/`；确实无渲染能力才 `render=skipped` 且写进 uncertainty；
6. **证据映射与定稿**：`evidence_map.py` 生成页级证据映射；`finalize.py` 解析 output_contract（dict / 字段名列表 / 对象列表 / 嵌套 fields|required|properties 四种形状），组装 result.json（case_id、contract 全字段、status、checks 汇总 content+template_export、sources、uncertainty、change_records、previews、export_check/template_profile/run_log/diff_files）与全部产物；`stage_log.py` 逐阶段追加 `run_log.jsonl`。

可选增强：`diff_decks.py`（页级 unchanged/modified/added/removed、词级增删、模板部件一致性、`--rollback`）；`pipeline.py` 把 build→verify→evidence→export→预览→finalize 串成一次调用；多版本修改时保留 `diff_vN.json` 与 change_log。

输入：case.json + 论文 PDF + 模板 pptx（或起始稿）；输出：deck_final.pptx（含逐页讲稿）、真实逐页 PNG/PDF 预览、evidence_map.json、verify_report.json、export_check.json、template_profile.json、run_log.jsonl、change_log.json、diff_*.json（若修改过）、result.json。

适用条件：综述/实验/理论论文、中英文均可；有模板或起始稿时保模板，无模板用内置默认主题。已知限制：本地无渲染器时只能做 XML 级与外部 PDF 回检，真实字体替换需在平台渲染器上复核（会如实写进 uncertainty）；扫描版 PDF 依赖平台 OCR 且数字以截图复核为准；矢量图无法取数时只能整页截图引用（详见 schemas.md 处置表）。

### v4 相对 v3 的改动（针对 v3 实测 73/100、outcome=partial 的复盘）

v3 分数 73（较 v2 +3.33、较 v1 +1），但结果仍为 partial，且无逐项评分日志可查。按评分维度逐项复盘后做工程化补强（不改变「模型做内容判断、脚本做机械核验」的分工）：

| 复盘缺口（v3） | v4 改动 | 本地实测证据（合成夹具，可复跑） |
|-|-|-|
| 运行时契约要求交付真实渲染 PDF/PNG 预览；v3 把导出回检列为「可选增强」，且没有「平台只给逐页 PNG」的落盘路径 | SKILL 阶段 0 读 `environment/resources.yaml`，阶段 5 改为**强制真实预览**：office-renderer → `verify_export --pdf`；pdf-render-tool → `verify_export --png-dir`（新增，`render.status=png_only` 不降级、张数≠页数告警、contact sheet）；`finalize`/`pipeline` 把预览落到 `output/previews/`；确实无渲染能力才允许 skipped + uncertainty | `--png-dir` 8 张 → `status=ok render=png_only`；7 张 → `status=partial` + `png previews count(7) != slides(8)`；WPS 真实导出 8 页 `cov_min=1.0 bbox_out=0`；pipeline 有 PDF 时复制 8 张预览 |
| 内容质量只靠自述；缺便携自测与可对照的实测证据（评分看重「使用增益/创新证据/可复用」） | `verify_deck` 新增 `quality`（要点密度 >4 条或中文 >25 字/英文 >15 词、讲稿 <12 词/>150 词/>150 秒、叙事角色缺失、figure_refs 未知/乱序、table+bullets 冲突；只告警不改 passed）；新增 `examples/`（夹具生成器+demo case/facts/plan+gold_standard+README）、`tests/test_skill.py`、`benchmark/`（朴素基线脚本 + 实测报告 report.md/json） | `test_skill.py` 七组全过（主路径/表格/adapt/PNG/质量/重绘）；基准实测（同一合成任务）：Skill vs 朴素基线 = 8 vs 3 页、模板部件保留 True vs False、notes 覆盖 1.0 vs 0.0、叙事角色 6/6 vs 1/6、单页最大要点 3 vs 16、证据引用 15 vs 0、契约字段 4/4 vs 0/4、`result.json` complete；基线与 Skill 必含数字均 10/10（如实记录） |
| 功能边界：无原生表格（数据密集页只能要点/截图）、redraw 无出图工具、adapt 不支持加页/移页/样式 | `build_deck` 两引擎支持原生可编辑表格 `a:tbl`（`table.ref`→`facts.tables[].id` 或逐字 `headers/rows`；单元格文字纳入逐字数字核对）；新增 `render_chart.py`（只读 `facts.tables[].cells` 真实数值画 bar/hbar/line/scatter，非数值/缺表 exit 2）；adapt 扩到 9 动作（+add_slide/move_slide/set_style，两引擎同语义）；新增 `pipeline.py` 串联 build→verify→evidence→export→finalize | 表格两引擎 verify `passed=True warnings=0`；WPS 渲染表格页可见、覆盖 1.0；adapt 两引擎均 8 页、页序 `[cover, Limitations(Revised), ..., Summary and Next Steps]` 且 set_style 的 bold/颜色 `1F4E79` 生效；`render_chart` 实测出图、非数值表 exit 2 |
| 标准库后备（python-pptx 不可用时的兜底）显示缺陷：标题/图注误带项目符号 `•`；长图注按拟合图宽而非栏宽预留高度，WPS 导出被页面底边裁掉（v3 合成 stdlib 8 页实测 `cov_min=0.63`） | `_mk_sp` 增 `bullet` 开关（标题/副标题/图注/表注无符号）；caption 按栏宽预留高度、以 `caption_box` 落位、字号上限 14pt；表格用 `a:tbl` 且标题/表注同步修正 | 同夹具 stdlib 8 页 WPS 导出 `cov_min` 0.63→1.0、`bbox_out=0`；渲染图确认标题/图注无 `•`、图注完整 |
| 预检压力测试新发现的静默丢内容缺陷：python-pptx 路径在无正文占位符版式（`blank` 的结论页、`section` 等）只写标题、要点被丢弃；标准库路径 `section` 角色同样丢要点；verify 此前只查「上屏数字是否逐字」，查不出「plan 要点没上屏」 | `build_deck`：无正文占位符时自动加正文文本框（保留层级符号与字号），无副标题占位符时加副标题文本框；标准库 `section/title` 不再丢弃 bullets；`verify_deck` 新增 `plan_coverage`：plan 每页 title/bullets/caption 必须出现在对应 deck 页文本，否则 CRITICAL；SKILL 增加「开发自查目录正式运行不要执行」预算护栏与 status 口径 | 基准逐页金标准修复前 7/8 → 修复后 8/8；cleanrun_v4 `numbers_checked` 26→30（结论页要点已上屏）且 `warnings=0`；新增 `tests/test_stress.py` 8 项全过（中文无模板 pptx+stdlib、4:3 模板、layout_map 失效回退、缺图告警+覆盖 critical、重复构建 diff 全 unchanged、超页 exit 3、模板篡改 critical、模板缺失回退） |
| 文档漂移（仍写「七阶段」）与生态资产缺失（无 LICENSE/CHANGELOG，示例/测试/基准不可复跑） | SKILL/SUBMISSION/schemas 统一为六阶段主路径 0–6；补 table/9 动作/quality/png_only/render_chart/pipeline 说明；根目录新增 `LICENSE.txt`（MIT）、`CHANGELOG.md`、`examples/`、`tests/`、`benchmark/`（全部为 ASCII/UTF-8 文本资源，无二进制） | 洁净室 v4 按 SKILL 命令 rc=0：`p4_build slides_out=8 template_ok=True`、`p5_verify_deck passed=True numbers_checked=30 unmatched=0 warnings=0`、`p5_verify_export template_ok=True images=2(bad=0 crop=0) pdf_pages=8 bbox_out=0 cov_min=1.0`、`p7_finalize status=complete previews=8`（含 Noto 缺字体提示使导出为 partial，属如实告警） |

### v3 相对 v2 的改动（针对 v2 实测 69.67/100、outcome=partial 的复盘）

v2 的工程增强未转化为分数（v1 72 → v2 69.67）。复盘三个可能原因并逐项修正：

| 复盘问题（v2） | v3 改动 | 本地可复核证据 |
|-|-|-|
| 无条件继承模板大字号（本模板正文 32pt/标题 44pt），官方案例长要点会真实溢出；标准库后备还把字号截到 28/36，两引擎不一致 | `build_deck.py` 继承字号后**逐页按占位符几何估算溢出**：放得下则继续继承（不写 sz），放不下才对该页写显式适配字号（body ≥14pt、title ≥20pt），记入 build log；标准库后备去掉 28/36 截断，改为主字号 + 既有 `_fit_bullets` + 标题适配 | 短要点稿：正文全部继承无显式 sz（`explicit sizes={1:[],2:[],3:[42],4:[11,38],...}` 仅边界标题轻微下调）；4 条长要点 → slide 3 `body 32→23pt; title 44→42pt`，`verify_deck` `warnings=0`（旧版会报 est_lines=19）；WPS 真实渲染该页文字完整在框内、`cov_min=1.0` |
| 阶段/文档膨胀（profile、skeleton、export、diff、stage_log 全必跑；SKILL 21KB）挤占 64 请求/900 秒预算，压缩内容打磨 | SKILL.md 精简重写（21.5KB→17.0KB，-21%），主路径固定为 0–6 六步；`plan_skeleton` / `verify_export` / `diff_decks` 标为可选增强，仅在剩余预算或已有真实 PDF 时启用；`stage_log` 保留为低成本建议 | 新 SKILL 主路径 6 步 12 条 bash 内可跑完；洁净室按文档命令全流程 rc=0、`status=complete`、8 页 previews、8 行 run_log |
| `verify_export` 无渲染器时 `render=skipped` 仍把 status 降为 `partial`，可能被评判视为未完成 | 汇总语义改为：critical → failed；warnings → partial；其余（含 `render=skipped`）→ ok；skipped 写入 `checks.render.status` 与 reason/note，由 uncertainty 如实说明 | `--no-render` 模板稿（无显式字体告警）→ `EXPORT_CHECK status=ok render=skipped`、`warnings=[]`；真实 PDF 回检路径仍 `render=ok`、页面 8、`cov_min=1.0`、`bbox_out=0` |
| 前一版刚修好的模板字号/导出清单仍是核心资产 | 保留：模板画像+哈希断言、逐版式字号估算、图片无裁切/显式 xfrm、PDF 文本回检、diff/rollback、contract 四形状 | 洁净室 v3：`p4_build slides_out=8 template_ok=True`、`p5_verify_deck passed=True unmatched=0 warnings=0`、`p5_verify_export template_ok=True images=2(bad=0 crop=0) pdf_pages=8 bbox_out=0 cov_min=1.0`；WPS 真实 PDF 回检同值 |

### v2 相对 v1 的改动（针对首版 72/100、outcome=partial 暴露的缺口）

| 缺口（v1） | v2 改动 | 本地可复核证据 |
|-|-|-|
| 模板约束未成文：字号层级被 28/18pt 覆盖、版式选择靠名字猜测 | `template_profile.py` 固化为机器可读画像；有模板默认继承 txStyles 字号层级与主题字体，`override_template` 显式才覆盖；不写 `a:latin` 走主题；`a:ea` 仍落地 | 模板构建 deck 的显式字体列表为 `[]`（全继承）；profile 给出 11 个版式的占位符与哈希 |
| 构建不阻止超页；不校验模板被改 | `--max-slides` 超页 exit 3；构建前后对 `ppt/slideMasters|slideLayouts|theme/*.xml` 做 sha256 断言，改动 exit 4；adapt/generate 均比对 | 13 页 plan → exit 3；篡改 master 的 deck → verify_export critical/exit 1 |
| 没有真实导出检查（只试 soffice，无则跳到"无检查"） | `verify_export.py`：模板完整性、字体集合、图片裁切/纵横比/越界、`--pdf` 外部导出件回检（页数、逐页文本覆盖、越界词框、near-edge）；无渲染器时 `render=skipped` 且 status=partial 诚实上报 | 模拟渲染 PDF → ok（8 页、覆盖 1.0）；页面裁切 PDF → 覆盖 0.939 警告；压扁图片 → critical；越界词框单测通过 |
| 未用真实 Office 渲染器回检，图片裁切/占位符图片等缺陷不可见 | 用本机 WPS Office 12.0（COM `KWPP.Application`）导出真实 PDF 做 `--pdf` 回检，并据此修了 4 个真实缺陷：① `pdftotext` 输出未指定 UTF-8 解码（Windows GBK 崩溃）；② 模板 `cap="all"` 渲染大写导致覆盖率误判（改为大小写不敏感）；③ python-pptx `insert_picture` 用 `a:srcRect` 裁掉上下 21% 且 `p:pic` 无自身 xfrm，WPS 不绘制——改为移除空占位符+等比适配加图；④ adapt `replace_picture` 原实现是"新增图"而非替换 | 3 份真实导出件（模板生成 8 页 / 标准库 adapt 7 页 / 中文 6 页）均 `cov_min=1.0`、`bbox_out=0`、页数一致、`images=2(bad=0 crop=0)`；WPS 渲染第 5 页图片可见且完整；注入 `srcRect` 裁切→critical，移出页面→critical |
| 修改无页级证据、无回滚 | `diff_decks.py`：页级状态、词级增删、未改页清单、模板部件一致性；`--rollback`；change_log 自动追加 `structure_diff`/`rollback` | adapt v1→v2：modified=[7,8]、unchanged=[1..6]、模板部件一致；rollback 后 diff 全 unchanged |
| 无 python-pptx 时 adapt 不支持 | 纯标准库 OOXML adapt：set_title/set_body/set_notes/set_caption/replace_picture/delete_slide | `--force-stdlib` adapt 产出与 python-pptx 同构 diff（modified=[7,8]、unchanged=[1..6]） |
| 手写 plan 易漏字段/超页 | `plan_skeleton.py`：页数预算（case max_slides / total_minutes×0.75）、章节检测、带来源的候选数字/图注、页序骨架 | 合成英文论文：budget=12、5 章节、7 页骨架、30 个候选数字、图注去重后 fig3@P6:L2 |
| contract 解析只认 dict，缺字段无提示 | `finalize.py` 四形状解析 + `missing_fields`/`missing_hints` + 登记 profile/export_check/run_log/diff | 6 种形状单测通过；缺字段 → status=partial、exit 1、打印修复提示；对象列表 → complete |
| 有模板时溢出估算仍按 plan 默认 18pt，漏报模板大字号溢出 | `verify_deck.py` 增 `--profile` 与逐版式字号继承：`font_estimate.source=template_master_txStyles`，每页按正文占位符在 layout/master 的 lvl1 字号估算（Section Header 20pt、Title and Content 32pt 等），命中写入 `overflow[].font_pt` | 合成模板稿 8 页 `warnings=0`（逐版式 20/32pt 估算通过）；注入 4 条长要点 → slide 3 `est_lines=19 font_pt=32` 告警（旧 18pt 估算不会报） |
| 无运行日志 | `stage_log.py` 追加 `run_log.jsonl`；build_log 增 `template_integrity`/`actual_slides`/`engine` | 端到端 finalize 产出 result.json 含 `checks.template_export` 与 run_log |

### 最小调用示例（示意，非正式案例结果）

输入 case.json（示意）：论文 paper.pdf（含 `achieves 94.2% accuracy`、`Fig. 3`）、模板 template.pptx、要求 12 页内评审汇报。调用序列：

```bash
python3 extract_source.py --pdf paper.pdf --out-dir work/source
python3 template_profile.py --template template.pptx --out work/template_profile.json
# Agent 写 facts.json（numbers: [{"text": "94.2%", "quote": "Our model achieves 94.2% accuracy ...", "source": "P5:L12"}]）
python3 plan_skeleton.py --case case.json --source work/source/source.json --out work/plan_skeleton.json
# Agent 在骨架上写 plan.json（12 页：cover/问题/方法/3 个结果页/限制/结论，每页 notes 与 evidence）
python3 build_deck.py --plan plan.json --out decks/deck_v1.pptx --template template.pptx \
  --facts facts.json --profile work/template_profile.json --version 1
python3 verify_deck.py --deck decks/deck_v1.pptx --plan plan.json --facts facts.json \
  --source work/source/source.json --out-dir verify --render
python3 verify_export.py --deck decks/deck_v1.pptx --profile work/template_profile.json \
  --out-dir export_check [--pdf office_export.pdf]
python3 evidence_map.py --plan plan.json --facts facts.json --source work/source/source.json --out-dir work
python3 stage_log.py --log work/run_log.jsonl --stage p7_finalize --status ok --detail "result.json written"
python3 finalize.py --case case.json --result-fields work/result_fields.json --deck decks/deck_v1.pptx \
  --evidence work/evidence_map.json --verify verify/verify_report.json --change-log work/change_log.json \
  --previews verify/slides --facts work/facts.json --plan plan.json \
  --profile work/template_profile.json --export-check export_check/export_check.json \
  --run-log work/run_log.jsonl --out-dir output
```

示意输出（output/）：`result.json`（status=complete，checks 含 content 与 template_export）、`deck_final.pptx`、`previews/slide-01.png …`、`evidence_map.json`、`verify_report.json`、`export_check.json`、`template_profile.json`、`run_log.jsonl`、`change_log.json`。

## 好效果

相对基础 Agent 的预期增益（由平台统一在 3 个固定案例上对照验证，本提交不含预置答案）：

- **质量**：数字/图注/表格单元格逐字来自原文且经机械核对（防编造与按印象取整）；图表只用原图或按 `facts.tables` 真实数值重绘（防占位/凭空曲线），数据密集页可用原生可编辑表格；每页一主张+讲稿+叙事角色（防大段塞页），`quality` 对要点密度/讲稿时长/角色覆盖给出可操作告警；有模板时字号层级/颜色/版式继承模板（防盖掉模板规范）。
- **效率**：骨架脚本产出页数预算与候选素材，单轮构建即含版式填充与溢出收缩，`pipeline.py` 把 build→verify→evidence→export→finalize 串成一次调用；复核阶段自动定位未匹配数字、质量告警与导出问题；改动最小化（adapt 只动指定占位符，diff 证明其余页未动）。
- **可靠**：模板哈希断言不改母版/版式/主题；导出回检覆盖模板完整性、字体、图片 `srcRect` 裁切/纵横比/越界与 PDF 文本回检；**强制调用平台渲染工具产出真实 PDF/PNG 预览并回检**（同时在 WPS Office 真实导出件上跑通，含标准库后备路径的标题/图注修复）；每轮修改留版本、页级 diff 与 change_log，可回退、可复核；无渲染器如实 skipped 并写 uncertainty。
- **增益可验证**：`examples/` + `tests/test_skill.py` + `benchmark/` 可在任意机器复跑；verify_report.json、export_check.json、diff_*.json 的逐项检查、evidence_map.json 的页级溯源与 benchmark 实测指标（含朴素基线对照，并如实标注基线同为数字满分的项与未渲染限制）均可由他人独立复核。

说明：正式 3 个案例、白板与对照结果由平台提供；本作品只提交 Skill 与文本资源，不含正式案例答案。本地验证全部基于合成夹具（演示用 PDF/模板/起始稿），不是正式案例结果。GitHub 公开链接另见 GITHUB_URL.txt。
