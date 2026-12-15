# 学术 PPT 生成与编辑：Academic Slide Builder（提交说明）

## 好任务

科研人员反复要把同一份研究材料「翻译」成幻灯片：组会、开题、答辩、评审。真正的难点不是复制段落，而是取舍与重排，以及交付后能被复核。现有 Agent 方案集中失败在四类问题上：把摘要整段塞进页面、关键数字凭印象取整或编造、放占位图或凭空生成曲线、改一页时破坏母版与整稿、导出后版式塌陷却无记录可查。

本作品要解决的真实问题：**把论文变成每一页一个主张、每一个数字和图注可逐字核对、导出渲染经过检查、修改留痕可回退的学术演示稿**，并把过程做成可复跑、可独立验证的流程。

## 好作品

Academic Slide Builder 是一个可被 Agent 调用的 Skill：LLM 负责内容取舍、页级主张与讲稿（模型强项），配套 Python 脚本负责数字核对、模板克隆、防溢出构建、渲染检查与证据映射（模型弱项）。全部资源为文本文件，脚本兼容 Python 3.7+，主路径用 python-pptx，缺失时自动落到纯标准库 OOXML 实现，不依赖网络安装。

关键流程（详见 SKILL.md，六阶段）：

1. **读契约**：读 `/input/case.json`（case_id、output_contract、页数/受众/语言约束）与材料，盘点可用工具；
2. **提取原文**：`extract_source.py` 输出逐页文本+行号、内嵌图、页面截图；
3. **提炼事实**：写 `facts.json`——每个上屏数字、图注逐字复制并标注 `P页:L行`；
4. **页级编排**：写 `plan.json`——每页 role/kind（叙事角色）、claim、≤4 条要点、图引用、讲稿、证据；
5. **构建**：`build_deck.py` 从模板克隆建页（不动母版/版式），或按 edits 局部修改起始稿；文本溢出自动收缩字号并记日志；
6. **复核定稿**：`verify_deck.py` 机械核对「每页数字必须逐字出现在原文」、结构、溢出估算、soffice 渲染与页数一致；`evidence_map.py` 生成页级证据映射；`finalize.py` 按 output_contract 组装 result.json 与全部产物。

输入：case.json + 论文 PDF + 模板 pptx（或起始稿）；输出：deck_final.pptx（含逐页讲稿）、逐页 PNG/PDF 预览、evidence_map.json、verify_report.json、change_log.json、result.json。

适用条件：综述/实验/理论论文、中英文均可；有模板或起始稿时保模板，无模板用内置默认主题。已知限制：adapt 模式的后备路径（无 python-pptx）只支持文本/备注编辑；扫描版 PDF 依赖平台 OCR 且数字以截图复核为准；矢量图无法取数时只能整页截图引用（详见 schemas.md 处置表）。

### 最小调用示例（示意，非正式案例结果）

输入 case.json（示意）：论文 paper.pdf（含 `achieves 94.2% accuracy`、`Fig. 3`）、模板 template.pptx、要求 12 页内评审汇报。调用序列：

```bash
python3 extract_source.py --pdf paper.pdf --out-dir work/source
# Agent 据 source.json 写 facts.json（numbers: [{"text": "94.2%", "quote": "Our model achieves 94.2% accuracy ...", "source": "P5:L12"}]）
# Agent 写 plan.json（12 页：cover/问题/方法/3 个结果页/限制/结论，每页 notes 与 evidence）
python3 build_deck.py --plan plan.json --out decks/deck_v1.pptx --template template.pptx --version 1
python3 verify_deck.py --deck decks/deck_v1.pptx --plan plan.json --facts facts.json --source work/source/source.json --out-dir verify --render
python3 evidence_map.py --plan plan.json --facts facts.json --source work/source/source.json --out-dir work
python3 finalize.py --case case.json --result-fields work/result_fields.json --deck decks/deck_v1.pptx \
  --evidence work/evidence_map.json --verify verify/verify_report.json --change-log work/change_log.json \
  --previews verify/slides --facts work/facts.json --plan plan.json --out-dir output
```

示意输出（output/）：`result.json`（status=complete，checks 全过）、`deck_final.pptx`、`previews/slide-01.png …`、`evidence_map.json`、`verify_report.json`、`change_log.json`。

## 好效果

相对基础 Agent 的预期增益（由平台统一在 3 个固定案例上对照验证，本提交不含预置答案）：

- **质量**：数字/图注逐字来自原文且经机械核对（防编造与按印象取整）；图表只用原图或数据表重绘（防占位/凭空曲线）；每页一主张+讲稿+叙事角色（防大段塞页）。
- **效率**：单轮构建即含版式填充与溢出收缩，复核阶段自动定位未匹配数字，预期减少返工页数与重排轮次；改动最小化（adapt 只动指定占位符）。
- **可靠**：模板克隆不改母版；渲染后核对 PDF 页数并出逐页 PNG；每轮修改留版本与 change_log，可回退、可复核。
- **增益可验证**：verify_report.json 的逐项检查与 evidence_map.json 的页级溯源均可由他人独立复跑，构成公平对照的依据。

说明：正式 3 个案例、白板与对照结果由平台提供；本作品只提交 Skill 与文本资源，不含正式案例答案。GitHub 公开链接另见 GITHUB_URL.txt（若有）。
