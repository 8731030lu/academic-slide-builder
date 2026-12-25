# examples — 可复跑的最小示例（合成数据，明确标注 synthetic）

这里的论文、模板与图都是**合成演示数据**，用于自测与对照基准，不是任何正式案例。真实任务请按 `../SKILL.md` 用真实论文/模板。

## 文件

| 文件 | 说明 |
| --- | --- |
| `make_demo_fixtures.py` | 生成 `demo_paper.pdf`（6 页英文合成论文）、`demo_template.pptx`（13.333×7.5in、11 版式、1 页样例）、`figures/fig3_demo.png`（明确写 synthetic 的演示图，真实任务禁止示意曲线）、`demo_case.json` |
| `demo_case.json` | 契约：case_id=demo-case-001，max_slides=12，output_contract 4 字段 |
| `demo_facts.json` | 逐字事实：10 个数字（含 quote / P页:L行）、1 个图、1 个数据表 `tab2` |
| `demo_plan.json` | 8 页（cover/context/method/result×3/limit/takeaway），每页有讲稿、numbers、evidence |
| `gold_standard.json` | 本示例的金标准断言（页数、叙事角色、必含数字、禁用数字、要点/讲稿上限、表格/动作/重绘要求）+ `page_gold` 逐页金标准（每页 kind/标题关键词/必含数字/讲稿/证据） |

## 快速跑通（约 10–20 秒；不联网）

在 `examples/` 目录下执行：

```bash
cd examples
python3 make_demo_fixtures.py                 # 生成 demo_paper.pdf / demo_template.pptx / figures/fig3_demo.png
python3 ../scripts/extract_source.py --pdf demo_paper.pdf --out-dir work/source --label paper
python3 ../scripts/template_profile.py --template demo_template.pptx --out work/template_profile.json
python3 ../scripts/pipeline.py --case demo_case.json --plan demo_plan.json --facts demo_facts.json \
  --work work --out output --profile work/template_profile.json --no-render
```

`pipeline.py` 依次跑 build → verify_deck → evidence_map → verify_export，并把 `deck_final.pptx`、报告与 `output/previews/`（本机无渲染器时为空）复制到 `output/`。预期：`pipeline_results.json` 中 `ok=true`；`verify_report.json` 中 `passed=true, warnings=0`；`export_check.json` 中 `status=ok, render.status=skipped`（无渲染器时，必须在 uncertainty 说明未做渲染回检）。

### 有真实渲染器时（推荐）

- 平台 `office-renderer` 得到 PDF：给 `pipeline.py` 加 `--pdf rendered.pdf`，或
  `python3 ../scripts/verify_export.py --deck work/decks/deck_v1.pptx --profile work/template_profile.json --out-dir work/export_check --pdf rendered.pdf`；
- 平台 `pdf-render-tool` 只得到逐页 PNG：给 `pipeline.py` 加 `--png-dir <目录>`（`render.status=png_only`，预览复制到 `output/previews/`）；
- WPS/LibreOffice 命令行（如本机有）：先转 PDF 再同上。

## 自测与基准

```bash
python3 ../tests/test_skill.py          # 便携自测（临时目录内重跑全部功能，含表格/adapt 9 动作/重绘端到端/png-dir）
python3 ../tests/test_stress.py         # 压力测试（中文无模板/4:3 模板/版式名失效/缺图/重复构建/超页/模板篡改/模板缺失）
python3 ../benchmark/run_benchmark.py    # 生成 benchmark/report.json / report.md（含逐页金标准，记录本次实测）
```

所有示例数字与图只用于演示 Skill 的机械检查；正式案例结果由平台在固定案例上评测。
