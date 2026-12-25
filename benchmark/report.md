# Benchmark report — 朴素单次基线 vs Academic Slide Builder（合成演示任务）

- 生成时间（UTC）：2026-12-25T06:03:26Z
- 输入：examples/ 合成演示任务（demo-case-001，明确为 synthetic，不是正式案例）
- 基线：baseline_naive.py：python-pptx 默认模板、3 页事实平铺、无 notes/证据/校验/契约
- Skill：examples/demo_plan.json + pipeline.py（build→verify_deck→evidence_map→verify_export --no-render→finalize）
- 环境：Python 3.12.14，Windows-11-10.0.26300-SP0
- 复跑：`python3 benchmark/run_benchmark.py`（不联网；实测值会写入本文件与 report.json）

## 实测指标（本次运行）

| 指标 | 朴素基线 | 本 Skill | 说明 |
| --- | --- | --- | --- |
| 页数 | 3 | 8 | 目标 8 页 |
| 模板母版/版式/主题部件保留 | False | True | 比对 demo_template 的 sha256 |
| 金标准必含数字命中 | 10/10 | 10/10 | 在 deck 全文（含表格）子串匹配 |
| 禁用数字出现 | 0 | 0 | 金标准 forbidden_numbers |
| 逐页讲稿覆盖率 | 0.0 | 1.0 | 有非空 notes 的页 / 总页数 |
| 单页最大要点数 | 16 | 3 | Skill 取 plan；基线取事实页段落数 |
| 叙事角色覆盖 | 1/6 | 6/6 | cover/context/method/result/limit/takeaway |
| 页级金标准逐页通过（kind/标题/数字/讲稿/证据） | 0/8 | 8/8 | gold_standard.page_gold |
| verify_deck 通过 / 告警 | —（未运行） | True / 0 | 机械核对数字逐字、结构、溢出、质量告警 |
| 页级证据引用条数 / unresolved | 0 / — | 15 / 0 | evidence_map.json |
| verify_export 状态（template_ok） | ok（None） | ok（True） | export_check.json |
| 契约字段填写数 | 0/4 | 4/4 | result.json 中非空字段 |
| result.json 状态 | —（无） | complete | finalize 产物 |
| 端到端耗时（秒） | 0.41（仅生成 deck） | 3.93（提取/画像/管线/定稿） | 本机实测 |

### 逐页金标准结果（Skill 侧，共 8 页）

| 页 | kind | 标题 | 必含数字 | 讲稿 | 证据 | 通过 |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | cover | ✓ | ✓ | ✓ | ✓ | ✓ |
| 2 | context | ✓ | ✓ | ✓ | ✓ | ✓ |
| 3 | method | ✓ | ✓ | ✓ | ✓ | ✓ |
| 4 | result | ✓ | ✓ | ✓ | ✓ | ✓ |
| 5 | result | ✓ | ✓ | ✓ | ✓ | ✓ |
| 6 | result | ✓ | ✓ | ✓ | ✓ | ✓ |
| 7 | limit | ✓ | ✓ | ✓ | ✓ | ✓ |
| 8 | takeaway | ✓ | ✓ | ✓ | ✓ | ✓ |

## 能说明什么 / 不能说明什么

- 能说明：在相同合成夹具上，Skill 管线可复现地交付保留模板、逐页讲稿、逐字数字、页级证据、导出回检与契约字段；朴素基线在这些机械维度上缺失（除数字子串外）。
- 不能说明：这些数字不是平台 3 个隐藏案例的评分或平台白板/基础 Agent 对照；`export_check` 在基准环境为 `render=skipped`，真实渲染回检需平台渲染器（见 SKILL.md 阶段 5 强制预览流程）。
- 基线数字命中与 Skill 同为满分是如实结果（基线直接铺 facts 数字）；差异体现在模板、结构、讲稿、证据、校验与契约。
