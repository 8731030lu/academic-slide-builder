# Academic Slide Builder

Agentic Science Playground 题目「学术 PPT 生成与编辑」(ppt-6ad93034) 的参赛作品：一个可被 Agent 调用的 Skill，把论文/研究材料做成**可编辑、可核验**的学术演示稿。

## 本仓库内容

- `SKILL.md` — Skill 本体（六阶段工作流：读契约 → 提取原文 → 提炼逐字事实 → 页级编排 → 确定性构建 → 机械复核与定稿）
- `SUBMISSION.md` — 提交说明（好任务 / 好作品 / 好效果，含最小调用示例）
- `scripts/` — 运行必需的脚本与数据模式：
  - `extract_source.py` — PDF 逐页文本/行号/内嵌图/页面截图（fitz→pypdf→pdftotext 三级降级）
  - `build_deck.py` — plan.json → 可编辑 .pptx（python-pptx 优先，纯标准库 OOXML 后备；模板克隆/起始稿局部编辑；防溢出字号回退）
  - `verify_deck.py` — 数字逐字核对（防编造/按印象取整）、图注核对、溢出估算、渲染与页数检查
  - `evidence_map.py` — 页级证据映射（P页:L行 定位）
  - `finalize.py` — 按 output_contract 组装 result.json 与全部产物
  - `schemas.md` — 全部 JSON 数据模式与异常处置表

## 核心方法

LLM 只做内容取舍、页级主张与讲稿；脚本承担所有机械工作。硬性规则：幻灯片数字/图注逐字取自论文原文、图表只嵌原图或按数据表重绘、每页一个主张、模板母版与版式不被破坏、每页可追溯到论文页码行号、多轮修改保留版本与原因、缺材料缺工具如实报告。

## 适用条件与限制

综述/实验/理论论文、中英文均可；有模板保模板，无模板用内置默认主题。已知限制：无 python-pptx 时 adapt 模式仅支持文本/备注编辑；扫描版 PDF 依赖平台 OCR 且数字以截图复核为准；矢量图无法取数时整页截图引用。详见 `SUBMISSION.md` 与 `scripts/schemas.md` 第 6 节。
