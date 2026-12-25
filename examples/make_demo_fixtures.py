#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""make_demo_fixtures.py — 生成 examples/ 自测所需的合成夹具（仅演示，不是正式案例）。

生成（写入 --out 目录，默认本文件所在目录）：
  demo_paper.pdf        6 页合成英文论文（含 94.2%、91.1%、89.7%、3.1、2.4、0.087、87.4%、512、128、1e-3 等数字与 Figure 3 图注）
  demo_template.pptx    13.333x7.5in、11 个版式、1 页样例页的模板
  figures/fig3_demo.png 合成示意曲线（演示用，明确标注 synthetic；真实任务禁止示意曲线）
  demo_case.json        与 demo_facts/demo_plan 匹配的 case 契约

依赖：matplotlib、python-pptx（仅本脚本需要；Skill 主路径脚本仅需 python-pptx 缺失时自动降级 stdlib）。
用法：python3 make_demo_fixtures.py [--out DIR]
"""
import argparse
import json
import os
import zipfile
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages

PAGES = [
    ("page 1", [
        "Deep Learning for Crystal Property Prediction",
        "A. Researcher, B. Scholar",
        "Abstract: We propose a graph neural network that achieves 94.2% accuracy on the benchmark, ",
        "outperforming prior work by 3.1 percentage points. The model reduces training time to 2.4 hours",
        "and generalizes to unseen compositions with a mean absolute error of 0.087 eV/atom.",
        "Keywords: GNN, materials, property prediction",
    ]),
    ("page 2", [
        "1. Introduction",
        "Predicting crystal properties is central to materials design. Existing models achieve at most",
        "91.1% accuracy. We formulate the task as node-level regression with 512 hidden units.",
        "1.1 Related work",
        "Recent work by Smith et al. reports 89.7% accuracy using a baseline CNN.",
    ]),
    ("page 3", [
        "2. Method",
        "We use 4 message-passing layers, a batch size of 128, and the Adam optimizer with a",
        "learning rate of 1e-3. Training converges in 2.4 hours on a single GPU.",
        "Table 2 lists the hyperparameters. Figure 2 shows the architecture.",
    ]),
    ("page 4", [
        "3. Results",
        "Our model achieves 94.2% accuracy on the test set (Table 3), outperforming the baseline",
        "by 3.1 percentage points. The mean absolute error is 0.087 eV/atom.",
        "Figure 3 shows the learning curves for 5 random seeds.",
        "Table 3. Accuracy comparison on the test set.",
    ]),
    ("page 5", [
        "4. Discussion",
        "Limitations: the benchmark lacks high-entropy alloys; calibration on out-of-distribution",
        "compositions degrades to 87.4% accuracy. Future work will include uncertainty quantification.",
    ]),
    ("page 6", [
        "Figure 3. Test accuracy versus training epochs for 5 random seeds. The shaded band",
        "marks one standard deviation across seeds; the dashed line marks 91.1% (prior best).",
    ]),
]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=str(Path(__file__).resolve().parent))
    args = ap.parse_args()
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)

    # 1) synthetic paper PDF
    pdf_path = out / "demo_paper.pdf"
    with PdfPages(pdf_path) as pdf:
        for label, lines in PAGES:
            fig = matplotlib.figure.Figure(figsize=(8.5, 11))
            fig.text(0.08, 0.95, label, fontsize=10, color="gray")
            for i, ln in enumerate(lines):
                fig.text(0.08, 0.88 - i * 0.045, ln, fontsize=9, wrap=True)
            pdf.savefig(fig)
            plt.close(fig)

    # 2) synthetic template pptx
    from pptx import Presentation
    from pptx.util import Inches
    tmpl = out / "demo_template.pptx"
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "Template Example"
    slide.placeholders[1].text_frame.text = "Sample content"
    prs.save(tmpl)
    # 让演示模板与 python-pptx 默认模板可区分（改 theme accent1 颜色），便于验证模板保留
    tmp_t = out / "_demo_template_tmp.pptx"
    with zipfile.ZipFile(tmpl) as zin, zipfile.ZipFile(tmp_t, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "ppt/theme/theme1.xml":
                data = data.decode("utf-8").replace(
                    '<a:accent1><a:srgbClr val="4F81BD"/>',
                    '<a:accent1><a:srgbClr val="1F4E79"/>').encode("utf-8")
            zout.writestr(item, data)
    os.replace(str(tmp_t), str(tmpl))

    # 3) demo figure (synthetic; 仅演示 image 嵌入与页面截图引用的写法)
    (out / "figures").mkdir(exist_ok=True)
    fig_path = out / "figures" / "fig3_demo.png"
    fig, ax = plt.subplots(figsize=(8, 4.5))
    epochs = list(range(1, 11))
    ax.plot(epochs, [91.0, 92.3, 93.1, 93.5, 93.8, 93.9, 94.0, 94.1, 94.2, 94.2], marker="o", label="demo")
    ax.axhline(91.1, linestyle="--", color="gray", label="prior best 91.1%")
    ax.set_xlabel("Epoch")
    ax.set_ylabel("Accuracy (%)")
    ax.set_title("Synthetic demo figure (not from the paper)")
    ax.legend()
    fig.tight_layout()
    fig.savefig(fig_path, dpi=160)
    plt.close(fig)

    # 4) demo case.json
    case = {
        "case_id": "demo-case-001",
        "task": "为 20 分钟评审汇报生成 12 页内演示稿",
        "materials": {"paper_pdf": "demo_paper.pdf", "template_pptx": "demo_template.pptx"},
        "constraints": {"audience": "评审", "language": "en", "total_minutes": 20, "max_slides": 12},
        "output_contract": {
            "deck_file": "deck_final.pptx",
            "preview_pages": ["previews/slide-01.png"],
            "summary": "一段话总结汇报主线",
            "page_count": 8,
        },
    }
    (out / "demo_case.json").write_text(json.dumps(case, ensure_ascii=False, indent=1), encoding="utf-8")
    print("OK demo fixtures -> %s (paper.pdf=%d bytes, template=%d bytes, fig=%d bytes)" % (
        out, pdf_path.stat().st_size, tmpl.stat().st_size, fig_path.stat().st_size))


if __name__ == "__main__":
    main()
