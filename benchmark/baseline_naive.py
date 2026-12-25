#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""baseline_naive.py — 对照基线：不使用 Skill 脚本，直接用 python-pptx 默认模板把 facts 一次性铺成 3 页。

定义（与 run_benchmark.py 的说明一致）：
  1) 默认 python-pptx 模板（忽略任务模板）；2) 标题页 + 把 facts.main_line 与 facts.numbers 全铺在一页；
  3) 有图则用默认版式按原始尺寸插图；4) 无逐页讲稿、无 evidence 映射、无校验/导出回检、无 result.json。
用法：python3 baseline_naive.py demo_facts.json out.pptx
"""
import json
import sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches


def main():
    facts = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8-sig"))
    out = Path(sys.argv[2])
    out.parent.mkdir(parents=True, exist_ok=True)
    prs = Presentation()

    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text = facts.get("paper_title", "")
    s.placeholders[1].text = "%s | %s" % (facts.get("authors", ""), facts.get("venue_year", ""))

    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = "Key Facts"
    tf = s.placeholders[1].text_frame
    tf.clear()
    items = [str(x) for x in (facts.get("main_line") or [])]
    items += [str(n.get("text", "")) for n in (facts.get("numbers") or [])]
    for i, it in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = it
        p.level = 0

    figs = facts.get("figures") or []
    if figs:
        fig = Path(figs[0].get("image", ""))
        if fig.exists():
            s = prs.slides.add_slide(prs.slide_layouts[5])
            s.shapes.title.text = figs[0].get("paper_label", "Figure")
            s.shapes.add_picture(str(fig), Inches(1), Inches(1.4))
    prs.save(str(out))
    print("OK naive %s slides=%d" % (out, len(prs.slides)))


if __name__ == "__main__":
    main()
