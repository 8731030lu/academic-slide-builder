#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""test_skill.py — 便携自测：在临时目录复制 examples 与 scripts，逐项验证主路径与 v4 新功能。

用法：python3 tests/test_skill.py   （退出码 0 全部通过，1 失败并打印断言）
依赖：matplotlib、python-pptx、Pillow（仅测试/演示需要；主路径脚本无第三方依赖也能降级）。
"""
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
SCRIPTS = ROOT / "scripts"
EXAMPLES = ROOT / "examples"


def run(cmd, cwd=None, allow_fail=False):
    r = subprocess.run(cmd, cwd=str(cwd) if cwd else None, capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    if r.returncode != 0 and not allow_fail:
        print("CMD FAILED rc=%d: %s" % (r.returncode, " ".join(str(c) for c in cmd)))
        print((r.stdout or "")[-1500:])
        print((r.stderr or "")[-1500:])
    return r


def load(p):
    return json.loads(Path(p).read_text(encoding="utf-8-sig"))


def check_syntax():
    for p in sorted(SCRIPTS.glob("*.py")) + [EXAMPLES / "make_demo_fixtures.py"]:
        compile(p.read_text(encoding="utf-8"), str(p), "exec")
    assert (ROOT / "SKILL.md").exists() and (ROOT / "GITHUB_URL.txt").exists()
    assert (ROOT / "SKILL.md").read_text(encoding="utf-8").count("阶段 0") >= 1
    print("ok syntax + skill docs")


def main():
    check_syntax()
    tmp = Path(tempfile.mkdtemp(prefix="slide_skill_test_"))
    try:
        ex = tmp / "examples"
        ex.mkdir()
        for name in ("demo_case.json", "demo_facts.json", "demo_plan.json", "gold_standard.json",
                     "make_demo_fixtures.py", "README.md"):
            shutil.copy2(EXAMPLES / name, ex / name)
        r = run([sys.executable, "make_demo_fixtures.py", "--out", str(ex)], cwd=ex)
        assert r.returncode == 0 and (ex / "demo_paper.pdf").exists() and (ex / "demo_template.pptx").exists()
        print("ok demo fixtures")

        # 1) 主路径管线
        r = run([sys.executable, str(SCRIPTS / "extract_source.py"), "--pdf", "demo_paper.pdf",
                 "--out-dir", "work/source", "--label", "paper"], cwd=ex)
        assert r.returncode == 0
        r = run([sys.executable, str(SCRIPTS / "template_profile.py"), "--template", "demo_template.pptx",
                 "--out", "work/template_profile.json"], cwd=ex)
        assert r.returncode == 0
        r = run([sys.executable, str(SCRIPTS / "pipeline.py"), "--case", "demo_case.json",
                 "--plan", "demo_plan.json", "--facts", "demo_facts.json", "--work", "work",
                 "--out", "output", "--profile", "work/template_profile.json", "--no-render"], cwd=ex)
        assert r.returncode == 0, r.stdout[-500:]
        rep = load(ex / "output/verify_report.json")
        exp = load(ex / "output/export_check.json")
        assert rep["passed"] and not rep["warnings"], rep["warnings"]
        assert exp["status"] == "ok" and exp["checks"]["render"]["status"] == "skipped"
        assert (ex / "output/deck_final.pptx").exists()
        gold = load(ex / "gold_standard.json")
        assert rep["slide_count"] == gold["expected_slide_count"]
        assert not set(gold["required_kinds"]) - set(rep["quality"]["kinds_present"])
        print("ok pipeline (verify warnings=0, export skipped/ok)")

        # 2) table（ref facts.tables）+ python-pptx 与 stdlib 两引擎
        plan = load(ex / "demo_plan.json")
        for s in plan["slides"]:
            if s.get("kind") == "method":
                s["bullets"] = []
                s["table"] = {"ref": "tab2", "caption": "Table 2. Hyperparameters of the GNN."}
        (ex / "plan_table.json").write_text(json.dumps(plan, ensure_ascii=False, indent=1), encoding="utf-8")
        from pptx import Presentation
        for suffix, extra in (("pptx", []), ("stdlib", ["--force-stdlib"])):
            out = ex / "work/decks" / ("deck_table_%s.pptx" % suffix)
            r = run([sys.executable, str(SCRIPTS / "build_deck.py"), "--plan", "plan_table.json",
                     "--out", str(out), "--facts", "demo_facts.json",
                     "--profile", "work/template_profile.json", "--version", "1"] + extra, cwd=ex)
            assert r.returncode == 0
            prs = Presentation(str(out))
            cells = [sh.table.cell(4, 1).text for sl in prs.slides for sh in sl.shapes
                     if getattr(sh, "has_table", False)]
            assert cells == ["1e-3"], (suffix, cells)
            r = run([sys.executable, str(SCRIPTS / "verify_deck.py"), "--deck", str(out),
                     "--plan", "plan_table.json", "--facts", "demo_facts.json",
                     "--source", "work/source/source.json", "--out-dir", "work/verify_table_" + suffix,
                     "--profile", "work/template_profile.json"], cwd=ex)
            assert r.returncode == 0
            vr = load(ex / ("work/verify_table_%s/verify_report.json" % suffix))
            assert vr["passed"] and not vr["warnings"], vr["warnings"]
        print("ok table (pptx + stdlib, numbers verbatim, warnings=0)")

        # 3) adapt 9 动作（新增 add_slide / move_slide / set_style）
        shutil.copy2(ex / "output/deck_final.pptx", ex / "start_deck.pptx")
        adapt = {
            "mode": "adapt", "deck_meta": {"max_slides": 12},
            "allowed_extra_numbers": ["12", "20", "2026"],
            "template": {"path": (ex / "start_deck.pptx").as_posix()},
            "font": {"latin": "Arial", "size_body": 18, "size_title": 28},
            "edits": [
                {"slide": 3, "actions": [{"type": "set_style", "target": "title", "bold": True, "color": "1F4E79"}]},
                {"slide": 7, "actions": [
                    {"type": "set_title", "text": "Limitations (Revised)"},
                    {"type": "set_body", "paragraphs": [
                        {"level": 0, "text": "Benchmark lacks high-entropy alloys"},
                        {"level": 0, "text": "Out-of-distribution calibration degrades to 87.4% accuracy"}]},
                    {"type": "set_notes", "text": "Revised: two limitations plus the next step, as requested by the reviewer."}]},
                {"slide": 8, "actions": [{"type": "delete_slide"}]},
                {"actions": [{"type": "add_slide", "role": "content", "title": "Summary and Next Steps",
                              "bullets": ["Out-of-distribution calibration degrades to 87.4% accuracy",
                                          "Next: uncertainty quantification"],
                              "notes": "Summary slide: the two main limitations and the planned next step for the audience."}]},
                {"actions": [{"type": "move_slide", "slide": 7, "to": 2}]},
            ],
        }
        (ex / "plan_adapt.json").write_text(json.dumps(adapt, ensure_ascii=False, indent=1), encoding="utf-8")
        for suffix, extra in (("pptx", []), ("stdlib", ["--force-stdlib"])):
            out = ex / "work/decks" / ("deck_adapt_%s.pptx" % suffix)
            r = run([sys.executable, str(SCRIPTS / "build_deck.py"), "--plan", "plan_adapt.json",
                     "--out", str(out), "--version", "1"] + extra, cwd=ex)
            assert r.returncode == 0
            prs = Presentation(str(out))
            assert len(prs.slides) == 8
            titles = []
            for sl in prs.slides:
                t = ""
                for sh in sl.shapes:
                    if sh.has_text_frame and sh.text_frame.text.strip():
                        t = sh.text_frame.text.strip().split("\n")[0]
                        break
                titles.append(t)
            assert titles[1].startswith("Limitations (Revised)") and titles[-1].startswith("Summary and Next Steps")
            bold, color = False, False
            idx = next(i for i, t in enumerate(titles) if t.startswith("Method"))
            for sh in prs.slides[idx].shapes:
                if sh.has_text_frame:
                    for p in sh.text_frame.paragraphs:
                        for rr in p.runs:
                            if rr.font.bold:
                                bold = True
                            try:
                                if rr.font.color is not None and rr.font.color.rgb is not None \
                                        and str(rr.font.color.rgb).upper() == "1F4E79":
                                    color = True
                            except Exception:  # noqa: BLE001
                                pass
            assert bold and color, suffix
        print("ok adapt add_slide/move_slide/set_style (pptx + stdlib)")

        # 4) verify_export --png-dir（无 PDF 时 png_only，不降级；张数不符 → partial 警告）
        from PIL import Image
        pngs = ex / "pngs8"
        pngs.mkdir()
        for i in range(8):
            Image.new("RGB", (200, 112), (245, 245, 250)).save(pngs / ("p%d.png" % (i + 1)))
        r = run([sys.executable, str(SCRIPTS / "verify_export.py"),
                 "--deck", "output/deck_final.pptx", "--profile", "work/template_profile.json",
                 "--out-dir", "work/export_png", "--png-dir", "pngs8", "--no-render"], cwd=ex)
        assert r.returncode == 0
        ep = load(ex / "work/export_png/export_check.json")
        assert ep["status"] == "ok" and ep["checks"]["render"]["status"] == "png_only"
        pngs7 = ex / "pngs7"
        pngs7.mkdir()
        for i in range(1, 8):
            shutil.copy2(pngs / ("p%d.png" % i), pngs7 / ("p%d.png" % i))
        r = run([sys.executable, str(SCRIPTS / "verify_export.py"),
                 "--deck", "output/deck_final.pptx", "--profile", "work/template_profile.json",
                 "--out-dir", "work/export_png7", "--png-dir", "pngs7", "--no-render"], cwd=ex)
        ep7 = load(ex / "work/export_png7/export_check.json")
        assert ep7["status"] == "partial" and any("png previews count" in w for w in ep7["warnings"])
        print("ok verify_export --png-dir")

        # 5) 内容质量告警（只告警不改 passed）
        qplan = load(ex / "demo_plan.json")
        for i, s in enumerate(qplan["slides"]):
            if s.get("kind") == "context":
                s["bullets"] = [{"level": 0, "text": " ".join(["word"] * 16)}] + \
                               [{"level": 0, "text": "extra bullet %d" % k} for k in range(4)]
            if i == 0:
                s["notes"] = "Too short."
        (ex / "plan_quality.json").write_text(json.dumps(qplan, ensure_ascii=False, indent=1), encoding="utf-8")
        r = run([sys.executable, str(SCRIPTS / "build_deck.py"), "--plan", "plan_quality.json",
                 "--out", "work/decks/deck_quality.pptx", "--facts", "demo_facts.json",
                 "--profile", "work/template_profile.json", "--version", "1"], cwd=ex)
        assert r.returncode == 0
        r = run([sys.executable, str(SCRIPTS / "verify_deck.py"), "--deck", "work/decks/deck_quality.pptx",
                 "--plan", "plan_quality.json", "--facts", "demo_facts.json",
                 "--source", "work/source/source.json", "--out-dir", "work/verify_quality",
                 "--profile", "work/template_profile.json"], cwd=ex)
        vr = load(ex / "work/verify_quality/verify_report.json")
        assert vr["passed"] is True and vr["quality"]["bullets_over"] and vr["quality"]["notes_short"]
        assert any("bullet density" in w for w in vr["warnings"])
        print("ok quality warnings")

        # 6) render_chart（facts.tables 真实数值）
        chart = ex / "figures" / "fig_tab_acc.png"
        r = run([sys.executable, str(SCRIPTS / "render_chart.py"), "--facts", "demo_facts.json",
                 "--table", "tab_acc", "--out", str(chart), "--type", "bar", "--x", "0", "--y", "1",
                 "--title", "Accuracy comparison"], cwd=ex)
        assert r.returncode == 0 and chart.exists() and chart.stat().st_size > 1000
        # 非数值表（tab2 含 Adam）→ exit 2，不编造数值
        r = run([sys.executable, str(SCRIPTS / "render_chart.py"), "--facts", "demo_facts.json",
                 "--table", "tab2", "--out", str(ex / "figures" / "bad.png")], cwd=ex, allow_fail=True)
        assert r.returncode == 2
        r = run([sys.executable, str(SCRIPTS / "render_chart.py"), "--facts", "demo_facts.json",
                 "--table", "nope", "--out", str(ex / "figures" / "bad2.png")], cwd=ex, allow_fail=True)
        assert r.returncode == 2
        print("ok render_chart")

        # 7) redraw 端到端：render_chart → plan.figure → build → verify_deck（captions/numbers verbatim）
        rp = load(ex / "demo_plan.json")
        for s in rp["slides"]:
            if s.get("role") == "picture":
                s["title"] = "Table 3. Accuracy comparison on the test set."
                s["claim"] = "Ours 94.2% exceeds prior best 91.1% and CNN baseline 89.7%."
                s.pop("figure_refs", None)
                s["figure"] = {"file": "figures/fig_tab_acc.png", "ref": "tab_acc",
                               "note": "redrawn from facts.tables tab_acc"}
                s["caption"] = "Table 3. Accuracy comparison on the test set."
                s["numbers"] = ["94.2%", "91.1%", "89.7%"]
                s["evidence"] = ["P4:L2", "P4:L6"]
                s["notes"] = ("The chart redraws Table 3 directly from the paper's reported accuracies: "
                              "94.2% for our model, 91.1% for the prior best, and 89.7% for the CNN baseline.")
        (ex / "plan_redraw.json").write_text(json.dumps(rp, ensure_ascii=False, indent=1), encoding="utf-8")
        out_redraw = ex / "work/decks/deck_redraw.pptx"
        r = run([sys.executable, str(SCRIPTS / "build_deck.py"), "--plan", "plan_redraw.json",
                 "--out", str(out_redraw), "--facts", "demo_facts.json",
                 "--profile", "work/template_profile.json", "--version", "1"], cwd=ex)
        assert r.returncode == 0
        prs = Presentation(str(out_redraw))
        redraw_slides = [sl for sl in prs.slides
                         if any(sh.has_text_frame and "Table 3" in sh.text_frame.text for sh in sl.shapes)]
        assert len(redraw_slides) == 1, len(redraw_slides)
        pics = [sh for sh in redraw_slides[0].shapes if sh.shape_type == 13]  # PICTURE
        assert len(pics) == 1, len(pics)
        r = run([sys.executable, str(SCRIPTS / "verify_deck.py"), "--deck", str(out_redraw),
                 "--plan", "plan_redraw.json", "--facts", "demo_facts.json",
                 "--source", "work/source/source.json", "--out-dir", "work/verify_redraw",
                 "--profile", "work/template_profile.json"], cwd=ex)
        assert r.returncode == 0
        rv = load(ex / "work/verify_redraw/verify_report.json")
        assert rv["passed"] and not rv["warnings"], rv["warnings"]
        print("ok redraw end-to-end (table -> chart -> slide -> verify warnings=0)")
        print("ALL TESTS PASSED")
        return 0
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    sys.exit(main())
