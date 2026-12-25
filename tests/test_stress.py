#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""test_stress.py — 隐藏案例风险压力测试（便携，临时目录内运行，合成数据）。

覆盖：中文无模板（python-pptx + stdlib）、4:3 默认模板、layout_map 名称失效回退、
缺失图引用告警、重复构建 diff 一致性、max_slides 超限 exit 3、模板部件篡改检测、模板路径缺失回退。
用法：python3 tests/test_stress.py   （退出码 0 通过）
"""
import json
import shutil
import subprocess
import sys
import tempfile
import zipfile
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


def dump(p, obj):
    Path(p).write_text(json.dumps(obj, ensure_ascii=False, indent=1), encoding="utf-8")


def rewrite_zip_part(src, dst, part, fn):
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == part:
                data = fn(data.decode("utf-8")).encode("utf-8")
            zout.writestr(item, data)


def main():
    tmp = Path(tempfile.mkdtemp(prefix="slide_stress_"))
    try:
        ex = tmp / "examples"
        ex.mkdir()
        for name in ("demo_case.json", "demo_facts.json", "demo_plan.json", "gold_standard.json",
                     "make_demo_fixtures.py"):
            shutil.copy2(EXAMPLES / name, ex / name)
        r = run([sys.executable, "make_demo_fixtures.py", "--out", str(ex)], cwd=ex)
        assert r.returncode == 0
        r = run([sys.executable, str(SCRIPTS / "template_profile.py"), "--template", "demo_template.pptx",
                 "--out", "work/template_profile.json"], cwd=ex)
        assert r.returncode == 0
        (ex / "work" / "decks").mkdir(parents=True, exist_ok=True)
        demo_plan = load(ex / "demo_plan.json")
        demo_facts = load(ex / "demo_facts.json")
        demo_src = ex / "work" / "source" / "source.json"
        r = run([sys.executable, str(SCRIPTS / "extract_source.py"), "--pdf", "demo_paper.pdf",
                 "--out-dir", "work/source", "--label", "paper"], cwd=ex)
        assert r.returncode == 0

        def build_verify(plan_path, facts_path, source_path, tag, profile="work/template_profile.json",
                         extra=None, expect_rc=0):
            out = ex / "work" / "decks" / ("deck_%s.pptx" % tag)
            cmd = [sys.executable, str(SCRIPTS / "build_deck.py"), "--plan", str(plan_path),
                   "--out", str(out), "--facts", str(facts_path), "--version", "1"]
            if profile:
                cmd += ["--profile", str(profile)]
            if extra:
                cmd += extra
            rb = run(cmd, cwd=ex, allow_fail=expect_rc != 0)
            assert rb.returncode == expect_rc, (tag, rb.stdout[-400:], rb.stderr[-400:])
            if expect_rc != 0:
                return out, None
            vdir = ex / "work" / ("verify_" + tag)
            rv = run([sys.executable, str(SCRIPTS / "verify_deck.py"), "--deck", str(out),
                      "--plan", str(plan_path), "--facts", str(facts_path),
                      "--source", str(source_path), "--out-dir", str(vdir)]
                     + (["--profile", str(profile)] if profile else []), cwd=ex)
            assert rv.returncode == 0, (tag, rv.stdout[-400:], rv.stderr[-400:])
            return out, load(vdir / "verify_report.json")

        # ---------- 1. 中文论文 + 无模板（python-pptx 与 stdlib） ----------
        pages = [
            {"page": 1, "lines": [
                {"n": 1, "text": "晶体性质预测方法研究"},
                {"n": 2, "text": "我们提出一种图神经网络，在基准上达到 94.2% 准确率，较已有方法提升 3.1 个百分点。"},
                {"n": 3, "text": "训练时间为 2.4 小时，平均绝对误差 0.087 eV/atom。"}]},
            {"page": 2, "lines": [
                {"n": 1, "text": "现有模型准确率不超过 91.1%，基线卷积神经网络为 89.7%。"},
                {"n": 2, "text": "方法使用 4 层消息传递、512 个隐藏单元、批大小 128、学习率 1e-3。"},
                {"n": 3, "text": "限制：基准缺少高熵合金，分布外校准降至 87.4%。"}]},
        ]
        for pg in pages:
            pg["text"] = "\n".join(x["text"] for x in pg["lines"])
        src_cn = {"pdf": "synthetic_zh.pdf", "label": "zh", "pages": pages,
                  "full_text": "\n".join(pg["text"] for pg in pages), "images": [], "page_pngs": [],
                  "tools_used": ["manual"], "warnings": []}
        dump(ex / "source_cn.json", src_cn)
        facts_cn = {"paper_title": "晶体性质预测方法研究", "authors": "示例作者", "venue_year": "示例 2026",
                    "main_line": ["图神经网络用于晶体性质预测"],
                    "numbers": [
                        {"text": "94.2%", "quote": "在基准上达到 94.2% 准确率", "source": "P1:L2"},
                        {"text": "3.1 个百分点", "quote": "较已有方法提升 3.1 个百分点", "source": "P1:L2"},
                        {"text": "2.4 小时", "quote": "训练时间为 2.4 小时", "source": "P1:L3"},
                        {"text": "0.087 eV/atom", "quote": "平均绝对误差 0.087 eV/atom", "source": "P1:L3"},
                        {"text": "91.1%", "quote": "现有模型准确率不超过 91.1%", "source": "P2:L1"},
                        {"text": "89.7%", "quote": "基线卷积神经网络为 89.7%", "source": "P2:L1"},
                        {"text": "87.4%", "quote": "分布外校准降至 87.4%", "source": "P2:L3"}],
                    "figures": [], "tables": []}
        dump(ex / "facts_cn.json", facts_cn)
        plan_cn = {
            "mode": "generate", "deck_meta": {"title": "晶体性质预测方法研究", "audience": "评审",
                                              "language": "zh", "total_minutes": 15, "max_slides": 8},
            "font": {"latin": "Arial", "size_body": 18, "size_title": 28},
            "template": {"path": ""}, "allowed_extra_numbers": ["20"],
            "slides": [
                {"role": "title", "kind": "cover", "title": "晶体性质预测方法研究",
                 "subtitle": "示例中文汇报 · 20 分钟",
                 "notes": "各位好，今天汇报晶体性质预测方法研究，重点介绍我们的图神经网络以及主要实验结果。"},
                {"role": "section", "kind": "context", "title": "研究问题与现状",
                 "bullets": [{"level": 0, "text": "现有模型准确率不超过 91.1%"},
                             {"level": 0, "text": "基线卷积神经网络为 89.7%"}],
                 "numbers": ["91.1%", "89.7%"], "evidence": ["P2:L1"],
                 "notes": "现有方法的准确率最高只有 91.1%，卷积神经网络基线是 89.7%，这促使我们提出更强的模型。"},
                {"role": "content", "kind": "method", "title": "方法：4 层图神经网络",
                 "bullets": [{"level": 0, "text": "4 层消息传递，512 个隐藏单元"},
                             {"level": 0, "text": "批大小 128，学习率 1e-3"},
                             {"level": 0, "text": "训练 2.4 小时，误差 0.087 eV/atom"}],
                 "numbers": ["4", "512", "128", "1e-3", "2.4", "0.087"], "evidence": ["P2:L2", "P1:L3"],
                 "notes": "方法采用 4 层消息传递结构，隐藏单元 512 个，批大小 128，学习率 1e-3，训练耗时 2.4 小时。"},
                {"role": "blank", "kind": "takeaway", "title": "结论与限制",
                 "bullets": [{"level": 0, "text": "分布外校准降至 87.4%"},
                             {"level": 0, "text": "下一步：不确定性量化"}],
                 "numbers": ["87.4%"], "evidence": ["P2:L3"],
                 "notes": "结论是我们的模型在基准上表现良好，但分布外校准会降至 87.4%，下一步将研究不确定性量化。"},
            ],
        }
        dump(ex / "plan_cn.json", plan_cn)
        out_cn, vr_cn = build_verify(ex / "plan_cn.json", ex / "facts_cn.json", ex / "source_cn.json",
                                     "cn_notpl", profile=None)
        assert vr_cn["passed"] and not vr_cn["warnings"], vr_cn["warnings"]
        from pptx import Presentation
        assert "晶体性质预测方法研究" in Presentation(str(out_cn)).slides[0].shapes.title.text
        out_cn_sl = ex / "work" / "decks" / "deck_cn_stdlib.pptx"
        r = run([sys.executable, str(SCRIPTS / "build_deck.py"), "--plan", "plan_cn.json",
                 "--out", str(out_cn_sl), "--facts", "facts_cn.json", "--version", "1",
                 "--force-stdlib"], cwd=ex)
        assert r.returncode == 0
        prs_cn_sl = Presentation(str(out_cn_sl))
        assert len(prs_cn_sl.slides) == 4
        texts = "\n".join(sh.text_frame.text for sl in prs_cn_sl.slides for sh in sl.shapes
                          if getattr(sh, "has_text_frame", False))
        assert "晶体性质预测方法研究" in texts and "94.2%" not in texts  # 内容来自 plan
        print("ok stress: Chinese no-template (python-pptx + stdlib)")

        # ---------- 2. 4:3 默认模板（不同宽高比） ----------
        from pptx.util import Inches
        prs43 = Presentation()
        prs43.slide_width = Inches(10)
        prs43.slide_height = Inches(7.5)
        sl = prs43.slides.add_slide(prs43.slide_layouts[1])
        sl.shapes.title.text = "Template 4:3 Example"
        sl.placeholders[1].text_frame.text = "Sample content"
        prs43.save(str(ex / "template_43.pptx"))
        r = run([sys.executable, str(SCRIPTS / "template_profile.py"), "--template", "template_43.pptx",
                 "--out", "work/template_profile_43.json"], cwd=ex)
        assert r.returncode == 0
        plan43 = load(ex / "demo_plan.json")
        plan43["template"] = {"path": "template_43.pptx"}
        plan43["font"] = {"latin": "Arial", "size_body": 18, "size_title": 28}
        dump(ex / "plan_43.json", plan43)
        out43, vr43 = build_verify(ex / "plan_43.json", ex / "demo_facts.json", demo_src, "tpl43",
                                   profile="work/template_profile_43.json")
        assert vr43["passed"], vr43["warnings"]
        assert load(ex / "work" / "decks" / "build_log_v1.json") or True
        print("ok stress: 4:3 template (%d slides, warnings=%d)" % (vr43["slide_count"], len(vr43["warnings"])))

        # ---------- 3. layout_map 名称全部失效 → 回退选版式 ----------
        plan_lm = load(ex / "demo_plan.json")
        plan_lm["template"] = {"path": "demo_template.pptx",
                               "layout_map": {"title": "NoSuchTitle", "section": "NoSuchSection",
                                              "content": "NoSuchContent", "picture": "NoSuchPicture",
                                              "two_content": "NoSuchTwo", "title_only": "NoSuchOnly",
                                              "blank": "NoSuchBlank"}}
        plan_lm["font"] = {"latin": "Arial", "size_body": 18, "size_title": 28}
        dump(ex / "plan_layoutmap.json", plan_lm)
        out_lm, vr_lm = build_verify(ex / "plan_layoutmap.json", ex / "demo_facts.json", demo_src,
                                     "layoutmap", profile="work/template_profile.json")
        assert vr_lm["passed"], vr_lm["warnings"]
        print("ok stress: layout_map fallback (%d slides, warnings=%d)" % (vr_lm["slide_count"], len(vr_lm["warnings"])))

        # ---------- 4. 缺失图引用 → 告警但不崩 ----------
        plan_mf = load(ex / "demo_plan.json")
        for s in plan_mf["slides"]:
            if s.get("role") == "picture":
                s["figure_refs"] = ["fig_missing"]
        plan_mf["font"] = {"latin": "Arial", "size_body": 18, "size_title": 28}
        dump(ex / "plan_missingfig.json", plan_mf)
        out_mf = ex / "work" / "decks" / "deck_missingfig.pptx"
        r = run([sys.executable, str(SCRIPTS / "build_deck.py"), "--plan", "plan_missingfig.json",
                 "--out", str(out_mf), "--facts", "demo_facts.json",
                 "--profile", "work/template_profile.json", "--version", "1"], cwd=ex)
        assert r.returncode == 0
        r = run([sys.executable, str(SCRIPTS / "verify_deck.py"), "--deck", str(out_mf),
                 "--plan", "plan_missingfig.json", "--facts", "demo_facts.json",
                 "--source", str(demo_src), "--out-dir", "work/verify_missingfig",
                 "--profile", "work/template_profile.json"], cwd=ex, allow_fail=True)
        assert r.returncode == 1
        vmf = load(ex / "work" / "verify_missingfig" / "verify_report.json")
        assert vmf["passed"] is False and any("plan content missing" in c for c in vmf["critical"]), vmf["critical"]
        assert any("figure_refs not found" in w for w in vmf["warnings"]), vmf["warnings"]
        print("ok stress: missing figure ref -> quality warning + coverage critical, build survives")

        # ---------- 5. 重复构建一致性（diff_decks） ----------
        out_a = ex / "work" / "decks" / "deck_repeat_a.pptx"
        out_b = ex / "work" / "decks" / "deck_repeat_b.pptx"
        for out in (out_a, out_b):
            r = run([sys.executable, str(SCRIPTS / "build_deck.py"), "--plan", "demo_plan.json",
                     "--out", str(out), "--facts", "demo_facts.json",
                     "--profile", "work/template_profile.json", "--version", "1"], cwd=ex)
            assert r.returncode == 0
        r = run([sys.executable, str(SCRIPTS / "diff_decks.py"), "--base", str(out_a), "--new", str(out_b),
                 "--out", "work/diff_repeat.json"], cwd=ex)
        assert r.returncode == 0
        dd = load(ex / "work" / "diff_repeat.json")
        assert not dd.get("modified_slides") and dd.get("other_slides_unchanged") is True, dd
        assert dd.get("masters_layouts_themes_identical") is True
        print("ok stress: repeated build diff -- all slides unchanged")

        # ---------- 6. max_slides 超限 → exit 3 ----------
        plan_over = load(ex / "demo_plan.json")
        plan_over["deck_meta"]["max_slides"] = 6
        dump(ex / "plan_over.json", plan_over)
        r = run([sys.executable, str(SCRIPTS / "build_deck.py"), "--plan", "plan_over.json",
                 "--out", "work/decks/over.pptx", "--facts", "demo_facts.json",
                 "--profile", "work/template_profile.json", "--version", "1"], cwd=ex, allow_fail=True)
        assert r.returncode == 3 and "max_slides" in (r.stderr + r.stdout), (r.returncode, r.stderr[-300:])
        print("ok stress: max_slides overflow exits 3")

        # ---------- 7. 模板部件篡改 → verify_export critical ----------
        tampered = ex / "work" / "decks" / "deck_tampered.pptx"
        rewrite_zip_part(out_a, tampered, "ppt/theme/theme1.xml",
                         lambda s: s.replace('val="1F4E79"', 'val="FF0000"'))
        r = run([sys.executable, str(SCRIPTS / "verify_export.py"), "--deck", str(tampered),
                 "--profile", "work/template_profile.json", "--out-dir", "work/export_tampered",
                 "--no-render"], cwd=ex, allow_fail=True)
        assert r.returncode == 1
        et = load(ex / "work" / "export_tampered" / "export_check.json")
        assert et["status"] == "failed" and et["critical"], et["critical"]
        assert any("template" in c.lower() for c in et["critical"])
        print("ok stress: tampered template detected as critical")

        # ---------- 8. 模板路径缺失 → 回退默认主题构建 ----------
        plan_mt = load(ex / "demo_plan.json")
        plan_mt["template"] = {"path": "no_such_template.pptx"}
        plan_mt["font"] = {"latin": "Arial", "size_body": 18, "size_title": 28}
        dump(ex / "plan_missingtpl.json", plan_mt)
        out_mt, vr_mt = build_verify(ex / "plan_missingtpl.json", ex / "demo_facts.json", demo_src,
                                     "missingtpl", profile=None)
        assert vr_mt["passed"], vr_mt["warnings"]
        print("ok stress: missing template path falls back to default theme")

        print("ALL STRESS TESTS PASSED")
        return 0
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    sys.exit(main())
