#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""pipeline.py — 内容定稿后的机械管线：extract/profile（可选）→ build → verify_deck → evidence_map
→ verify_export（自动/显式 PDF 或 PNG）→ 复制交付件到 out（可选 finalize）。

Agent 只负责 facts.json / plan.json / result_fields.json 的写作；本脚本把后续机械步骤串起来，
减少手工命令与模型请求数，并自动把真实 PDF/PNG 预览落到 <out>/previews/。

用法:
  python3 pipeline.py --case case.json --plan plan.json --facts facts.json --work work --out output
      [--paper paper.pdf] [--template template.pptx] [--profile template_profile.json]
      [--max-slides N] [--version 1]
      [--pdf rendered.pdf | --png-dir DIR | --no-render] [--allow-font FONT ...]
      [--result-fields result_fields.json]

退出码: 0 全部成功；1 任一步骤失败。兼容 Python 3.7+。
"""
import argparse
import json
import shutil
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent


def run_stage(name, cmd, results):
    r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    out = (r.stdout or "").strip().splitlines()
    first = out[0][:180] if out else ""
    print("== %s rc=%s %s" % (name, r.returncode, first))
    if r.returncode != 0 and r.stderr:
        print("   ERR " + (r.stderr or "").strip().splitlines()[0][:200])
    results.append({"stage": name, "rc": r.returncode, "first_line": first,
                    "stdout": (r.stdout or "")[-2000:], "stderr": (r.stderr or "")[-1000:]})
    return r.returncode == 0


def natural(p):
    import re
    return [int(x) if x.isdigit() else x.lower() for x in re.split(r"(\d+)", p.name)]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--case", required=True)
    ap.add_argument("--plan", required=True)
    ap.add_argument("--facts", required=True)
    ap.add_argument("--work", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--paper", default=None)
    ap.add_argument("--template", default=None)
    ap.add_argument("--profile", default=None)
    ap.add_argument("--max-slides", type=int, default=None)
    ap.add_argument("--version", default="1")
    ap.add_argument("--pdf", default=None)
    ap.add_argument("--png-dir", default=None)
    ap.add_argument("--no-render", action="store_true")
    ap.add_argument("--allow-font", action="append", default=[])
    ap.add_argument("--result-fields", default=None)
    args = ap.parse_args()

    W = Path(args.work)
    O = Path(args.out)
    W.mkdir(parents=True, exist_ok=True)
    O.mkdir(parents=True, exist_ok=True)
    (W / "decks").mkdir(exist_ok=True)
    (O / "previews").mkdir(exist_ok=True)
    plan = json.loads(Path(args.plan).read_text(encoding="utf-8-sig"))
    template = args.template or plan.get("template", {}).get("path")
    profile = args.profile or (str(W / "template_profile.json") if (W / "template_profile.json").exists() else None)
    results = []
    ok = True

    # 1. 提取原文（可选）
    src_json = W / "source" / "source.json"
    paper = args.paper or plan.get("paper_pdf") or ""
    if paper and Path(paper).exists() and not src_json.exists():
        ok &= run_stage("p1_source", [sys.executable, str(HERE / "extract_source.py"),
                                      "--pdf", paper, "--out-dir", str(W / "source"), "--label", "paper"], results)
    # 2. 模板画像（可选）
    prof_json = Path(profile) if profile else None
    if template and Path(template).exists() and (prof_json is None or not prof_json.exists()):
        prof_json = W / "template_profile.json"
        ok &= run_stage("p2_profile", [sys.executable, str(HERE / "template_profile.py"),
                                       "--template", template, "--out", str(prof_json)], results)
    # 3. 构建
    deck = W / "decks" / ("deck_v%s.pptx" % args.version)
    cmd = [sys.executable, str(HERE / "build_deck.py"), "--plan", args.plan, "--out", str(deck),
           "--facts", args.facts, "--version", str(args.version)]
    if template and Path(template).exists():
        cmd += ["--template", template]
    if prof_json and Path(prof_json).exists():
        cmd += ["--profile", str(prof_json)]
    if args.max_slides:
        cmd += ["--max-slides", str(args.max_slides)]
    ok &= run_stage("p4_build", cmd, results)
    if not ok:
        print("PIPELINE FAILED at build")
        sys.exit(1)
    # 4. 内容复核
    cmd = [sys.executable, str(HERE / "verify_deck.py"), "--deck", str(deck), "--plan", args.plan,
           "--facts", args.facts, "--out-dir", str(W / "verify")]
    if src_json.exists():
        cmd += ["--source", str(src_json)]
    if prof_json and Path(prof_json).exists():
        cmd += ["--profile", str(prof_json)]
    ok &= run_stage("p5_verify_deck", cmd, results)
    # 5. 证据映射
    cmd = [sys.executable, str(HERE / "evidence_map.py"), "--plan", args.plan, "--facts", args.facts,
           "--out-dir", str(W)]
    if src_json.exists():
        cmd += ["--source", str(src_json)]
    ok &= run_stage("p6_evidence", cmd, results)
    # 6. 导出回检（有 PDF/PNG 就用真实渲染件）
    cmd = [sys.executable, str(HERE / "verify_export.py"), "--deck", str(deck),
           "--out-dir", str(W / "export_check")]
    if prof_json and Path(prof_json).exists():
        cmd += ["--profile", str(prof_json)]
    if args.pdf:
        cmd += ["--pdf", args.pdf]
    elif args.png_dir:
        cmd += ["--png-dir", args.png_dir]
    if args.no_render or (not args.pdf and not args.png_dir):
        cmd += ["--no-render"]
    for f in args.allow_font:
        cmd += ["--allow-font", f]
    ok &= run_stage("p5_verify_export", cmd, results)

    # 7. 汇总交付件
    shutil.copy2(deck, W / "decks" / "deck_final.pptx")
    shutil.copy2(W / "decks" / "deck_final.pptx", O / "deck_final.pptx")
    for src, dst_name in ((Path(args.facts), "facts.json"), (Path(args.plan), "plan.json"),
                          (W / "verify" / "verify_report.json", "verify_report.json"),
                          (W / "export_check" / "export_check.json", "export_check.json"),
                          (W / "evidence_map.json", "evidence_map.json")):
        if src.exists():
            shutil.copy2(src, O / dst_name)
    if prof_json and Path(prof_json).exists():
        shutil.copy2(prof_json, O / "template_profile.json")

    prev_src = None
    for cand in (W / "export_check" / "slides", W / "verify" / "slides", W / "verify"):
        if cand.exists() and any(cand.glob("*.png")):
            prev_src = cand
            break
    previews = []
    if prev_src is not None:
        for p in sorted(prev_src.glob("*.png"), key=natural):
            dst = O / "previews" / p.name
            shutil.copy2(p, dst)
            previews.append("previews/" + p.name)
    print("PIPELINE previews=%d %s" % (len(previews), previews[:3]))

    # 8. finalize（可选）
    if args.result_fields and Path(args.result_fields).exists():
        if not (W / "change_log.json").exists():
            (W / "change_log.json").write_text("[]", encoding="utf-8")
        cmd = [sys.executable, str(HERE / "finalize.py"), "--case", args.case,
               "--result-fields", args.result_fields, "--deck", str(O / "deck_final.pptx"),
               "--evidence", str(W / "evidence_map.json"), "--verify", str(W / "verify" / "verify_report.json"),
               "--change-log", str(W / "change_log.json"), "--out-dir", str(O),
               "--facts", str(args.facts), "--plan", str(args.plan)]
        if previews:
            cmd += ["--previews", str(O / "previews")]
        if prof_json and Path(prof_json).exists():
            cmd += ["--profile", str(prof_json)]
        if (W / "export_check" / "export_check.json").exists():
            cmd += ["--export-check", str(W / "export_check" / "export_check.json")]
        ok &= run_stage("p7_finalize", cmd, results)

    (W / "pipeline_results.json").write_text(
        json.dumps({"ok": ok, "stages": results, "previews": previews}, ensure_ascii=False, indent=1),
        encoding="utf-8")
    print("PIPELINE %s stages=%d" % ("OK" if ok else "FAILED", len(results)))
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()
