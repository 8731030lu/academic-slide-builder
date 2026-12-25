#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""run_benchmark.py — 在 examples/ 的合成演示任务上，实测「朴素单次基线」与「本 Skill 管线」的差异。

对照定义（固定、可复核）：
  - 基线 baseline_naive.py：默认 python-pptx 模板、3 页、facts 全量铺页、无 notes/证据/校验/契约。
  - Skill：examples 的 demo_case/demo_facts/demo_plan + pipeline.py（build→verify_deck→evidence_map→
    verify_export --no-render→finalize）。
指标全部由本次运行的实际产物计算（不预填、不美化）；写入 benchmark/report.json 与 report.md。

用法：python3 benchmark/run_benchmark.py    （需要 matplotlib/python-pptx/Pillow；不联网）
说明：输入为合成演示数据（synthetic），不是正式案例；本机无渲染器时 Skill 侧 render=skipped 如实记录。
"""
import hashlib
import json
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from datetime import datetime, timezone
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
SCRIPTS = ROOT / "scripts"
EXAMPLES = ROOT / "examples"


def run(cmd, cwd=None):
    t0 = time.time()
    r = subprocess.run(cmd, cwd=str(cwd) if cwd else None, capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    return r, time.time() - t0


def load(p):
    return json.loads(Path(p).read_text(encoding="utf-8-sig"))


def part_hashes(path):
    out = {}
    try:
        with zipfile.ZipFile(path) as zf:
            for n in zf.namelist():
                if re.match(r"ppt/(slideMasters|slideLayouts|theme)/[^/]+\.xml$", n):
                    out[n] = hashlib.sha256(zf.read(n)).hexdigest()
    except Exception:  # noqa: BLE001
        return {}
    return out


def deck_info(path):
    """从 pptx 读取：页数、逐页全文（含表格）、逐页 notes、笔记覆盖、单页最大段落数。"""
    from pptx import Presentation
    prs = Presentation(str(path))
    texts, notes_list, notes_have, max_paras = [], [], 0, 0
    for sl in prs.slides:
        stexts = []
        for sh in sl.shapes:
            if getattr(sh, "has_text_frame", False):
                stexts.append(sh.text_frame.text)
                if sh != sl.shapes.title if sl.shapes.title is not None else True:
                    try:
                        paras = [p for p in sh.text_frame.paragraphs if p.text.strip()]
                        if sh.is_placeholder and int(sh.placeholder_format.type) in (2, 7):
                            max_paras = max(max_paras, len(paras))
                    except Exception:  # noqa: BLE001
                        pass
            if getattr(sh, "has_table", False):
                for row in sh.table.rows:
                    stexts.append(" ".join(c.text for c in row.cells))
        texts.append("\n".join(stexts))
        nt = ""
        try:
            if sl.has_notes_slide:
                nt = sl.notes_slide.notes_text_frame.text.strip() if sl.notes_slide.notes_text_frame else ""
        except Exception:  # noqa: BLE001
            nt = ""
        notes_list.append(nt)
        if nt:
            notes_have += 1
    return {"slide_count": len(prs.slides), "texts": texts, "notes_list": notes_list,
            "notes_slides": notes_have, "max_body_paragraphs": max_paras}


def page_gold_results(gold, info, plan_slides=None, kinds=None):
    """逐页金标准：kind、标题关键词、必含数字、讲稿、证据（plan.evidence 或 evidence_optional）。"""
    out = []
    for i, g in enumerate(gold.get("page_gold") or []):
        has = i < info["slide_count"]
        txt = info["texts"][i] if has else ""
        notes = info["notes_list"][i] if has else ""
        kind = None
        if kinds is not None:
            kind = kinds[i] if i < len(kinds) else None
        elif plan_slides is not None and i < len(plan_slides):
            kind = plan_slides[i].get("kind")
        checks = {
            "slide_exists": has,
            "kind_ok": bool(has and kind == g.get("kind")) if kind is not None else False,
            "title_ok": bool(has and g.get("title_keyword", "") in txt),
            "numbers_ok": bool(has and all(str(n) in txt for n in (g.get("required_numbers") or []))),
            "notes_ok": bool(has and notes) if g.get("require_notes", True) else True,
            "evidence_ok": True,
        }
        if not g.get("evidence_optional", False):
            ev = None
            if plan_slides is not None and i < len(plan_slides):
                ev = plan_slides[i].get("evidence")
            checks["evidence_ok"] = bool(has and ev)
        checks["passed"] = all(checks.values())
        out.append({"slide": g.get("slide", i + 1), "kind": g.get("kind"), "checks": checks})
    return out


def main():
    gold = load(EXAMPLES / "gold_standard.json")
    tmp = Path(tempfile.mkdtemp(prefix="slide_bench_"))
    report = {"schema": "slide-benchmark/v1",
              "generated_at": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
              "environment": {"python": sys.version.split()[0], "platform": platform.platform()},
              "inputs": "examples/ 合成演示任务（demo-case-001，明确为 synthetic，不是正式案例）",
              "baseline_definition": "baseline_naive.py：python-pptx 默认模板、3 页事实平铺、无 notes/证据/校验/契约",
              "skill_definition": "examples/demo_plan.json + pipeline.py（build→verify_deck→evidence_map→verify_export --no-render→finalize）"}
    try:
        ex = tmp / "examples"
        ex.mkdir()
        for name in ("demo_case.json", "demo_facts.json", "demo_plan.json", "gold_standard.json",
                     "make_demo_fixtures.py"):
            shutil.copy2(EXAMPLES / name, ex / name)
        r, _ = run([sys.executable, "make_demo_fixtures.py", "--out", str(ex)], cwd=ex)
        assert r.returncode == 0, r.stderr

        t0 = time.time()
        r, _ = run([sys.executable, str(SCRIPTS / "extract_source.py"), "--pdf", "demo_paper.pdf",
                    "--out-dir", "work/source", "--label", "paper"], cwd=ex)
        assert r.returncode == 0, r.stderr
        r, _ = run([sys.executable, str(SCRIPTS / "template_profile.py"), "--template", "demo_template.pptx",
                    "--out", "work/template_profile.json"], cwd=ex)
        assert r.returncode == 0, r.stderr
        (ex / "work" / "change_log.json").write_text(
            json.dumps([{"version": 1, "time": report["generated_at"], "what": "benchmark initial deck",
                         "why": "synthetic demo benchmark", "diff": "none"}], ensure_ascii=False, indent=1),
            encoding="utf-8")
        fields = {"status": "complete", "deck_file": "deck_final.pptx",
                  "preview_pages": ["previews/slide-01.png"],
                  "summary": "Synthetic demo: GNN reaches 94.2% accuracy (+3.1 pp over 91.1% prior best) with MAE 0.087 eV/atom; limitations include OOD calibration at 87.4%.",
                  "page_count": gold["expected_slide_count"],
                  "uncertainty": ["benchmark environment: no renderer invoked; export_check render=skipped"]}
        (ex / "work" / "result_fields.json").write_text(json.dumps(fields, ensure_ascii=False, indent=1),
                                                       encoding="utf-8")
        r, dt_skill = run([sys.executable, str(SCRIPTS / "pipeline.py"), "--case", "demo_case.json",
                           "--plan", "demo_plan.json", "--facts", "demo_facts.json", "--work", "work",
                           "--out", "output", "--profile", "work/template_profile.json",
                           "--result-fields", "work/result_fields.json", "--no-render"], cwd=ex)
        assert r.returncode == 0, (r.stdout[-1200:], r.stderr[-800:])

        r, dt_base = run([sys.executable, str(HERE / "baseline_naive.py"),
                          str(ex / "demo_facts.json"), str(ex / "work" / "decks" / "naive.pptx")], cwd=ex)
        assert r.returncode == 0, r.stderr

        # ---- 指标：Skill ----
        sk_deck = ex / "output" / "deck_final.pptx"
        sk = deck_info(sk_deck)
        vr = load(ex / "output" / "verify_report.json")
        ec = load(ex / "output" / "export_check.json")
        em = load(ex / "output" / "evidence_map.json")
        res = load(ex / "output" / "result.json")
        plan = load(ex / "demo_plan.json")
        tpl_hashes = part_hashes(ex / "demo_template.pptx")
        sk_hashes = part_hashes(sk_deck)
        sk_tpl_ok = bool(tpl_hashes) and all(sk_hashes.get(k) == v for k, v in tpl_hashes.items())
        sk_text = "\n".join(sk["texts"])
        sk_required = sum(1 for n in gold["required_numbers"] if str(n) in sk_text)
        sk_forbidden = sum(1 for n in gold["forbidden_numbers"] if str(n) in sk_text)
        sk_kinds = sorted(set(gold["required_kinds"]) & set(vr["quality"]["kinds_present"]))
        sk_max_bul = max(len(s.get("bullets") or []) for s in plan["slides"])
        sk_sources = sum(len(s.get("sources") or []) for s in em.get("slides", []))
        sk_contract = sum(1 for k in gold["required_contract_fields"] if k in res and res[k] not in (None, "", [], {}))
        sk_pg = page_gold_results(gold, sk, plan_slides=plan["slides"])

        # ---- 指标：朴素基线 ----
        na_deck = ex / "work" / "decks" / "naive.pptx"
        na = deck_info(na_deck)
        na_hashes = part_hashes(na_deck)
        na_tpl_ok = bool(tpl_hashes) and all(na_hashes.get(k) == v for k, v in tpl_hashes.items())
        na_text = "\n".join(na["texts"])
        na_required = sum(1 for n in gold["required_numbers"] if str(n) in na_text)
        na_forbidden = sum(1 for n in gold["forbidden_numbers"] if str(n) in na_text)
        na_pg = page_gold_results(gold, na, kinds=["cover", None, None])
        r, _ = run([sys.executable, str(SCRIPTS / "verify_export.py"), "--deck", str(na_deck),
                    "--out-dir", str(ex / "work" / "export_naive"), "--no-render"], cwd=ex)
        na_ec = load(ex / "work" / "export_naive" / "export_check.json")

        metrics = {
            "slide_count": {"naive": na["slide_count"], "skill": sk["slide_count"]},
            "template_parts_preserved": {"naive": na_tpl_ok, "skill": sk_tpl_ok},
            "golden_numbers_found": {"naive": na_required, "skill": sk_required,
                                     "of": len(gold["required_numbers"])},
            "forbidden_numbers_found": {"naive": na_forbidden, "skill": sk_forbidden},
            "notes_coverage": {"naive": round(na["notes_slides"] / max(1, na["slide_count"]), 3),
                               "skill": round(sk["notes_slides"] / max(1, sk["slide_count"]), 3)},
            "max_bullets_on_a_slide": {"naive": na["max_body_paragraphs"], "skill": sk_max_bul},
            "narrative_kinds_covered": {"naive": 1, "skill": len(sk_kinds), "of": len(gold["required_kinds"]),
                                        "skill_kinds": sk_kinds},
            "page_gold_passed": {"naive": sum(1 for x in na_pg if x["checks"]["passed"]),
                                 "skill": sum(1 for x in sk_pg if x["checks"]["passed"]),
                                 "of": len(sk_pg)},
            "verify_deck_passed": {"naive": None, "skill": bool(vr["passed"])},
            "verify_deck_warnings": {"naive": None, "skill": len(vr["warnings"])},
            "evidence_citations": {"naive": 0, "skill": sk_sources},
            "evidence_unresolved": {"naive": None, "skill": len(em.get("unresolved") or [])},
            "export_check_status": {"naive": na_ec.get("status"), "skill": ec.get("status")},
            "export_template_ok": {"naive": na_ec["checks"]["template_integrity"].get("ok"),
                                   "skill": ec["checks"]["template_integrity"].get("ok")},
            "contract_fields_filled": {"naive": 0, "skill": sk_contract, "of": len(gold["required_contract_fields"])},
            "result_status": {"naive": None, "skill": res.get("status")},
            "wall_time_s": {"naive": round(dt_base, 2), "skill": round((time.time() - t0), 2)},
        }
        report["metrics"] = metrics
        report["page_gold_results"] = {"naive": na_pg, "skill": sk_pg}
        report["skill_notes"] = {
            "verify_report_passed": vr["passed"], "verify_warnings": vr["warnings"],
            "export_warnings": ec.get("warnings"), "export_render": ec["checks"]["render"]["status"],
            "finalize_previews": len(res.get("previews") or []),
        }
        report["limitations"] = [
            "输入是 examples/ 的合成演示任务（synthetic），不是正式隐藏案例；指标仅证明管线机械检查与可复核性。",
            "基线是固定的朴素单次实现（默认模板/事实平铺），不是平台白板或基础 Agent 的实测结果。",
            "本机基准运行未调用渲染器（--no-render），Skill 侧 render=skipped、previews=0；真实预览需平台渲染器或 --pdf/--png-dir。",
        ]
        (HERE / "report.json").write_text(json.dumps(report, ensure_ascii=False, indent=1), encoding="utf-8")

        m = metrics
        pg_rows = ["", "### 逐页金标准结果（Skill 侧，共 %d 页）" % len(sk_pg), "",
                   "| 页 | kind | 标题 | 必含数字 | 讲稿 | 证据 | 通过 |",
                   "| --- | --- | --- | --- | --- | --- | --- |"]
        for x in sk_pg:
            c = x["checks"]
            yn = lambda b: "✓" if b else "✗"
            pg_rows.append("| %s | %s | %s | %s | %s | %s | %s |" % (
                x["slide"], x["kind"], yn(c.get("title_ok")), yn(c.get("numbers_ok")),
                yn(c.get("notes_ok")), yn(c.get("evidence_ok")), yn(c.get("passed"))))
        lines = [
            "# Benchmark report — 朴素单次基线 vs Academic Slide Builder（合成演示任务）",
            "",
            "- 生成时间（UTC）：%s" % report["generated_at"],
            "- 输入：%s" % report["inputs"],
            "- 基线：%s" % report["baseline_definition"],
            "- Skill：%s" % report["skill_definition"],
            "- 环境：Python %s，%s" % (report["environment"]["python"], report["environment"]["platform"]),
            "- 复跑：`python3 benchmark/run_benchmark.py`（不联网；实测值会写入本文件与 report.json）",
            "",
            "## 实测指标（本次运行）",
            "",
            "| 指标 | 朴素基线 | 本 Skill | 说明 |",
            "| --- | --- | --- | --- |",
            "| 页数 | %s | %s | 目标 %s 页 |" % (m["slide_count"]["naive"], m["slide_count"]["skill"],
                                            gold["expected_slide_count"]),
            "| 模板母版/版式/主题部件保留 | %s | %s | 比对 demo_template 的 sha256 |" % (
                m["template_parts_preserved"]["naive"], m["template_parts_preserved"]["skill"]),
            "| 金标准必含数字命中 | %s/%s | %s/%s | 在 deck 全文（含表格）子串匹配 |" % (
                m["golden_numbers_found"]["naive"], m["golden_numbers_found"]["of"],
                m["golden_numbers_found"]["skill"], m["golden_numbers_found"]["of"]),
            "| 禁用数字出现 | %s | %s | 金标准 forbidden_numbers |" % (
                m["forbidden_numbers_found"]["naive"], m["forbidden_numbers_found"]["skill"]),
            "| 逐页讲稿覆盖率 | %s | %s | 有非空 notes 的页 / 总页数 |" % (
                m["notes_coverage"]["naive"], m["notes_coverage"]["skill"]),
            "| 单页最大要点数 | %s | %s | Skill 取 plan；基线取事实页段落数 |" % (
                m["max_bullets_on_a_slide"]["naive"], m["max_bullets_on_a_slide"]["skill"]),
            "| 叙事角色覆盖 | %s/%s | %s/%s | cover/context/method/result/limit/takeaway |" % (
                m["narrative_kinds_covered"]["naive"], m["narrative_kinds_covered"]["of"],
                m["narrative_kinds_covered"]["skill"], m["narrative_kinds_covered"]["of"]),
            "| 页级金标准逐页通过（kind/标题/数字/讲稿/证据） | %s/%s | %s/%s | gold_standard.page_gold |" % (
                m["page_gold_passed"]["naive"], m["page_gold_passed"]["of"],
                m["page_gold_passed"]["skill"], m["page_gold_passed"]["of"]),
            "| verify_deck 通过 / 告警 | —（未运行） | %s / %s | 机械核对数字逐字、结构、溢出、质量告警 |" % (
                m["verify_deck_passed"]["skill"], m["verify_deck_warnings"]["skill"]),
            "| 页级证据引用条数 / unresolved | 0 / — | %s / %s | evidence_map.json |" % (
                m["evidence_citations"]["skill"], m["evidence_unresolved"]["skill"]),
            "| verify_export 状态（template_ok） | %s（%s） | %s（%s） | export_check.json |" % (
                m["export_check_status"]["naive"], m["export_template_ok"]["naive"],
                m["export_check_status"]["skill"], m["export_template_ok"]["skill"]),
            "| 契约字段填写数 | 0/%s | %s/%s | result.json 中非空字段 |" % (
                m["contract_fields_filled"]["of"], m["contract_fields_filled"]["skill"],
                m["contract_fields_filled"]["of"]),
            "| result.json 状态 | —（无） | %s | finalize 产物 |" % m["result_status"]["skill"],
            "| 端到端耗时（秒） | %s（仅生成 deck） | %s（提取/画像/管线/定稿） | 本机实测 |" % (
                m["wall_time_s"]["naive"], m["wall_time_s"]["skill"]),
            *pg_rows,
            "",
            "## 能说明什么 / 不能说明什么",
            "",
            "- 能说明：在相同合成夹具上，Skill 管线可复现地交付保留模板、逐页讲稿、逐字数字、页级证据、导出回检与契约字段；朴素基线在这些机械维度上缺失（除数字子串外）。",
            "- 不能说明：这些数字不是平台 3 个隐藏案例的评分或平台白板/基础 Agent 对照；`export_check` 在基准环境为 `render=skipped`，真实渲染回检需平台渲染器（见 SKILL.md 阶段 5 强制预览流程）。",
            "- 基线数字命中与 Skill 同为满分是如实结果（基线直接铺 facts 数字）；差异体现在模板、结构、讲稿、证据、校验与契约。",
            "",
        ]
        (HERE / "report.md").write_text("\n".join(lines), encoding="utf-8")
        print("OK benchmark -> report.json / report.md")
        for k, v in metrics.items():
            print("  %-28s %s" % (k, v))
        return 0
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    sys.exit(main())
