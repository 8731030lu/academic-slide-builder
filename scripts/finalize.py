#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""finalize.py (v2) — 汇总全部产物到 out-dir，写出 result.json（case_id + output_contract 全字段）。

用法:
    python3 finalize.py --case /input/case.json --result-fields RESULT_FIELDS.json \
        --deck deck_final.pptx --evidence evidence_map.json --verify verify_report.json \
        --change-log change_log.json --out-dir /app/output \
        [--previews DIR] [--facts F] [--plan P] [--profile F] [--export-check F] \
        [--run-log run_log.jsonl] [--diff diff_v2.json ...]

v2 变更:
  - output_contract 多形状解析：dict(name->spec) / 字段名列表 / 对象列表(name|field|key|path) /
    嵌套 fields|required|properties|outputs|schema；
  - 契约字段缺失给逐项修复提示（missing_fields），不静默跳过；
  - 产物登记：template_profile.json / export_check.json / diff_*.json / run_log.jsonl 一并复制并登记；
  - checks 汇总 numbers/structure(verify_report) 与 template/export(export_check)。
退出码: 0 完整；1 缺字段/缺文件或 status!=complete（result.json 仍会写出）。
"""
import argparse
import json
import shutil
import sys
from pathlib import Path

STATUS_VALUES = ("complete", "partial", "failed")
META_KEYS = {"description", "desc", "notes", "note", "type", "version", "title", "schema",
             "contract_version", "instructions", "help", "comment"}
NAME_KEYS = ("name", "field", "key", "id", "output", "artifact")


def load_json(path, required=False):
    p = Path(path)
    if p.exists():
        return json.loads(p.read_text(encoding="utf-8-sig"))
    if required:
        raise FileNotFoundError(str(p))
    return None


def find_case_id(case):
    if not isinstance(case, dict):
        return None
    for k in ("case_id", "caseId", "id", "task_id", "taskId"):
        v = case.get(k)
        if isinstance(v, (str, int)):
            return str(v)
    inner = case.get("case")
    if isinstance(inner, dict):
        for k in ("case_id", "caseId", "id"):
            if inner.get(k) is not None:
                return str(inner[k])
    return None


def find_contract(case):
    if not isinstance(case, dict):
        return None
    for k in ("output_contract", "outputContract", "contract", "outputs", "result_schema",
              "resultSchema", "output_schema"):
        if k in case and case[k] is not None:
            return case[k]
    return None


def parse_contract(contract):
    """返回 [{name, required, spec}]；兼容多种形状。"""
    fields = []

    def add(name, required=True, spec=""):
        if not name or not isinstance(name, str):
            return
        fields.append({"name": name.strip(), "required": bool(required),
                       "spec": spec if isinstance(spec, str) else json.dumps(spec, ensure_ascii=False)[:200]})

    def walk(obj, depth=0):
        if depth > 4 or obj is None:
            return
        if isinstance(obj, str):
            add(obj)
            return
        if isinstance(obj, list):
            for it in obj:
                if isinstance(it, str):
                    add(it)
                elif isinstance(it, dict):
                    nm = None
                    for k in NAME_KEYS:
                        if isinstance(it.get(k), str):
                            nm = it[k]
                            break
                    if nm is None and isinstance(it.get("path"), str):
                        nm = it["path"].rstrip("/").rsplit("/", 1)[-1]
                    req = it.get("required", True)
                    add(nm, req, it.get("description") or it.get("type") or it)
                else:
                    walk(it, depth + 1)
            return
        if isinstance(obj, dict):
            # 包装键：字段集合在子结构中
            wrapper_hit = False
            for wk in ("fields", "required", "required_fields", "properties", "outputs",
                       "result_fields", "resultFields", "schema", "items"):
                if wk in obj and isinstance(obj[wk], (list, dict)):
                    if wk == "required" and isinstance(obj[wk], list) and wk in obj and len(obj) <= 3:
                        walk(obj[wk], depth + 1)
                        wrapper_hit = True
                        break
                    walk(obj[wk], depth + 1)
                    wrapper_hit = True
                    break
            if wrapper_hit:
                return
            for k, v in obj.items():
                if k in META_KEYS:
                    continue
                if isinstance(v, dict):
                    req = v.get("required", True)
                    add(k, req, v.get("type") or v.get("description") or v)
                else:
                    add(k, True, v)
            return

    walk(contract)
    # 去重保持顺序
    seen = set()
    out = []
    for f in fields:
        if f["name"] in seen:
            continue
        seen.add(f["name"])
        out.append(f)
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--case", required=True)
    ap.add_argument("--result-fields", required=True)
    ap.add_argument("--deck", required=True)
    ap.add_argument("--evidence", required=True)
    ap.add_argument("--verify", required=True)
    ap.add_argument("--change-log", required=True)
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--previews")
    ap.add_argument("--facts")
    ap.add_argument("--plan")
    ap.add_argument("--profile")
    ap.add_argument("--export-check")
    ap.add_argument("--run-log")
    ap.add_argument("--diff", action="append", default=[])
    args = ap.parse_args()

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    case = load_json(args.case) or {}
    fields = load_json(args.result_fields) or {}
    evidence = load_json(args.evidence) or {}
    verify = load_json(args.verify) or {}
    change_log = load_json(args.change_log) or []

    case_id = find_case_id(case)
    contract = find_contract(case)
    contract_fields = parse_contract(contract)

    missing_files, missing_fields, missing_hints = [], [], []
    result = {"case_id": case_id or "unknown"}

    # 契约字段（先按原名，再按归一化别名找）
    norm_fields = {}
    for k, v in fields.items():
        norm_fields[k.lower().replace("-", "_").replace(" ", "_")] = v
    for f in contract_fields:
        name = f["name"]
        val = fields.get(name, None)
        if val is None:
            val = norm_fields.get(name.lower().replace("-", "_").replace(" ", "_"))
        if val is None or val == "" or val == []:
            if f["required"]:
                missing_fields.append(name)
                missing_hints.append("fill result_fields['%s'] (spec: %s)" % (name, f.get("spec", "")[:80]))
        else:
            result[name] = val

    # status
    status = fields.get("status", None)
    if status not in STATUS_VALUES:
        status = "complete" if not missing_fields else "partial"
    result["status"] = status

    # 产物复制
    deck = Path(args.deck)
    if deck.exists():
        dest = out_dir / ("deck_final.pptx" if deck.suffix.lower() == ".pptx" else deck.name)
        if dest.resolve() != deck.resolve():
            shutil.copy2(deck, dest)
        result["deck"] = dest.name
    else:
        missing_files.append(str(deck))

    previews = []
    if args.previews and Path(args.previews).exists():
        pdir = Path(args.previews)
        pdest = out_dir / "previews"
        pdest.mkdir(exist_ok=True)
        n = 0
        for f in sorted(pdir.iterdir()):
            if f.is_file() and f.suffix.lower() in (".png", ".pdf"):
                dst_f = pdest / f.name
                if f.resolve() != dst_f.resolve():
                    shutil.copy2(f, dst_f)
                previews.append("previews/" + f.name)
                n += 1
                if n >= 60:
                    break
    result["previews"] = previews

    copied = {}
    for name, src in (("evidence_map.json", args.evidence), ("verify_report.json", args.verify),
                      ("change_log.json", args.change_log), ("facts.json", args.facts),
                      ("plan.json", args.plan), ("template_profile.json", args.profile),
                      ("export_check.json", args.export_check), ("run_log.jsonl", args.run_log)):
        if src and Path(src).exists():
            dst_p = out_dir / name
            if Path(src).resolve() != dst_p.resolve():
                shutil.copy2(src, dst_p)
            copied[name] = True
    diff_files = []
    for d in args.diff or []:
        if d and Path(d).exists():
            shutil.copy2(d, out_dir / Path(d).name)
            diff_files.append(Path(d).name)

    result["evidence_map"] = "evidence_map.json" if evidence else None
    result["verify_report"] = "verify_report.json" if verify else None
    result["export_check"] = "export_check.json" if copied.get("export_check.json") else None
    result["template_profile"] = "template_profile.json" if copied.get("template_profile.json") else None
    result["run_log"] = "run_log.jsonl" if copied.get("run_log.jsonl") else None
    result["diff_files"] = diff_files
    result["change_records"] = change_log if isinstance(change_log, list) else None
    result["sources"] = (evidence or {}).get("source_file")
    result["uncertainty"] = fields.get("uncertainty", []) or []
    result["checks"] = {
        "content": {"passed": not bool(verify.get("critical")),
                    "detail": verify.get("checks"), "critical": verify.get("critical", []),
                    "warnings": (verify.get("warnings") or [])[:10]},
    }
    if args.export_check and Path(args.export_check).exists():
        ec = load_json(args.export_check) or {}
        result["checks"]["template_export"] = {
            "status": ec.get("status"),
            "template_integrity_ok": (ec.get("checks", {}).get("template_integrity", {}) or {}).get("ok"),
            "render_status": (ec.get("checks", {}).get("render", {}) or {}).get("status"),
            "critical": ec.get("critical", []),
            "warnings": (ec.get("warnings") or [])[:10],
        }

    if missing_fields:
        result["missing_fields"] = missing_fields
        result["missing_hints"] = missing_hints
        if result["status"] != "failed":
            result["status"] = "partial"
    if missing_files:
        result["missing_files"] = missing_files
        result["status"] = "failed"

    out_json = out_dir / "result.json"
    out_json.write_text(json.dumps(result, ensure_ascii=False, indent=1), encoding="utf-8")
    print("OK status=%s case_id=%s contract_fields=%d missing_fields=%d missing_files=%d previews=%d" % (
        result["status"], result["case_id"], len(contract_fields), len(missing_fields),
        len(missing_files), len(previews)))
    for h in missing_hints:
        print("MISSING_HINT", h)
    for m in missing_files:
        print("MISSING_FILE", m)
    print(str(out_json))
    sys.exit(0 if not (missing_fields or missing_files) and result["status"] != "failed" else 1)


if __name__ == "__main__":
    main()
