#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""finalize.py — 汇总全部产物到 /app/output，写出 result.json（含 case_id 与
output_contract 全部字段）。

用法:
    python3 finalize.py --case /input/case.json --result-fields RESULT_FIELDS.json
        --deck deck_final.pptx --evidence evidence_map.json --verify verify_report.json
        --change-log change_log.json --out-dir /app/output [--previews DIR] [--facts F] [--plan P]

行为:
  - 从 case.json 读取 case_id（case_id/id/caseId 键）与 output_contract；
  - result_fields.json 由 Agent 按 contract 字段逐一填写（文件路径/字符串/数值）；
  - 脚本校验字段齐全与文件存在，合并标准字段（status/checks/sources/uncertainty/
    change_records/artifacts），缺失字段如实写入 missing_fields；
  - 复制 deck、预览、日志等到 out-dir（幂等）。
退出码: 0 成功; 1 缺字段或文件缺失（result.json 仍会写出，status 标记 partial）。
"""
import argparse
import json
import shutil
from pathlib import Path

STATUS_VALUES = ("complete", "partial", "failed")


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
    for k in ("case_id", "caseId", "id"):
        if k in case and isinstance(case[k], (str, int)):
            return str(case[k])
    return None


def find_contract(case):
    if not isinstance(case, dict):
        return None
    for k in ("output_contract", "contract", "outputs", "result_schema"):
        if k in case:
            return case[k]
    return None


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

    missing_files, missing_fields = [], []
    result = {"case_id": case_id or "unknown"}

    # contract 字段
    if isinstance(contract, dict):
        for k in contract:
            v = fields.get(k, None)
            if v is None:
                missing_fields.append(k)
            else:
                result[k] = v
    # 标准字段
    for k in ("status",):
        if k in fields:
            result[k] = fields[k] if fields[k] in STATUS_VALUES else "partial"
    result.setdefault("status", "complete" if not missing_fields else "partial")

    # 复制与登记产物
    deck = Path(args.deck)
    if deck.exists():
        dest = out_dir / ("deck_final.pptx" if deck.suffix.lower() in (".pptx",) else deck.name)
        if dest.resolve() != deck.resolve():
            shutil.copy2(deck, dest)
        result["deck"] = dest.name
    else:
        missing_files.append(str(deck))
        result["status"] = "failed"

    previews = []
    if args.previews and Path(args.previews).exists():
        pdir = Path(args.previews)
        pdest = out_dir / "previews"
        pdest.mkdir(exist_ok=True)
        for f in sorted(pdir.iterdir()):
            if f.is_file() and f.suffix.lower() in (".png", ".pdf"):
                shutil.copy2(f, pdest / f.name)
                previews.append("previews/" + f.name)
    result["previews"] = previews

    for name, src in (("evidence_map.json", args.evidence), ("verify_report.json", args.verify),
                      ("change_log.json", args.change_log), ("facts.json", args.facts),
                      ("plan.json", args.plan)):
        if src:
            sp = Path(src)
            if sp.exists():
                shutil.copy2(sp, out_dir / name)
    result["evidence_map"] = "evidence_map.json" if evidence else None
    result["verify_report"] = "verify_report.json" if verify else None
    result["change_records"] = change_log if isinstance(change_log, list) else None
    result["sources"] = (evidence or {}).get("source_file")
    result["uncertainty"] = fields.get("uncertainty", []) or []
    render_status = "skipped"
    if verify.get("render"):
        render_status = verify["render"].get("status", "skipped")
    result["checks"] = [
        dict(name="numbers_verbatim", passed=not bool(verify.get("critical")),
             detail=verify.get("checks")),
        dict(name="render", status=render_status,
             detail=verify.get("render")),
    ]
    if missing_fields:
        result["missing_fields"] = missing_fields
        result["status"] = "partial" if result["status"] != "failed" else result["status"]
    if missing_files:
        result["missing_files"] = missing_files
        result["status"] = "failed"

    out_json = out_dir / "result.json"
    out_json.write_text(json.dumps(result, ensure_ascii=False, indent=1), encoding="utf-8")
    print("OK status=%s case_id=%s contract_fields=%d missing_fields=%d missing_files=%d"
          % (result["status"], result["case_id"], len(contract or {}), len(missing_fields), len(missing_files)))
    for m in missing_fields:
        print("MISSING_FIELD", m)
    for m in missing_files:
        print("MISSING_FILE", m)
    print(str(out_json))
    sys_exit = 0 if not (missing_fields or missing_files) else 1
    import sys
    sys.exit(sys_exit)


if __name__ == "__main__":
    main()
