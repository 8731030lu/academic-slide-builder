#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""stage_log.py — 向 run_log.jsonl 追加一条阶段记录（运行日志）。

用法:
    python3 stage_log.py --log work/run_log.jsonl --stage p4_build --status ok \
        --detail "deck_v1 8 slides engine=python-pptx"
    python3 stage_log.py --log work/run_log.jsonl --stage p5_verify_export --status skipped \
        --detail "no soffice in PATH; PDF via platform office-renderer not provided"
"""
import argparse
import json
from datetime import datetime, timezone
from pathlib import Path


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--log", required=True)
    ap.add_argument("--stage", required=True)
    ap.add_argument("--status", default="ok", choices=["ok", "failed", "skipped", "warning"])
    ap.add_argument("--detail", default="")
    args = ap.parse_args()
    p = Path(args.log)
    p.parent.mkdir(parents=True, exist_ok=True)
    rec = {"time": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
           "stage": args.stage, "status": args.status, "detail": args.detail}
    with open(p, "a", encoding="utf-8") as f:
        f.write(json.dumps(rec, ensure_ascii=False) + "\n")
    print("LOGGED %s %s" % (args.stage, args.status))


if __name__ == "__main__":
    main()
