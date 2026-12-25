#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""render_chart.py — 按 facts.tables[].cells 的真实数据表生成图表 PNG（供 figures[].use="redraw"）。

数据只来自 facts.json 的 tables[].cells（逐字取自原文），不做任何换算/补造：
  cells[0] 视为表头；cells[1:] 为数据行；数值单元格去掉千分位逗号与百分号后转 float。

用法:
    python3 render_chart.py --facts facts.json --table tab2 --out figures/fig_redraw.png
        [--type bar|hbar|line|scatter] [--x 0] [--y 1,2]
        [--title TEXT] [--xlabel TEXT] [--ylabel TEXT] [--font "Arial"]
        [--figsize 8x4.5] [--dpi 200]

输出 PNG，并打印一行 `OK chart ...`；失败退出码 2（表不存在/单元格非数值/无 matplotlib）。
兼容 Python 3.7+。
"""
import argparse
import json
import sys
from pathlib import Path


def parse_num(s):
    t = str(s).strip().replace(",", "").replace("，", "")
    pct = t.endswith("%")
    if pct:
        t = t[:-1]
    try:
        return float(t), pct
    except ValueError:
        return None, pct


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--facts", required=True)
    ap.add_argument("--table", required=True, help="facts.tables[].id")
    ap.add_argument("--out", required=True)
    ap.add_argument("--type", default="bar", choices=["bar", "hbar", "line", "scatter"])
    ap.add_argument("--x", type=int, default=0)
    ap.add_argument("--y", default="1", help="y 列索引（逗号分隔），如 1 或 1,2")
    ap.add_argument("--title", default=None)
    ap.add_argument("--xlabel", default=None)
    ap.add_argument("--ylabel", default=None)
    ap.add_argument("--font", default=None)
    ap.add_argument("--figsize", default="8x4.5")
    ap.add_argument("--dpi", type=int, default=200)
    args = ap.parse_args()

    facts = json.loads(Path(args.facts).read_text(encoding="utf-8-sig"))
    tab = None
    for t in facts.get("tables") or []:
        if t.get("id") == args.table:
            tab = t
            break
    if tab is None:
        print("FATAL table not found in facts.tables: %s" % args.table, file=sys.stderr)
        sys.exit(2)
    cells = tab.get("cells") or []
    if len(cells) < 2:
        print("FATAL table %s has no data rows (need header + >=1 row)" % args.table, file=sys.stderr)
        sys.exit(2)
    header = [str(h) for h in cells[0]]
    rows = cells[1:]
    ncols = max(len(header), max(len(r) for r in rows))
    header += [""] * (ncols - len(header))

    if args.x < 0 or args.x >= ncols:
        print("FATAL --x %d out of range (0..%d)" % (args.x, ncols - 1), file=sys.stderr)
        sys.exit(2)
    ycols = [int(x) for x in str(args.y).split(",") if x.strip() != ""]
    for yc in ycols:
        if yc < 0 or yc >= ncols:
            print("FATAL --y %d out of range (0..%d)" % (yc, ncols - 1), file=sys.stderr)
            sys.exit(2)

    xlabels, any_pct = [], False
    series = {yc: [] for yc in ycols}
    for r in rows:
        row = [str(c) for c in r] + [""] * (ncols - len(r))
        xlabels.append(row[args.x])
        for yc in ycols:
            val, pct = parse_num(row[yc])
            if val is None:
                print("FATAL non-numeric cell in table %s row %s col %d: %r"
                      % (args.table, row[0], yc, row[yc]), file=sys.stderr)
                sys.exit(2)
            any_pct = any_pct or pct
            series[yc].append(val)

    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
    except Exception as e:  # noqa: BLE001
        print("FATAL matplotlib not available: %s" % e, file=sys.stderr)
        sys.exit(2)
    if args.font:
        try:
            plt.rcParams["font.family"] = args.font
        except Exception:  # noqa: BLE001
            pass
    try:
        w, h = [float(x) for x in args.figsize.lower().split("x")]
    except Exception:  # noqa: BLE001
        w, h = 8.0, 4.5
    fig, ax = plt.subplots(figsize=(w, h))
    colors = ["#4F81BD", "#C0504D", "#9BBB59", "#8064A2", "#4BACC6", "#F79646"]
    if args.type == "bar":
        ns = len(ycols)
        width = 0.8 / max(1, ns)
        for k, yc in enumerate(ycols):
            xs = [i + (k - (ns - 1) / 2.0) * width for i in range(len(xlabels))]
            ax.bar(xs, series[yc], width=width,
                   label=header[yc] or ("col%d" % yc), color=colors[k % len(colors)])
        ax.set_xticks(list(range(len(xlabels))))
        ax.set_xticklabels(xlabels)
    elif args.type == "hbar":
        ns = len(ycols)
        height = 0.8 / max(1, ns)
        for k, yc in enumerate(ycols):
            ys = [i + (k - (ns - 1) / 2.0) * height for i in range(len(xlabels))]
            ax.barh(ys, series[yc], height=height,
                    label=header[yc] or ("col%d" % yc), color=colors[k % len(colors)])
        ax.set_yticks(list(range(len(xlabels))))
        ax.set_yticklabels(xlabels)
    elif args.type == "line":
        xs = list(range(len(xlabels)))
        for k, yc in enumerate(ycols):
            ax.plot(xs, series[yc], marker="o", label=header[yc] or ("col%d" % yc),
                    color=colors[k % len(colors)])
        ax.set_xticks(xs)
        ax.set_xticklabels(xlabels)
    else:
        for k, yc in enumerate(ycols):
            ax.scatter(range(len(xlabels)), series[yc], label=header[yc] or ("col%d" % yc),
                       color=colors[k % len(colors)])
        ax.set_xticks(range(len(xlabels)))
        ax.set_xticklabels(xlabels)
    if args.title:
        ax.set_title(args.title)
    if args.xlabel:
        ax.set_xlabel(args.xlabel)
    if args.ylabel:
        ax.set_ylabel(args.ylabel)
    elif any_pct:
        ax.set_ylabel("%")
    if len(ycols) > 1 or any(header[y] for y in ycols):
        ax.legend()
    ax.grid(True, axis="y", alpha=0.3)
    fig.tight_layout()
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out, dpi=args.dpi)
    plt.close(fig)
    print("OK chart %s type=%s table=%s series=%d points=%d" % (
        out, args.type, args.table, len(ycols), len(rows)))
    sys.exit(0)


if __name__ == "__main__":
    main()
