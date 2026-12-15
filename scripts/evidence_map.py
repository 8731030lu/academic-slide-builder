#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""evidence_map.py — 从 plan.json + facts.json 生成页级证据映射 evidence_map.json。

用法:
    python3 evidence_map.py --plan PLAN.json --facts FACTS.json --out-dir DIR

输出 DIR/evidence_map.json:
    {slides: [{slide, role, title, claim, bullets_count, figures:[{ref, source, image, caption}],
               sources:[...], numbers_used:[...], notes_present}], unresolved:[...]}
证据定位采用 source.json 的 "P页:L行" 键或 facts 中的 source 字段；无法解析的引用
列入 unresolved（如实上报，不编造定位）。
"""
import argparse
import json
import re
from pathlib import Path

LOC_RE = re.compile(r"P(\d+)(?::L(\d+))?", re.IGNORECASE)


def resolve_loc(ref, source):
    """ref 形如 'P5:L12-14' 或 'P5'。返回规范化 {page, line, ok, text_excerpt}。"""
    m = LOC_RE.search(ref or "")
    if not m:
        return dict(raw=ref, ok=False)
    page = int(m.group(1))
    line = int(m.group(2)) if m.group(2) else None
    ok = False
    excerpt = None
    if source and 1 <= page <= len(source.get("pages", [])):
        pg = source["pages"][page - 1]
        ok = True
        if line is not None and 1 <= line <= len(pg.get("lines", [])):
            excerpt = pg["lines"][line - 1]["text"][:160]
        elif pg.get("lines"):
            excerpt = pg["lines"][0]["text"][:160]
    return dict(raw=ref, page=page, line=line, ok=ok, text_excerpt=excerpt)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--plan", required=True)
    ap.add_argument("--facts", required=True)
    ap.add_argument("--source")
    ap.add_argument("--out-dir", required=True)
    args = ap.parse_args()

    plan = json.loads(Path(args.plan).read_text(encoding="utf-8-sig"))
    facts = json.loads(Path(args.facts).read_text(encoding="utf-8-sig"))
    source = None
    if args.source and Path(args.source).exists():
        source = json.loads(Path(args.source).read_text(encoding="utf-8-sig"))

    fig_index = {f.get("id"): f for f in facts.get("figures", [])}
    num_index = {n.get("text"): n for n in facts.get("numbers", [])}

    slides, unresolved = [], []
    if plan.get("mode") == "adapt":
        # 修改模式：只对发生编辑的页生成证据映射（edit 可携带 evidence/numbers/figure_refs）
        for e in plan.get("edits", []):
            sources = [resolve_loc(r, source) for r in (e.get("evidence") or [])]
            unresolved += [x["raw"] for x in sources if not x.get("ok")]
            numbers_used = []
            for n in e.get("numbers") or []:
                rec = num_index.get(n)
                numbers_used.append(dict(text=n, source=(rec or {}).get("source"),
                                         quote=(rec or {}).get("quote"), resolved=rec is not None))
                if rec is None:
                    unresolved.append("number not in facts: %s (edit slide %d)" % (n, e.get("slide", 0)))
            slides.append(dict(
                slide=e.get("slide"), role="edit", kind="edit",
                title=", ".join(a.get("type", "") for a in e.get("actions", [])),
                claim=None, bullets_count=len(e.get("actions", [])),
                figures=[], sources=[dict(raw=x["raw"], page=x.get("page"), line=x.get("line"),
                                          ok=x.get("ok"), excerpt=x.get("text_excerpt")) for x in sources],
                numbers_used=numbers_used, notes_present=None,
            ))
    else:
        for i, s in enumerate(plan.get("slides", [])):
            sources = [resolve_loc(r, source) for r in (s.get("evidence") or [])]
            unresolved += [x["raw"] for x in sources if not x.get("ok")]
            figs = []
            for fr in s.get("figure_refs") or []:
                fig = fig_index.get(fr)
                figs.append(dict(ref=fr,
                                 source=(fig or {}).get("source"),
                                 image=(fig or {}).get("image"),
                                 caption_verbatim=(fig or {}).get("caption_verbatim"),
                                 resolved=fig is not None))
                if fig is None:
                    unresolved.append("fig ref not in facts: %s (slide %d)" % (fr, i + 1))
            numbers_used = []
            for n in s.get("numbers") or []:
                rec = num_index.get(n)
                numbers_used.append(dict(text=n, source=(rec or {}).get("source"),
                                         quote=(rec or {}).get("quote"), resolved=rec is not None))
                if rec is None:
                    unresolved.append("number not in facts: %s (slide %d)" % (n, i + 1))
            slides.append(dict(
                slide=i + 1,
                role=s.get("role"),
                kind=s.get("kind"),
                title=s.get("title"),
                claim=s.get("claim"),
                bullets_count=len(s.get("bullets") or []),
                figures=figs,
                sources=[dict(raw=x["raw"], page=x.get("page"), line=x.get("line"),
                              ok=x.get("ok"), excerpt=x.get("text_excerpt")) for x in sources],
                numbers_used=numbers_used,
                notes_present=bool(s.get("notes")),
            ))

    out = dict(slides=slides, unresolved=unresolved,
               paper_title=facts.get("title"), source_file=(source or {}).get("pdf"))
    out_path = Path(args.out_dir) / "evidence_map.json"
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(out, ensure_ascii=False, indent=1), encoding="utf-8")
    print("OK slides=%d unresolved=%d" % (len(slides), len(unresolved)))
    for u in unresolved:
        print("UNRESOLVED", u)
    print(str(out_path))


if __name__ == "__main__":
    main()
