#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""plan_skeleton.py — 从 source.json + case.json 生成 plan_skeleton.json（页序骨架）。

用法:
    python3 plan_skeleton.py --case /input/case.json --source work/source/source.json \
        --out work/plan_skeleton.json [--max-slides N] [--minutes M]

产出（供 Agent 在此基础上填写，不要直接当最终 plan）:
    mode=generate, deck_meta, slides[role/kind/title/claim/bullets/notes/... 占位],
    _meta{page_budget, constraints, sections, candidate_numbers, candidate_figures, hints}
启发式: 章节标题检测、数字候选（带 P页:L行）、图注候选（Fig./Figure/图 N）。
不编造任何论文事实：所有候选均摘自 source.json 原文。兼容 Python 3.7+。
"""
import argparse
import json
import re
from pathlib import Path

NUM_RE = re.compile(r"-?\d{1,3}(?:,\d{3})+|-?\d+\.\d+|-?\d+%|-?\d+(?:[eE][+-]?\d+)?")
FIG_RE = re.compile(r"^\s*(Fig\.?|Figure|图)\s*(\d+)", re.IGNORECASE)
HEAD_EN = re.compile(r"^\s*(\d+(?:\.\d+)*)[\.\s]\s*([A-Z][A-Za-z0-9\- ,:]{2,60})\s*$")
HEAD_WORD = re.compile(r"^\s*(abstract|introduction|background|related work|methods?|methodology|"
                       r"experiments?|results?|discussion|limitations?|conclusions?|future work|references)\b",
                       re.IGNORECASE)
HEAD_ZH = re.compile(r"^\s*(\d+(?:\.\d+)*|[一二三四五六七八九十]+)[\s、.．]+([\u4e00-\u9fffA-Za-z0-9\- ]{2,24})\s*$")
HEAD_ZH_WORD = re.compile(r"^\s*(摘要|引言|绪论|背景|相关工作|方法|实验|结果|讨论|局限|结论|展望|参考文献)\b")


def find_num(obj, keys, depth=0):
    """递归在 case.json 中按 keys 找标量。"""
    if depth > 5:
        return None
    if isinstance(obj, dict):
        for k, v in obj.items():
            if k.lower() in keys and isinstance(v, (int, float, str)):
                try:
                    return v
                except Exception:  # noqa: BLE001
                    pass
        for v in obj.values():
            r = find_num(v, keys, depth + 1)
            if r is not None:
                return r
    elif isinstance(obj, list):
        for v in obj:
            r = find_num(v, keys, depth + 1)
            if r is not None:
                return r
    return None


def classify_section(name):
    n = name.lower()
    if any(w in n for w in ("abstract", "introduction", "background", "related", "摘要", "引言", "绪论", "背景")):
        return "context"
    if any(w in n for w in ("method", "approach", "model", "方法", "模型")):
        return "method"
    if any(w in n for w in ("experiment", "result", "evaluation", "结果", "实验")):
        return "result"
    if any(w in n for w in ("discussion", "limitation", "讨论", "局限")):
        return "limit"
    if any(w in n for w in ("conclusion", "future", "结论", "展望")):
        return "takeaway"
    if any(w in n for w in ("reference", "参考文献")):
        return "skip"
    return "content"


def detect_sections(source):
    """扫描逐行文本，返回 [{name, kind, start_page, start_line, pages:set}]。"""
    sections = []
    cur = None
    for pg in source.get("pages", []):
        pno = pg.get("page")
        for ln in pg.get("lines", []):
            text = (ln.get("text") or "").strip()
            name = None
            if HEAD_ZH.match(text) and HEAD_ZH_WORD.match(text):
                name = text
            elif HEAD_EN.match(text) or (HEAD_WORD.match(text) and len(text) <= 40):
                name = text
            elif HEAD_ZH.match(text) and len(text) <= 24:
                name = text
            if name:
                kind = classify_section(name)
                if kind == "skip":
                    cur = None
                    continue
                cur = {"name": name, "kind": kind, "start_page": pno, "start_line": ln.get("n"),
                       "pages": [pno]}
                sections.append(cur)
            elif cur is not None and pno not in cur["pages"]:
                cur["pages"].append(pno)
    return sections


def candidate_numbers(source, limit=40):
    out = []
    seen = set()
    for pg in source.get("pages", []):
        pno = pg.get("page")
        for ln in pg.get("lines", []):
            text = ln.get("text") or ""
            for m in NUM_RE.finditer(text):
                tok = m.group(0)
                key = (tok, pno)
                if key in seen:
                    continue
                seen.add(key)
                out.append({"text": tok, "source": "P%d:L%d" % (pno, ln.get("n")),
                            "context": text.strip()[:140]})
                if len(out) >= limit:
                    return out
    return out


def candidate_figures(source):
    hits = []
    for pg in source.get("pages", []):
        pno = pg.get("page")
        lines = pg.get("lines", [])
        for i, ln in enumerate(lines):
            text = (ln.get("text") or "").strip()
            m = FIG_RE.match(text)
            if not m:
                continue
            caption = text
            if i + 1 < len(lines) and len(caption) < 60:
                caption = (caption + " " + (lines[i + 1].get("text") or "").strip()).strip()
            caption_like = bool(re.match(r"^\s*(Fig\.?|Figure|图)\s*\d+\s*[\.:：、\-]", text))
            hits.append({"id": "fig%s" % m.group(2), "paper_label": m.group(0).strip(),
                         "caption_verbatim": caption, "source": "P%d:L%d" % (pno, ln.get("n")),
                         "page": pno, "_caption_like": caption_like})
    # 同 id 去重：优先 caption 样式行（"Figure 3." / "图 3."），其次更长
    best = {}
    for h in hits:
        k = h["id"]
        score = (1 if h["_caption_like"] else 0, len(h["caption_verbatim"]))
        if k not in best or score > best[k][0]:
            best[k] = (score, h)
    out = []
    for k in sorted(best, key=lambda x: (len(x), x)):
        h = dict(best[k][1])
        h.pop("_caption_like", None)
        out.append(h)
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--case", required=True)
    ap.add_argument("--source", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--max-slides", type=int, default=None)
    ap.add_argument("--minutes", type=float, default=None)
    args = ap.parse_args()

    case = json.loads(Path(args.case).read_text(encoding="utf-8-sig")) if Path(args.case).exists() else {}
    source = json.loads(Path(args.source).read_text(encoding="utf-8-sig"))
    pages = source.get("pages", [])

    max_slides = args.max_slides or find_num(case, {"max_slides", "slide_limit", "max_pages", "slides_max"})
    try:
        max_slides = int(max_slides) if max_slides not in (None, "") else None
    except Exception:  # noqa: BLE001
        max_slides = None
    minutes = args.minutes or find_num(case, {"total_minutes", "minutes", "duration_minutes"})
    try:
        minutes = float(minutes) if minutes not in (None, "") else None
    except Exception:  # noqa: BLE001
        minutes = None
    audience = find_num(case, {"audience"})
    language = find_num(case, {"language", "lang"})
    if max_slides:
        budget = max_slides
    elif minutes:
        budget = max(6, min(20, int(round(minutes * 0.75))))
    else:
        budget = 10
    budget = max(4, budget)

    sections = detect_sections(source)
    nums = candidate_numbers(source)
    figs = candidate_figures(source)
    title_guess = ""
    if pages and pages[0].get("lines"):
        title_guess = pages[0]["lines"][0].get("text", "").strip()

    def fig_for_pages(pgs):
        return [f["id"] for f in figs if f.get("page") in pgs]

    def nums_for_pages(pgs):
        return [n for n in nums if int(re.search(r"P(\d+)", n["source"]).group(1)) in pgs]

    slides = [{
        "role": "title", "kind": "cover",
        "title": title_guess or "<paper title>", "subtitle": "<authors · venue · audience/time>",
        "notes": "<30-90s opening: question + headline result (verbatim number)>",
        "_hints": {"source_pages": [1]},
    }]
    body_sections = [s for s in sections if s["kind"] != "skip"]
    # 每个章节最多占 1 页；若章节数不足，用通用叙事角色补齐
    generic = ["context", "method", "result", "result", "limit"]
    planned = body_sections[: max(0, budget - 2)]
    used_kinds = [s["kind"] for s in planned]
    for k in generic:
        if len(planned) >= max(0, budget - 2):
            break
        if k not in used_kinds:
            planned.append({"name": "", "kind": k, "start_page": None, "pages": [], "generic": True})
            used_kinds.append(k)

    taken_figs = set()
    for s in planned:
        kind = s["kind"] if s["kind"] != "content" else "result"
        role = "content"
        hint_figs = [f for f in fig_for_pages(set(s["pages"])) if f not in taken_figs]
        if kind == "result" and hint_figs and role == "content":
            role = "picture"
        if hint_figs:
            taken_figs.add(hint_figs[0])
        slides.append({
            "role": role, "kind": kind,
            "title": (s["name"] or "<%s slide title / one-line claim>" % kind)[:90],
            "claim": "", "bullets": [], "notes": "",
            "numbers": [], "figure_refs": hint_figs[:1], "evidence": [],
            "_hints": {"source_pages": s.get("pages", []),
                       "candidate_numbers": nums_for_pages(set(s.get("pages", [])))[:8],
                       "candidate_figure": hint_figs[:1]},
        })
    if len(slides) < budget:
        slides.append({"role": "blank", "kind": "takeaway", "title": "<Conclusions / take-home claim>",
                       "claim": "", "bullets": [], "notes": "",
                       "numbers": [], "figure_refs": [], "evidence": [],
                       "_hints": {"source_pages": [p.get("page") for p in pages[-2:]]}})
    # 裁剪到预算
    slides = slides[:budget]

    skeleton = {
        "mode": "generate",
        "_skeleton": True,
        "deck_meta": {
            "title": title_guess, "audience": audience or "", "language": language or "",
            "total_minutes": minutes, "max_slides": max_slides or budget,
        },
        "font": {"latin": "Arial", "east_asian": "", "size_body": 18, "size_title": 28},
        "allowed_extra_numbers": [],
        "slides": slides,
        "_meta": {
            "page_budget": budget,
            "constraints": {"max_slides": max_slides, "total_minutes": minutes,
                            "audience": audience, "language": language},
            "sections": [{"name": s["name"], "kind": s["kind"], "pages": s.get("pages")} for s in body_sections],
            "candidate_numbers": nums,
            "candidate_figures": figs,
            "embedded_images": source.get("images", []),
            "page_pngs": source.get("page_pngs", []),
            "hints": [
                "按 _meta.sections 修正每页 title/claim；数字只能从 _meta.candidate_numbers 逐字复制进 numbers[]",
                "figure_refs 只能用 _meta.candidate_figures 的 id；caption 逐字",
                "删除本文件中的下划线开头的键不影响 build；最终 plan 去掉 _skeleton/_hints/_meta 亦可",
                "页数不得超过 page_budget；每页必须写 notes（30-90 秒讲稿）与 evidence（P页:L行）",
            ],
        },
    }
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(skeleton, ensure_ascii=False, indent=1), encoding="utf-8")
    print("OK skeleton slides=%d budget=%s sections=%d numbers=%d figures=%d -> %s" % (
        len(slides), budget, len(body_sections), len(nums), len(figs), out))


if __name__ == "__main__":
    main()
