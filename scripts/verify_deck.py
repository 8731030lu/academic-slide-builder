#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""verify_deck.py — 对生成的 deck 做结构/数字/渲染三层复核，产出 verify_report.json。

用法:
    python3 verify_deck.py --deck DECK.pptx --plan PLAN.json
        [--facts FACTS.json] [--source SOURCE.json] [--out-dir DIR] [--render] [--render-dpi 110]

检查项:
  结构: 可打开、页数、标题/正文/备注/图片存在性、max_slides 约束。
  plan 覆盖: plan 每页的 title/bullets/caption 必须出现在对应 deck 页文本中（防静默丢内容），缺失记 CRITICAL。
  数字: 页面内容中的数字 token 必须逐字出现在 source 全文或 facts 数字表中
        （空白归一化后），否则 FAIL——防止编造或按印象取整；plan.allowed_extra_numbers
        可放行由案例约束推导的非论文数字（须在 plan 中说明）。
  图注: caption 必须能在 source 全文中找到（归一化包含），否则 WARN。
  溢出: 基于占位符/文本框尺寸与字号估算文本溢出，输出告警清单。
  渲染: soffice->pdf, pdftoppm->png；核对 PDF 页数==slide 数（--render 显式开启，
        渲染器缺失时如实记录 skipped，不计失败）。
退出码: 0 全部通过; 1 关键项失败; 2 无法打开。
兼容 Python 3.7+。
"""
import argparse
import json
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
A = "{%s}" % A_NS
P = "{%s}" % P_NS
PT_TO_EMU = 12700

NUM_RE = re.compile(r"-?\d{1,3}(?:,\d{3})+|-?\d+\.\d+|-?\d+%|-?\d+(?:[eE][+-]?\d+)?(?=%|%|\s|$|[^\d])")


def norm(s):
    s = (s or "").replace("\u2212", "-").replace("\u2013", "-").replace("\u2014", "-")
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def _is_cjk_char(c):
    return "\u4e00" <= c <= "\u9fff" or "\u3400" <= c <= "\u4dbf"


def collect_texts_stdlib(deck_path):
    """纯 zip+xml 提取每页文本与文本框几何（后备，无 python-pptx 时）。"""
    slides = []
    with zipfile.ZipFile(deck_path) as zf:
        names = [n for n in zf.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)]
        names.sort(key=lambda n: int(re.search(r"(\d+)", n).group(1)))
        for n in names:
            root = ET.fromstring(zf.read(n))
            texts, boxes = [], []
            for sp in root.iter(P + "sp"):
                tx = sp.find(P + "txBody")
                if tx is None:
                    continue
                t = "".join(el.text or "" for el in tx.iter(A + "t"))
                xfrm = sp.find(P + "spPr/" + A + "xfrm")
                box = None
                if xfrm is not None:
                    off, ext = xfrm.find(A + "off"), xfrm.find(A + "ext")
                    if off is not None and ext is not None:
                        box = dict(w=int(ext.get("cx")), h=int(ext.get("cy")),
                                   x=int(off.get("x")), y=int(off.get("y")))
                if t.strip():
                    texts.append(t)
                    boxes.append(box)
            # 表格（p:graphicFrame/a:tbl）：单元格文本也纳入数字/图注核对
            for gf in root.iter(P + "graphicFrame"):
                tbl = gf.find(A + "graphic/" + A + "graphicData/" + A + "tbl")
                if tbl is None:
                    continue
                t = " ".join("".join(el.text or "" for el in tr.iter(A + "t"))
                             for tr in tbl.findall(A + "tr"))
                box = None
                xfrm = gf.find(P + "xfrm")
                if xfrm is not None:
                    off, ext = xfrm.find(A + "off"), xfrm.find(A + "ext")
                    if off is not None and ext is not None:
                        box = dict(w=int(ext.get("cx")), h=int(ext.get("cy")),
                                   x=int(off.get("x")), y=int(off.get("y")))
                if t.strip():
                    texts.append(t)
                    boxes.append(dict(box, kind="table") if box else None)
            # 备注
            notes = ""
            m = re.match(r"ppt/slides/slide(\d+)\.xml$", n)
            ns = "ppt/notesSlides/notesSlide%s.xml" % m.group(1)
            if ns in zf.namelist():
                nroot = ET.fromstring(zf.read(ns))
                notes = "".join(el.text or "" for el in nroot.iter(A + "t"))
            slides.append(dict(texts=texts, boxes=boxes, notes=notes))
    return slides


def _ph_lvl1_sz(ph_el):
    """取占位符 txBody/lstStyle/lvl1pPr/defRPr@sz（pt）；无则 None。"""
    try:
        from pptx.oxml.ns import qn
        lst = ph_el.find(qn("p:txBody") + "/" + qn("a:lstStyle"))
        if lst is None:
            return None
        for child in list(lst):
            if child.tag == qn("a:lvl1pPr"):
                d = child.find(qn("a:defRPr"))
                if d is not None and d.get("sz"):
                    return float(int(d.get("sz"))) / 100.0
    except Exception:  # noqa: BLE001
        pass
    return None


def _slide_body_pt(slide):
    """该页正文占位符实际继承的 lvl1 字号（pt）：slide 自身 → layout 同 idx 占位符 → layout 任一 body/obj → None。"""
    try:
        body_ph = None
        phs = list(slide.shapes.placeholders)
        for ph in phs:
            try:
                t = int(ph.placeholder_format.type)
            except Exception:  # noqa: BLE001
                continue
            if t in (2, 7) and (ph.placeholder_format.idx or 0) == 1:
                body_ph = ph
                break
        if body_ph is None:
            for ph in phs:
                try:
                    t = int(ph.placeholder_format.type)
                except Exception:  # noqa: BLE001
                    continue
                if t in (2, 7):
                    body_ph = ph
                    break
        key = None
        if body_ph is not None:
            sz = _ph_lvl1_sz(body_ph._element)
            if sz:
                return sz
            key = (int(body_ph.placeholder_format.type), body_ph.placeholder_format.idx)
        lphs = list(slide.slide_layout.placeholders)
        for lph in lphs:
            try:
                lt, li = int(lph.placeholder_format.type), lph.placeholder_format.idx
            except Exception:  # noqa: BLE001
                continue
            if key is not None and (lt, li) == key:
                sz = _ph_lvl1_sz(lph._element)
                if sz:
                    return sz
        for lph in lphs:
            try:
                lt = int(lph.placeholder_format.type)
            except Exception:  # noqa: BLE001
                continue
            if lt in (2, 7):
                sz = _ph_lvl1_sz(lph._element)
                if sz:
                    return sz
    except Exception:  # noqa: BLE001
        pass
    return None


def _shape_pt(sh):
    """文本框内首个显式 run 字号（pt）；无则 None（继承模板）。"""
    try:
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                if r.font.size is not None:
                    return float(r.font.size.pt)
    except Exception:  # noqa: BLE001
        pass
    return None


def collect_texts_pptx(deck_path):
    from pptx import Presentation
    prs = Presentation(str(deck_path))
    slides = []
    for s in prs.slides:
        texts, boxes = [], []
        for sh in s.shapes:
            if getattr(sh, "has_table", False):
                try:
                    rows = []
                    for row in sh.table.rows:
                        rows.append(" ".join(c.text for c in row.cells))
                    t = " ".join(rows)
                except Exception:  # noqa: BLE001
                    t = ""
                if t.strip():
                    texts.append(t)
                    boxes.append(dict(w=int(sh.width or 0), h=int(sh.height or 0), sz_pt=None, kind="table"))
                continue
            if sh.has_text_frame:
                t = sh.text_frame.text
                if t.strip():
                    texts.append(t)
                    boxes.append(dict(w=int(sh.width or 0), h=int(sh.height or 0), sz_pt=_shape_pt(sh)))
        notes = ""
        try:
            notes = s.notes_slide.notes_text_frame.text or ""
        except Exception:  # noqa: BLE001
            pass
        slides.append(dict(texts=texts, boxes=boxes, notes=notes, body_pt=_slide_body_pt(s)))
    return slides


def est_overflow(box, text, font_pt):
    if not box or not box.get("w"):
        return None
    sys.path.insert(0, str(Path(__file__).resolve().parent))  # 与 build 同目录
    from build_deck import units, est_lines  # noqa: F401  与 build 同一度量
    cap = max(1, int(box["w"] / (0.52 * font_pt * PT_TO_EMU)))
    lines = sum(max(1, -(-units(seg) // cap)) for seg in text.split("\n"))
    need = lines * font_pt * 1.25 * PT_TO_EMU
    return need > box["h"], lines, need


def _master_sizes(template_path):
    """读模板 master txStyles 的 title/body 一级字号（pt）；失败返回 None。"""
    try:
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        from build_deck import read_master_font_sizes
        return read_master_font_sizes(template_path)
    except Exception:  # noqa: BLE001
        return None


def estimate_font_sizes(plan, profile=None):
    """估算实际渲染字号：有模板且未 override 时继承 master txStyles（正文 32pt/标题 44pt 等），
    否则用 plan.font。返回 {body_pt, title_pt, source, template}。"""
    font = plan.get("font", {}) or {}
    try:
        body = float(font.get("size_body", 18) or 18)
    except Exception:  # noqa: BLE001
        body = 18.0
    try:
        title = float(font.get("size_title", 28) or 28)
    except Exception:  # noqa: BLE001
        title = 28.0
    src = "plan.font"
    tpl = (plan.get("template") or {}).get("path")
    if not tpl and profile:
        tpl = profile.get("source")
    has_template = bool(tpl and Path(tpl).exists())
    if has_template and not font.get("override_template", False):
        ms = _master_sizes(tpl)
        if ms:
            if ms.get("body_pt"):
                body = float(ms["body_pt"])
                src = "template_master_txStyles"
            if ms.get("title_pt"):
                title = float(ms["title_pt"])
    elif has_template and font.get("override_template", False):
        src = "plan.font(override_template)"
    return {"body_pt": body, "title_pt": title, "source": src,
            "template": str(tpl) if has_template else None}


def render_check(deck_path, out_dir, dpi):
    """soffice -> pdf; pdftoppm -> png。返回 dict。"""
    res = dict(attempted=True)
    exe = None
    try:
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        from verify_export import find_soffice
        exe = find_soffice()
    except Exception:  # noqa: BLE001
        exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        res.update(status="skipped", reason="no soffice/libreoffice in PATH (see verify_export.py --pdf)")
        return res
    pdf_dir = Path(out_dir) / "pdf"
    pdf_dir.mkdir(parents=True, exist_ok=True)
    try:
        subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", str(pdf_dir), str(deck_path)],
                       check=True, capture_output=True, timeout=180)
    except Exception as e:  # noqa: BLE001
        res.update(status="failed", reason="convert failed: %s" % e)
        return res
    pdf = pdf_dir / (Path(deck_path).stem + ".pdf")
    if not pdf.exists():
        res.update(status="failed", reason="pdf not produced")
        return res
    res["pdf"] = str(pdf)
    ppm = shutil.which("pdftoppm")
    if not ppm:
        res.update(status="partial", reason="pdf ok, no pdftoppm for png")
        return res
    png_dir = Path(out_dir) / "slides"
    png_dir.mkdir(parents=True, exist_ok=True)
    try:
        subprocess.run([ppm, "-png", "-r", str(dpi), str(pdf), str(png_dir / "slide")],
                       check=True, capture_output=True, timeout=180)
    except Exception as e:  # noqa: BLE001
        res.update(status="partial", reason="pdftoppm failed: %s" % e)
        return res
    pngs = sorted(png_dir.glob("slide-*.png"))
    res["pngs"] = [str(p) for p in pngs]
    res["pdf_pages"] = _pdf_page_count(pdf)
    res.update(status="ok", png_count=len(pngs))
    return res


def _pdf_page_count(pdf):
    try:
        out = subprocess.run(["pdfinfo", str(pdf)], capture_output=True, text=True,
                             encoding="utf-8", errors="replace", timeout=60)
        for line in (out.stdout or "").splitlines():
            if line.startswith("Pages:"):
                return int(line.split(":")[1])
    except Exception:  # noqa: BLE001
        pass
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--deck", required=True)
    ap.add_argument("--plan", required=True)
    ap.add_argument("--facts")
    ap.add_argument("--source")
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--profile", default=None, help="template_profile.json（提供模板路径）")
    ap.add_argument("--render", action="store_true")
    ap.add_argument("--render-dpi", type=int, default=110)
    args = ap.parse_args()

    deck = Path(args.deck)
    plan = json.loads(Path(args.plan).read_text(encoding="utf-8-sig"))
    profile = None
    if args.profile and Path(args.profile).exists():
        profile = json.loads(Path(args.profile).read_text(encoding="utf-8-sig"))
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    report = dict(deck=str(deck), checks=[], critical=[], warnings=[])

    # 1. 打开
    try:
        try:
            slides = collect_texts_pptx(deck)
            opener = "python-pptx"
        except ImportError:
            slides = collect_texts_stdlib(deck)
            opener = "zip-xml"
    except Exception as e:  # noqa: BLE001
        print("FATAL cannot open deck: %s" % e, file=sys.stderr)
        report["critical"].append("cannot open deck: %s" % e)
        out = out_dir / "verify_report.json"
        out.write_text(json.dumps(report, ensure_ascii=False, indent=1), encoding="utf-8")
        sys.exit(2)
    report["opener"] = opener
    report["slide_count"] = len(slides)

    # 2. 结构
    plan_slides = plan.get("slides") or []
    if plan.get("mode") == "adapt":
        plan_slides = []  # adapt 模式页数由起始稿决定（edits 是修改动作，非页数）
    if plan_slides and len(slides) != len(plan_slides):
        report["critical"].append("slide count mismatch: deck=%d plan=%d" % (len(slides), len(plan_slides)))
    max_slides = plan.get("deck_meta", {}).get("max_slides")
    if max_slides and len(slides) > max_slides:
        report["critical"].append("exceeds max_slides=%s" % max_slides)
    for i, s in enumerate(slides):
        if not any(t.strip() for t in s["texts"]):
            report["critical"].append("slide %d has no text" % (i + 1))
        if not s.get("notes", "").strip():
            report["warnings"].append("slide %d has no speaker notes" % (i + 1))
    report["checks"].append(dict(name="structure", slides=len(slides)))

    # 2b. plan -> deck 内容覆盖（防生成时静默丢标题/要点/图注）
    def _squash(t):
        return re.sub(r"\s+", "", norm(t)).lower()

    cov_missing = []
    if plan_slides:
        for i, ps in enumerate(plan_slides):
            if i >= len(slides):
                break
            stext = _squash(" ".join(slides[i].get("texts") or []))
            t = ps.get("title")
            if t and _squash(str(t)) not in stext:
                cov_missing.append(dict(slide=i + 1, what="title", text=str(t)[:80]))
            for b in (ps.get("bullets") or []):
                if isinstance(b, dict):
                    bt = b.get("text", "")
                elif isinstance(b, (list, tuple)) and len(b) > 1:
                    bt = b[1]
                else:
                    bt = b
                if bt and _squash(str(bt)) not in stext:
                    cov_missing.append(dict(slide=i + 1, what="bullet", text=str(bt)[:80]))
            cap = ps.get("caption")
            if cap and _squash(str(cap)) not in stext:
                cov_missing.append(dict(slide=i + 1, what="caption", text=str(cap)[:80]))
    report["checks"].append(dict(name="plan_coverage", missing=len(cov_missing)))
    if cov_missing:
        report["critical"].append("plan content missing on slides: %d (title/bullet/caption not found in deck text)"
                                  % len(cov_missing))
        report["plan_coverage_missing"] = cov_missing[:20]

    # 3. 数字核对
    source_text = None
    if args.source and Path(args.source).exists():
        src = json.loads(Path(args.source).read_text(encoding="utf-8-sig"))
        source_text = norm(src.get("full_text", ""))
    facts = None
    if args.facts and Path(args.facts).exists():
        facts = json.loads(Path(args.facts).read_text(encoding="utf-8-sig"))
    allowed = set(norm(x) for x in (plan.get("allowed_extra_numbers") or []))
    unmatched = []
    checked_tokens = 0
    for i, s in enumerate(slides):
        for t in s["texts"]:
            for m in NUM_RE.finditer(t):
                tok = norm(m.group(0))
                checked_tokens += 1
                ok = False
                if source_text and tok in source_text:
                    ok = True
                if facts and not ok:
                    for num in facts.get("numbers", []):
                        if tok in norm(num.get("text", "")) or tok in norm(num.get("quote", "")):
                            ok = True
                            break
                if not ok and tok in allowed:
                    ok = True
                if not ok:
                    unmatched.append(dict(slide=i + 1, token=tok, context=t[:120]))
    report["checks"].append(dict(name="numbers", checked=checked_tokens, unmatched=len(unmatched)))
    if unmatched:
        report["critical"].append("unmatched numbers (not verbatim in source/facts): %d" % len(unmatched))
        report["unmatched_numbers"] = unmatched[:20]

    # 4. 图注核对（图注通常较长；页标题短文本不算图注）
    cap_issues = []
    for i, s in enumerate(slides):
        for t in s["texts"]:
            if len(t) > 60 and re.search(r"(Fig\.|Figure|图)\s*\d", t, re.IGNORECASE):
                if source_text and norm(t) not in source_text:
                    cap_issues.append(dict(slide=i + 1, caption=t[:120]))
    if cap_issues:
        report["warnings"].append("captions not verbatim in source: %d" % len(cap_issues))
        report["caption_issues"] = cap_issues[:10]

    # 5. 溢出估算（图注小字号文本框由 build 动态定高，跳过；字号取模板逐版式继承后的实际字号）
    overflow = []
    sizes = estimate_font_sizes(plan, profile)
    font_pt = sizes["body_pt"]
    use_layout = sizes["source"] == "template_master_txStyles"
    report["font_estimate"] = sizes
    for i, s in enumerate(slides):
        slide_pt = font_pt
        if use_layout and s.get("body_pt"):
            slide_pt = s["body_pt"]
        for t, b in zip(s["texts"], s["boxes"]):
            if len(t) < 12:
                continue
            if b and b.get("h", 0) < int(1.2 * 914400):
                continue
            if re.match(r"^(Fig\.|Figure|图)\s*\d", t.strip()):
                continue
            if (b or {}).get("kind") == "table":
                continue
            pt = (b or {}).get("sz_pt") or slide_pt  # build 的 fit 回退会写显式 run 字号，优先采用
            res = est_overflow(b, t, pt)
            if res and res[0]:
                overflow.append(dict(slide=i + 1, text=t[:80], est_lines=res[1], font_pt=pt))
    if overflow:
        report["warnings"].append("possible text overflow: %d" % len(overflow))
        report["overflow"] = overflow[:10]

    # 5b. 内容质量检查（提示性，不改变 passed）：要点密度、讲稿时长、叙事要素覆盖、图表引用
    quality = dict(bullets_over=[], notes_short=[], notes_long=[], notes_seconds=[],
                   kinds_present=[], kinds_missing=[], figure_refs_unknown=[], figure_order_unusual=[],
                   table_with_bullets=[])
    kinds_present = set()
    figs_by_id = {}
    if facts:
        figs_by_id = {f.get("id"): f for f in (facts.get("figures") or []) if f.get("id")}
    fig_seq = []
    for i, s in enumerate(slides):
        ps = plan_slides[i] if i < len(plan_slides) else {}
        kind = ps.get("kind") or ps.get("role")
        if kind:
            kinds_present.add(kind)
        bullets = ps.get("bullets") or []
        if len(bullets) > 4:
            quality["bullets_over"].append(dict(slide=i + 1, count=len(bullets), why="too many bullets"))
        for b in bullets:
            if isinstance(b, dict):
                txt = str(b.get("text", ""))
            elif isinstance(b, (list, tuple)) and len(b) > 1:
                txt = str(b[1])
            else:
                txt = str(b)
            txt = txt.strip()
            if not txt:
                continue
            n_cjk = sum(1 for c in txt if _is_cjk_char(c))
            if n_cjk >= max(3, len(txt) * 0.3):
                length, limit = n_cjk, 25
            else:
                length, limit = len(txt.split()), 15
            if length > limit:
                quality["bullets_over"].append(dict(slide=i + 1, text=txt[:60], length=length, limit=limit))
        notes = (s.get("notes") or "").strip()
        if notes:
            n_cjk = sum(1 for c in notes if _is_cjk_char(c))
            if n_cjk >= max(3, len(notes) * 0.3):
                words, rate = n_cjk, 3.5
            else:
                words, rate = len(notes.split()), 2.4
            sec = round(words / rate, 1)
            quality["notes_seconds"].append(dict(slide=i + 1, seconds=sec, words=words))
            if words < 12:
                quality["notes_short"].append(dict(slide=i + 1, words=words))
            elif sec > 150:
                quality["notes_long"].append(dict(slide=i + 1, seconds=sec))
        if ps.get("table") and bullets:
            quality["table_with_bullets"].append(i + 1)
        for ref in (ps.get("figure_refs") or []):
            if facts and ref not in figs_by_id:
                quality["figure_refs_unknown"].append(dict(slide=i + 1, ref=ref))
            if ref in figs_by_id:
                m = re.search(r"(\d+)", str(figs_by_id[ref].get("paper_label") or ref))
                if m:
                    fig_seq.append((i + 1, int(m.group(1)), ref))
    quality["kinds_present"] = sorted(kinds_present)
    if len(slides) >= 5 and plan_slides and plan.get("mode") != "adapt":
        missing = [k for k in ("cover", "method", "result", "limit", "takeaway") if k not in kinds_present]
        if missing:
            quality["kinds_missing"] = missing
    nums = [x[1] for x in fig_seq]
    if any(nums[k] > nums[k + 1] for k in range(len(nums) - 1)):
        quality["figure_order_unusual"] = [dict(slide=s, figure_no=n, ref=r) for s, n, r in fig_seq]
    if quality["bullets_over"]:
        report["warnings"].append("content: bullet density over guideline (<=4 bullets, <=25 CJK chars / <=15 words): %d"
                                  % len(quality["bullets_over"]))
    if quality["notes_short"]:
        report["warnings"].append("content: %d slide(s) have very short speaker notes (<12 words)" % len(quality["notes_short"]))
    if quality["notes_long"]:
        report["warnings"].append("content: %d slide(s) have very long speaker notes (>150s)" % len(quality["notes_long"]))
    if quality["kinds_missing"]:
        report["warnings"].append("content: missing narrative kinds: %s" % ", ".join(quality["kinds_missing"]))
    if quality["figure_refs_unknown"]:
        report["warnings"].append("content: figure_refs not found in facts: %s"
                                  % ", ".join(sorted({x["ref"] for x in quality["figure_refs_unknown"]})))
    if quality["figure_order_unusual"]:
        report["warnings"].append("content: figure references not in ascending paper order")
    if quality["table_with_bullets"]:
        report["warnings"].append("content: slide(s) have both table and bullets (table may overlap body): %s"
                                  % quality["table_with_bullets"])
    report["quality"] = quality

    # 6. 渲染
    if args.render:
        r = render_check(deck, out_dir, args.render_dpi)
        report["render"] = r
        if r.get("status") == "failed":
            report["warnings"].append("render failed: %s" % r.get("reason"))
        if r.get("status") in ("ok", "partial") and r.get("pdf_pages") is not None \
                and r["pdf_pages"] != len(slides):
            report["critical"].append("pdf pages(%s) != slides(%s)" % (r["pdf_pages"], len(slides)))

    # 7. 汇总
    report["passed"] = not report["critical"]
    out = out_dir / "verify_report.json"
    out.write_text(json.dumps(report, ensure_ascii=False, indent=1), encoding="utf-8")
    print("VERIFY passed=%s slides=%d numbers_checked=%d unmatched=%d warnings=%d" % (
        report["passed"], len(slides), checked_tokens, len(unmatched), len(report["warnings"])))
    for c in report["critical"]:
        print("CRITICAL", c)
    for w in report["warnings"][:10]:
        print("WARN", w)
    print(str(out))
    sys.exit(0 if report["passed"] else 1)


if __name__ == "__main__":
    main()
