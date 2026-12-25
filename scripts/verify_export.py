#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""verify_export.py — 模板完整性与导出件回检（渲染与检查解耦）。

用法:
    python3 verify_export.py --deck DECK.pptx --out-dir DIR
        [--profile template_profile.json] [--pdf RENDERED.pdf]
        [--no-render] [--render-dpi 110]

检查项:
  1 模板完整性  master/layout/theme 部件 sha256 与 profile 一致；使用的版式 ⊆ 模板；
                页脚/页码/日期占位符在模板版式中保留。
  2 字体        幻灯片显式字体 ⊆ 模板字体/主题字体/声明字体；系统缺失字体告警（不失败）。
  3 图片        形状纵横比与源图一致（容差 0.5%）；形状位于页面边界内。
  4 导出件（需 PDF：--pdf 或本机 soffice）:
                PDF 页数 == 幻灯片数；pdftotext -bbox-layout 词框越界检测；
                PDF 文本 vs pptx 文本逐页字符覆盖率（抓丢字/截断）；逐页 PNG + 拼版预览。
  渲染器发现顺序: --pdf → soffice/libreoffice（PATH → 常见路径 → 环境变量）。
  找不到渲染器时如实 status=skipped 并给出 --pdf 指引。

输出 DIR/export_check.json；退出码: 0 无 critical；1 有 critical；2 输入错误。
兼容 Python 3.7+。
"""
import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile
from collections import Counter
from pathlib import Path
from xml.etree import ElementTree as ET

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
EMU_PER_IN = 914400


def _natural_key(p):
    """按文件名里的数字自然排序（slide-2.png < slide-10.png）。"""
    return [int(x) if x.isdigit() else x.lower() for x in re.split(r"(\d+)", Path(p).name)]


def _copy_png_dir(png_dir_arg, out_dir, render, report, slide_count):
    """把 --png-dir 的逐页 PNG 复制到 <out-dir>/slides，统计页数并生成拼版。"""
    pdir = Path(png_dir_arg)
    if not pdir.exists() or not pdir.is_dir():
        report["warnings"].append("png-dir not found: %s" % pdir)
        return []
    src_pngs = sorted([p for p in pdir.iterdir() if p.is_file() and p.suffix.lower() == ".png"],
                      key=_natural_key)
    png_dir = out_dir / "slides"
    png_dir.mkdir(parents=True, exist_ok=True)
    for i, p in enumerate(src_pngs, 1):
        shutil.copy2(p, png_dir / ("slide-%02d.png" % i if len(src_pngs) > 1 else p.name))
    pngs = sorted(png_dir.glob("*.png"), key=_natural_key)
    render["pngs"] = [str(p) for p in pngs]
    render["png_count"] = len(pngs)
    render["png_source"] = "external(--png-dir)"
    if pngs:
        render["contact_sheet"] = _contact_sheet(pngs, out_dir / "preview_contact.png")
    if len(pngs) != slide_count:
        report["warnings"].append("png previews count(%d) != slides(%d)" % (len(pngs), slide_count))
    return pngs


def sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def deck_part_hashes(deck_path):
    out = {}
    with zipfile.ZipFile(deck_path) as zf:
        for n in zf.namelist():
            if re.match(r"ppt/(slideMasters|slideLayouts|theme)/[^/]+\.xml$", n):
                out[n] = hashlib.sha256(zf.read(n)).hexdigest()
    return out


# ---------------------------------------------------------------- 渲染器发现
def find_soffice():
    for env in ("SOFFICE_PATH", "LIBREOFFICE_PATH"):
        v = os.environ.get(env)
        if v and Path(v).exists():
            return v
    for exe in ("soffice", "libreoffice", "soffice.exe", "libreoffice.exe"):
        w = shutil.which(exe)
        if w:
            return w
    candidates = []
    if os.name == "nt":
        for base in (os.environ.get("ProgramFiles", r"C:\Program Files"),
                     os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")):
            candidates.append(os.path.join(base, "LibreOffice", "program", "soffice.exe"))
            candidates.append(os.path.join(base, "LibreOffice", "program", "soffice.com"))
    candidates += ["/usr/bin/soffice", "/usr/local/bin/soffice", "/snap/bin/libreoffice",
                   "/opt/libreoffice/program/soffice", "/Applications/LibreOffice.app/Contents/MacOS/soffice"]
    for c in candidates:
        if c and Path(c).exists():
            return c
    return None


def convert_to_pdf(deck, out_dir, soffice, timeout=240):
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    try:
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(deck)],
                       check=True, capture_output=True, timeout=timeout)
    except Exception as e:  # noqa: BLE001
        return None, "convert failed: %s" % e
    pdf = out_dir / (Path(deck).stem + ".pdf")
    if not pdf.exists():
        cands = sorted(out_dir.glob("*.pdf"))
        if cands:
            pdf = cands[0]
        else:
            return None, "pdf not produced"
    return pdf, None


# ---------------------------------------------------------------- PDF 解析
def pdf_page_count(pdf):
    try:
        from pypdf import PdfReader
        return len(PdfReader(str(pdf)).pages), "pypdf"
    except Exception:  # noqa: BLE001
        pass
    exe = shutil.which("pdfinfo")
    if exe:
        try:
            out = subprocess.run([exe, str(pdf)], capture_output=True, text=True,
                                 encoding="utf-8", errors="replace", timeout=60)
            for line in (out.stdout or "").splitlines():
                if line.startswith("Pages:"):
                    return int(line.split(":")[1]), "pdfinfo"
        except Exception:  # noqa: BLE001
            pass
    exe = shutil.which("pdftotext")
    if exe:
        try:
            out = subprocess.run([exe, str(pdf), "-"], capture_output=True, text=True,
                                 encoding="utf-8", errors="replace", timeout=120)
            txt = out.stdout or ""
            return len([x for x in txt.split("\f") if x.strip()]) or len(txt.split("\f")), "pdftotext"
        except Exception:  # noqa: BLE001
            pass
    return None, "unavailable"


def pdf_text_pages(pdf):
    exe = shutil.which("pdftotext")
    if not exe:
        return None, "pdftotext missing"
    try:
        out = subprocess.run([exe, "-layout", str(pdf), "-"], capture_output=True, text=True,
                             encoding="utf-8", errors="replace", timeout=180)
    except Exception as e:  # noqa: BLE001
        return None, "pdftotext failed: %s" % e
    if out.returncode != 0 or out.stdout is None:
        return None, "pdftotext rc=%s err=%s" % (out.returncode, (out.stderr or "")[:200])
    pages = out.stdout.split("\f")
    if pages and not pages[-1].strip():
        pages = pages[:-1]
    return pages, None


def pdf_bbox_words(pdf, out_html):
    """pdftotext -bbox-layout → 每页词框。返回 (pages, err)。"""
    exe = shutil.which("pdftotext")
    if not exe:
        return None, "pdftotext missing"
    out_html = Path(out_html)
    out_html.parent.mkdir(parents=True, exist_ok=True)
    try:
        subprocess.run([exe, "-bbox-layout", str(pdf), str(out_html)], check=True,
                       capture_output=True, timeout=180)
        html = out_html.read_text(encoding="utf-8", errors="ignore")
    except Exception as e:  # noqa: BLE001
        return None, "pdftotext bbox failed: %s" % e
    pages = []
    page_split = re.split(r"<page\s+", html)[1:]
    for chunk in page_split:
        m = re.match(r'width="([\d.]+)"\s+height="([\d.]+)"', chunk)
        if not m:
            continue
        w, h = float(m.group(1)), float(m.group(2))
        words = []
        for wm in re.finditer(
                r'<word\s+xMin="([\d.]+)"\s+yMin="([\d.]+)"\s+xMax="([\d.]+)"\s+yMax="([\d.]+)">(.*?)</word>',
                chunk):
            words.append({"x0": float(wm.group(1)), "y0": float(wm.group(2)),
                          "x1": float(wm.group(3)), "y1": float(wm.group(4)),
                          "text": wm.group(5)[:60]})
        pages.append({"width": w, "height": h, "words": words})
    return pages, None


def bbox_overflows(pages, eps=0.5, edge_frac=0.01):
    """对 pdf_bbox_words 的 pages 做越界检测；返回 {words, out_of_page, near_edge_count}。"""
    out = []
    near = 0
    words = 0
    for pi, pg in enumerate(pages, 1):
        w, h = pg["width"], pg["height"]
        mx, my = edge_frac * w, edge_frac * h
        for wd in pg["words"]:
            words += 1
            if (wd["x0"] < -eps or wd["y0"] < -eps or wd["x1"] > w + eps or wd["y1"] > h + eps):
                out.append({"page": pi, "text": wd.get("text", ""),
                            "box": [wd["x0"], wd["y0"], wd["x1"], wd["y1"]],
                            "page_size": [w, h]})
            elif (wd["x0"] < mx or wd["x1"] > w - mx or wd["y0"] < my or wd["y1"] > h - my):
                near += 1
    return {"pages": len(pages), "words": words, "out_of_page": out, "near_edge_count": near}


# ---------------------------------------------------------------- deck 解析
def deck_slide_texts(deck_path):
    """每页的文本（不含备注）与形状文本列表；返回 (slides, opener)。"""
    try:
        from pptx import Presentation
        prs = Presentation(str(deck_path))
        slides = []
        for s in prs.slides:
            texts = []
            for sh in s.shapes:
                if sh.has_text_frame and sh.text_frame.text.strip():
                    texts.append(sh.text_frame.text)
            slides.append({"texts": texts, "text": "\n".join(texts)})
        return slides, "python-pptx"
    except ImportError:
        pass
    slides = []
    with zipfile.ZipFile(deck_path) as zf:
        names = sorted([n for n in zf.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)],
                       key=lambda n: int(re.search(r"(\d+)", n).group(1)))
        for n in names:
            root = ET.fromstring(zf.read(n))
            texts = []
            for sp in root.iter(P + "sp"):
                tx = sp.find(P + "txBody")
                if tx is None:
                    continue
                t = "".join(el.text or "" for el in tx.iter(A + "t")).strip()
                if t:
                    texts.append(t)
            slides.append({"texts": texts, "text": "\n".join(texts)})
    return slides, "zip-xml"


def deck_used_layouts(deck_path):
    names = []
    try:
        from pptx import Presentation
        prs = Presentation(str(deck_path))
        names = [s.slide_layout.name for s in prs.slides]
        return names, "python-pptx"
    except ImportError:
        pass
    with zipfile.ZipFile(deck_path) as zf:
        # layout part -> name
        lname = {}
        for n in zf.namelist():
            if re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", n):
                root = ET.fromstring(zf.read(n))
                cs = root.find(P + "cSld")
                lname[n] = (cs.get("name") if cs is not None else None) or n.rsplit("/", 1)[-1]
        slide_parts = sorted([n for n in zf.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)],
                             key=lambda n: int(re.search(r"(\d+)", n).group(1)))
        for sp in slide_parts:
            rels = sp.replace("slides/", "slides/_rels/") + ".rels"
            if rels not in zf.namelist():
                names.append("")
                continue
            root = ET.fromstring(zf.read(rels))
            lay = ""
            for rel in root.findall("{%s}Relationship" % REL_NS):
                if rel.get("Type", "").endswith("/slideLayout"):
                    tgt = rel.get("Target", "").rsplit("/", 1)[-1]
                    lay = lname.get("ppt/slideLayouts/" + tgt, tgt)
            names.append(lay)
    return names, "zip-xml"


def deck_explicit_fonts(deck_path):
    fonts = set()
    with zipfile.ZipFile(deck_path) as zf:
        for n in zf.namelist():
            if re.match(r"ppt/slides/slide\d+\.xml$", n):
                txt = zf.read(n).decode("utf-8", "ignore")
                for m in re.finditer(r'<a:(?:latin|ea|cs)[^>]*typeface="([^"]+)"', txt):
                    v = m.group(1).strip()
                    if v and not v.startswith("+"):
                        fonts.add(v)
    return sorted(fonts)


def _img_dims(blob):
    if blob[:8] == b"\x89PNG\r\n\x1a\n":
        import struct
        w, h = struct.unpack(">II", blob[16:24])
        return w, h
    if blob[:2] == b"\xff\xd8":
        i = 2
        while i < len(blob) - 9:
            if blob[i] != 0xFF:
                i += 1
                continue
            marker = blob[i + 1]
            if marker in (0xC0, 0xC1, 0xC2):
                h = int.from_bytes(blob[i + 5:i + 7], "big")
                w = int.from_bytes(blob[i + 7:i + 9], "big")
                return w, h
            seglen = int.from_bytes(blob[i + 2:i + 4], "big")
            i += 2 + seglen
    return None, None


def deck_image_checks(deck_path, tol=0.005):
    """图片检查（直接解析 slide XML，含占位符图片）：
       - 显示框纵横比 vs 源图（含 srcRect 裁切后的有效比例），偏差 > tol 视为拉伸；
       - srcRect 非零裁切 → cropped（图片被裁掉）；
       - 几何越出页面 → out_of_bounds；
       - p:pic 无自身 xfrm（依赖版式占位符几何）→ frame_inherited_from_layout（WPS 等渲染器可能不画）。
    返回 (items, note)。"""
    try:
        from pptx import Presentation
    except ImportError:
        return [], "python-pptx missing; image checks skipped"
    prs = Presentation(str(deck_path))
    sw, sh = int(prs.slide_width), int(prs.slide_height)
    items = []
    with zipfile.ZipFile(str(deck_path)) as zf:
        names = set(zf.namelist())
        for i, slide in enumerate(prs.slides, 1):
            part = str(slide.part.partname).lstrip("/")
            if part not in names:
                continue
            rels_name = part.replace("/slides/", "/slides/_rels/") + ".rels"
            rel_map = {}
            if rels_name in names:
                rroot = ET.fromstring(zf.read(rels_name))
                for rel in list(rroot):
                    rel_map[rel.get("Id")] = rel.get("Target")
            root = ET.fromstring(zf.read(part))
            lay_name = None
            try:
                if slide.slide_layout is not None:
                    lay_name = str(slide.slide_layout.part.partname).lstrip("/")
            except Exception:  # noqa: BLE001
                lay_name = None
            for pic in root.iter(P + "pic"):
                nv = pic.find(P + "nvPicPr/" + P + "cNvPr")
                name = nv.get("name") if nv is not None else ""
                blip = pic.find(P + "blipFill/" + A + "blip")
                embed = blip.get(R + "embed") if blip is not None else None
                target = rel_map.get(embed, "")
                media = "ppt/" + target.replace("../", "") if target else ""
                iw = ih = None
                if media in names:
                    iw, ih = _img_dims(zf.read(media))
                # 显示几何：自身 xfrm，否则版式占位符几何（按 ph type/idx 匹配）
                xfrm = pic.find(P + "spPr/" + A + "xfrm")
                geom = None
                if xfrm is not None:
                    off = xfrm.find(A + "off")
                    ext = xfrm.find(A + "ext")
                    if off is not None and ext is not None:
                        geom = (int(off.get("x")), int(off.get("y")), int(ext.get("cx")), int(ext.get("cy")))
                inherited = False
                if geom is None and lay_name and lay_name in names:
                    ph = pic.find(P + "nvPicPr/" + P + "nvPr/" + P + "ph")
                    ph_key = (ph.get("type", "obj") if ph is not None else None,
                              ph.get("idx", "0") if ph is not None else None)
                    lroot = ET.fromstring(zf.read(lay_name))
                    for sp in lroot.iter(P + "sp"):
                        lph = sp.find(P + "nvSpPr/" + P + "nvPr/" + P + "ph")
                        if lph is None:
                            continue
                        if (lph.get("type", "obj"), lph.get("idx", "0")) == ph_key:
                            lxf = sp.find(P + "spPr/" + A + "xfrm")
                            if lxf is not None:
                                off = lxf.find(A + "off")
                                ext = lxf.find(A + "ext")
                                if off is not None and ext is not None:
                                    geom = (int(off.get("x")), int(off.get("y")),
                                            int(ext.get("cx")), int(ext.get("cy")))
                                    inherited = True
                            break
                if geom is None:
                    geom = (0, 0, 0, 0)
                srcRect = pic.find(P + "blipFill/" + A + "srcRect")
                crop = {}
                if srcRect is not None:
                    for k in ("l", "t", "r", "b"):
                        v = srcRect.get(k)
                        if v:
                            try:
                                crop[k] = round(int(v) / 100000.0, 4)
                            except Exception:  # noqa: BLE001
                                pass
                cropped = any(v > tol for v in crop.values())
                eff_w = iw * (1.0 - crop.get("l", 0) - crop.get("r", 0)) if iw else None
                eff_h = ih * (1.0 - crop.get("t", 0) - crop.get("b", 0)) if ih else None
                x, y, w, h = geom
                ratio_src = (eff_w / eff_h) if (eff_w and eff_h) else None
                ratio_placed = (w / h) if h else None
                ratio_diff = abs(ratio_placed - ratio_src) / ratio_src if (ratio_src and ratio_placed) else None
                in_bounds = (x >= -1 and y >= -1 and x + w <= sw + 1 and y + h <= sh + 1)
                items.append({
                    "slide": i, "name": name,
                    "src_px": [iw, ih],
                    "placed_in": [round(w / EMU_PER_IN, 2), round(h / EMU_PER_IN, 2)],
                    "crop": crop,
                    "cropped": bool(cropped),
                    "frame_from_layout_placeholder": bool(inherited),
                    "ratio_diff": round(ratio_diff, 5) if ratio_diff is not None else None,
                    "aspect_ok": (ratio_diff is not None and ratio_diff <= tol),
                    "in_bounds": bool(in_bounds),
                })
    return items, None


# ---------------------------------------------------------------- 系统字体
def system_font_families():
    """返回小写字体族集合；拿不到返回 None。"""
    exe = shutil.which("fc-list")
    if exe:
        try:
            out = subprocess.run([exe, ":", "family"], capture_output=True, text=True,
                                 encoding="utf-8", errors="replace", timeout=30)
            fams = set()
            for line in (out.stdout or "").splitlines():
                for part in line.split(","):
                    if part.strip():
                        fams.add(part.strip().lower())
            return fams
        except Exception:  # noqa: BLE001
            pass
    if os.name == "nt":
        fdir = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
        if fdir.exists():
            # 文件 -> 族名不可精确还原；用文件名近似（msyh->microsoft yahei 等常见别名补充）
            stem = {p.stem.lower() for p in fdir.iterdir() if p.suffix.lower() in (".ttf", ".ttc", ".otf")}
            alias = {"msyh": "microsoft yahei", "simhei": "simhei", "simsun": "simsun",
                     "arial": "arial", "calibri": "calibri", "times": "times new roman",
                     "deng": "dengxian", "simkai": "kaiti", "simfang": "fangsong"}
            fams = set(stem)
            for k, v in alias.items():
                if k in stem:
                    fams.add(v)
            return fams
    return None


# ---------------------------------------------------------------- 主流程
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--deck", required=True)
    ap.add_argument("--profile", default=None)
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--pdf", default=None, help="外部渲染的 PDF（平台 office-renderer 等）")
    ap.add_argument("--png-dir", default=None,
                    help="外部预渲染的逐页 PNG 目录（平台 pdf-render-tool 等）；会复制到 <out-dir>/slides 并检查页数")
    ap.add_argument("--no-render", action="store_true")
    ap.add_argument("--render-dpi", type=int, default=110)
    ap.add_argument("--font-tol", type=float, default=0.005)
    ap.add_argument("--allow-font", action="append", default=[],
                    help="额外允许的显式字体族（如 plan.font.east_asian 指定的中文字体），可重复")
    args = ap.parse_args()

    deck = Path(args.deck)
    if not deck.exists():
        print("FATAL deck not found: %s" % deck, file=sys.stderr)
        sys.exit(2)
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    report = {"deck": str(deck), "checks": {}, "critical": [], "warnings": [],
              "status": "ok", "schema": "export-check/v1"}
    try:
        profile = json.loads(Path(args.profile).read_text(encoding="utf-8-sig")) if args.profile else None
    except Exception as e:  # noqa: BLE001
        print("FATAL cannot read profile: %s" % e, file=sys.stderr)
        sys.exit(2)
    report["profile"] = args.profile

    # ---------- 1. 模板完整性
    deck_hashes = deck_part_hashes(deck)
    used_layouts, layout_opener = deck_used_layouts(deck)
    report["slide_count"] = len(used_layouts)
    ti = {"source": "profile", "ok": None, "changed_parts": [], "missing_in_deck": [],
          "layouts_used": used_layouts}
    if profile:
        ref = profile.get("part_hashes") or {}
        for part, h in ref.items():
            if part not in deck_hashes:
                ti["missing_in_deck"].append(part)
            elif deck_hashes[part] != h:
                ti["changed_parts"].append(part)
        allowed_layout_names = {l["name"] for l in profile.get("layouts", [])}
        ti["unknown_layouts"] = sorted({n for n in used_layouts if n and n not in allowed_layout_names})
        ti["footer_layouts"] = sum(1 for l in profile.get("layouts", []) if l.get("has_footer"))
        ti["slide_number_layouts"] = sum(1 for l in profile.get("layouts", []) if l.get("has_slide_number"))
        ti["ok"] = not ti["changed_parts"] and not ti["missing_in_deck"] and not ti["unknown_layouts"]
        if not ti["ok"]:
            report["critical"].append("template integrity: master/layout/theme changed or layout not in template")
    else:
        ti["source"] = "none(no template baseline)"
        ti["ok"] = None
    report["checks"]["template_integrity"] = ti

    # ---------- 2. 字体
    probe_fonts = deck_explicit_fonts(deck)
    allowed = set()
    if profile:
        for grp in (profile.get("theme", {}).get("fonts", {}) or {}).values():
            for v in grp.values():
                if v:
                    allowed.add(v)
        allowed |= set(profile.get("template_fonts", []))
    allowed |= {"Arial", "Calibri", "Times New Roman"}  # 内置默认主题/后备路径字体
    allowed |= set(args.allow_font or [])
    unknown_fonts = [f for f in probe_fonts if f not in allowed]
    sysfams = system_font_families()
    missing_sys = []
    if sysfams:
        for f in probe_fonts + sorted(allowed & {"Arial", "Calibri", "Times New Roman"}):
            if f.lower() not in sysfams:
                missing_sys.append(f)
    font_check = {"explicit_fonts": probe_fonts, "allowed_sample": sorted(list(allowed))[:12],
                  "unknown": unknown_fonts, "missing_in_system": sorted(set(missing_sys)),
                  "system_fonts_probe": "fc-list" if shutil.which("fc-list") else ("dir" if sysfams else "unavailable"),
                  "ok": not unknown_fonts}
    if unknown_fonts:
        report["warnings"].append("fonts not in template/allowed set: %s" % ", ".join(unknown_fonts))
    if missing_sys:
        report["warnings"].append("fonts not found in system (may be substituted on export): %s" % ", ".join(sorted(set(missing_sys))))
    report["checks"]["fonts"] = font_check

    # ---------- 3. 图片
    imgs, img_note = deck_image_checks(deck, tol=args.font_tol)
    bad_aspect = [x for x in imgs if x["ratio_diff"] is not None and not x["aspect_ok"]]
    out_bounds = [x for x in imgs if not x["in_bounds"]]
    cropped = [x for x in imgs if x.get("cropped")]
    inherited = [x for x in imgs if x.get("frame_from_layout_placeholder")]
    img_check = {"count": len(imgs), "bad_aspect": bad_aspect, "cropped": cropped,
                 "out_of_bounds": out_bounds, "frame_from_layout_placeholder": inherited,
                 "items": imgs, "note": img_note, "ok": not bad_aspect and not out_bounds and not cropped}
    if bad_aspect:
        report["critical"].append("image aspect ratio changed (stretched/squashed): %d" % len(bad_aspect))
    if cropped:
        report["critical"].append("image cropped by srcRect (content cut off): %d" % len(cropped))
    if out_bounds:
        report["critical"].append("image shape outside slide bounds: %d" % len(out_bounds))
    if inherited:
        report["warnings"].append("image frame inherits layout placeholder geometry (some renderers like WPS "
                                  "may not draw it; set explicit pic xfrm): %d" % len(inherited))
    report["checks"]["images"] = img_check

    # ---------- 4. 导出件
    render = {"attempted": not args.no_render, "status": "skipped", "pdf": None, "renderer": None,
              "pngs": [], "contact_sheet": None, "pdf_pages": None}
    pdf = None
    if args.pdf:
        pdf = Path(args.pdf)
        if not pdf.exists():
            report["warnings"].append("pdf not found: %s" % pdf)
            pdf = None
        else:
            render["status"] = "ok"
            render["renderer"] = "external(--pdf)"
    if pdf is None and not args.no_render:
        soffice = find_soffice()
        if soffice:
            pdf_path, err = convert_to_pdf(deck, out_dir / "pdf", soffice)
            if pdf_path:
                pdf = pdf_path
                render["status"] = "ok"
                render["renderer"] = soffice
            else:
                render["status"] = "failed"
                render["reason"] = err
                report["warnings"].append("render failed: %s" % err)
        else:
            render["status"] = "skipped"
            render["reason"] = ("no soffice/libreoffice found; use platform office-renderer to produce PDF "
                                "then pass --pdf PATH")
            render["note"] = "render skipped does not downgrade status; pass --pdf <rendered.pdf> for layout checks"
    elif pdf is None and args.no_render:
        render["reason"] = "--no-render"
    report["checks"]["render"] = render

    export_check = {"attempted": pdf is not None, "ok": None}
    if pdf is not None:
        render["pdf"] = str(pdf)
        n_pages, cnt_src = pdf_page_count(pdf)
        render["pdf_pages"] = n_pages
        render["pdf_page_count_source"] = cnt_src
        export_check["pdf_pages"] = n_pages
        export_check["slides"] = len(used_layouts)
        if n_pages is None:
            report["warnings"].append("cannot determine pdf page count")
        elif n_pages != len(used_layouts):
            report["critical"].append("pdf pages(%d) != slides(%d)" % (n_pages, len(used_layouts)))

        # 4a. 词框越界
        bbox_path = out_dir / "pdf_bbox.html"
        bpages, berr = pdf_bbox_words(pdf, bbox_path)
        bbox_res = {"pages": 0, "words": 0, "out_of_page": [], "near_edge_count": 0, "error": berr}
        if bpages is not None:
            bbox_res.update(bbox_overflows(bpages))
            bbox_res["error"] = berr
        if bbox_res["out_of_page"]:
            report["critical"].append("text outside page bounds: %d words" % len(bbox_res["out_of_page"]))
        if bbox_res["error"]:
            report["warnings"].append("bbox check skipped: %s" % bbox_res["error"])
        report["checks"]["bbox"] = bbox_res

        # 4b. PDF 文本 vs pptx 文本（字符覆盖，抓丢字/截断）
        pages_txt, terr = pdf_text_pages(pdf)
        slides_txt, opener = deck_slide_texts(deck)
        cov = {"per_slide": [], "min": None, "error": terr, "opener": opener}
        if pages_txt is not None:
            def sig(s):
                # 大小写不敏感：模板版式可能设置 cap="all"（渲染为大写），覆盖检查只关心字有没有丢
                return Counter(ch.lower() for ch in s if ch.isalnum())
            for i, s in enumerate(slides_txt):
                a = sig(s["text"])
                total = sum(a.values())
                if i < len(pages_txt):
                    b = sig(pages_txt[i])
                    matched = sum((a & b).values())
                else:
                    matched = 0
                ratio = (matched / total) if total else None
                cov["per_slide"].append({"slide": i + 1, "chars": total,
                                         "coverage": round(ratio, 4) if ratio is not None else None})
            vals = [x["coverage"] for x in cov["per_slide"] if x["coverage"] is not None]
            cov["min"] = min(vals) if vals else None
            if cov["min"] is not None:
                if cov["min"] < 0.90:
                    report["critical"].append("pdf text coverage < 0.90 on some slide (missing glyphs/truncation)")
                elif cov["min"] < 0.99:
                    report["warnings"].append("pdf text coverage 0.90-0.99 on some slide")
            else:
                cov["note"] = "no alphanumeric text in deck; coverage not measured"
        report["checks"]["text_coverage"] = cov

        # 4c. PNG 预览 + 拼版：优先 --png-dir（平台工具预渲染），否则 pdftoppm 从 PDF 渲染
        pngs = _copy_png_dir(args.png_dir, out_dir, render, report, len(used_layouts)) if args.png_dir else []
        if not pngs:
            ppm = shutil.which("pdftoppm")
            if ppm:
                png_dir = out_dir / "slides"
                png_dir.mkdir(parents=True, exist_ok=True)
                try:
                    subprocess.run([ppm, "-png", "-r", str(args.render_dpi), str(pdf), str(png_dir / "slide")],
                                   check=True, capture_output=True, timeout=240)
                    pngs = sorted(png_dir.glob("slide-*.png"))
                    render["pngs"] = [str(p) for p in pngs]
                    render["png_count"] = len(pngs)
                    render["png_source"] = "pdftoppm"
                    if pngs:
                        render["contact_sheet"] = _contact_sheet(pngs, out_dir / "preview_contact.png")
                except Exception as e:  # noqa: BLE001
                    report["warnings"].append("pdftoppm failed: %s" % e)
            elif not args.png_dir:
                report["warnings"].append("pdftoppm missing: no PNG previews")
        export_check["ok"] = not any("pdf" in c or "coverage" in c or "outside page" in c
                                     for c in report["critical"] if "pdf" in c) and not bbox_res["out_of_page"]
        if bbox_res["out_of_page"] or (cov["min"] is not None and cov["min"] < 0.90):
            export_check["ok"] = False
    else:
        export_check["ok"] = None
        export_check["note"] = "no pdf: render skipped or failed; see checks.render"
        if args.png_dir:
            pngs = _copy_png_dir(args.png_dir, out_dir, render, report, len(used_layouts))
            if pngs:
                if render["status"] == "skipped":
                    render["status"] = "png_only"
                    render["renderer"] = "external(--png-dir)"
                export_check["note"] = ("png previews provided (no pdf): page-count and preview coverage only; "
                                        "text coverage/bbox checks need --pdf")
    report["checks"]["export"] = export_check

    # ---------- 汇总：critical → failed；warnings → partial；其余（含 render skipped）→ ok
    if report["critical"]:
        report["status"] = "failed"
    elif report["warnings"]:
        report["status"] = "partial"
    else:
        report["status"] = "ok"
    out_json = out_dir / "export_check.json"
    out_json.write_text(json.dumps(report, ensure_ascii=False, indent=1), encoding="utf-8")
    print("EXPORT_CHECK status=%s template_ok=%s fonts_unknown=%d images=%d(bad=%d crop=%d) render=%s pdf_pages=%s bbox_out=%s cov_min=%s" % (
        report["status"], ti["ok"], len(unknown_fonts), len(imgs), len(bad_aspect), len(cropped), render["status"],
        render.get("pdf_pages"), len(report["checks"].get("bbox", {}).get("out_of_page", [])) if "bbox" in report["checks"] else "-",
        report["checks"].get("text_coverage", {}).get("min")))
    for c in report["critical"]:
        print("CRITICAL", c)
    for w in report["warnings"][:12]:
        print("WARN", w)
    print(str(out_json))
    sys.exit(0 if report["status"] != "failed" else 1)


def _contact_sheet(pngs, out_path, cols=4, thumb_w=320):
    try:
        from PIL import Image
    except ImportError:
        return None
    try:
        ims = [Image.open(p).convert("RGB") for p in pngs[:24]]
        if not ims:
            return None
        ratio = ims[0].height / ims[0].width
        th = int(thumb_w * ratio)
        rows = (len(ims) + cols - 1) // cols
        sheet = Image.new("RGB", (cols * thumb_w + (cols + 1) * 8, rows * th + (rows + 1) * 8), (240, 240, 240))
        for i, im in enumerate(ims):
            r, c = divmod(i, cols)
            sheet.paste(im.resize((thumb_w, th)), (8 + c * (thumb_w + 8), 8 + r * (th + 8)))
        sheet.save(out_path)
        return str(out_path)
    except Exception:  # noqa: BLE001
        return None


if __name__ == "__main__":
    main()
