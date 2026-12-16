#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""extract_source.py — 从论文 PDF 提取逐页文本与内嵌图片，产出 source.json。

用法:
    python3 extract_source.py --pdf PATH [--out-dir DIR] [--label NAME] [--dpi 120]

输出 (out-dir/source.json):
    pdf, label, pages:[{page, text, lines:[{n, text}]}], full_text,
    images:[{id, page, file, bbox, kind}], page_pngs:[{page, file}],
    tools_used:[...], warnings:[...]

提取链（按可用性降级）: PyMuPDF(fitz) -> pypdf -> pdftotext -layout。
图片提取: fitz / pypdf；页面渲染: fitz / pdftoppm（供图表定位与裁剪参考）。
全部路径失败时退出码非 0 并在 stderr 说明，绝不编造文本。
兼容 Python 3.7+，尽量少依赖第三方包。
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path


def _norm(text):
    return re.sub(r"\s+", " ", text or "").strip()


def _split_lines(text):
    return [{"n": i + 1, "text": _norm(ln)} for i, ln in enumerate((text or "").splitlines()) if _norm(ln)]


# ---------------- fitz (PyMuPDF) ----------------
def extract_fitz(pdf_path, out_dir, dpi):
    import fitz  # PyMuPDF
    doc = fitz.open(pdf_path)
    pages, images, page_pngs, warnings = [], [], [], []
    for pno in range(len(doc)):
        page = doc[pno]
        text = page.get_text("text")
        pages.append({"page": pno + 1, "text": text, "lines": _split_lines(text)})
        # 内嵌位图（含在页面上的位置）
        for imi, (xref, *_) in enumerate(page.get_images(full=True)):
            try:
                rects = page.get_image_rects(xref)
                info = doc.extract_image(xref)
                ext = info.get("ext", "png")
                fname = out_dir / "images" / "p{:02d}_emb{}.{}".format(pno + 1, imi + 1, ext)
                fname.parent.mkdir(parents=True, exist_ok=True)
                fname.write_bytes(info["image"])
                bbox = [round(v, 1) for v in rects[0]] if rects else None
                images.append({"id": "p{:02d}_emb{}".format(pno + 1, imi + 1),
                               "page": pno + 1, "file": str(fname), "bbox": bbox, "kind": "embedded"})
            except Exception as e:  # noqa: BLE001
                warnings.append("page {} image {} failed: {}".format(pno + 1, imi + 1, e))
        # 页面渲染（图表定位与裁剪参考）
        try:
            pix = page.get_pixmap(dpi=dpi)
            fname = out_dir / "pages" / "page{:03d}.png".format(pno + 1)
            fname.parent.mkdir(parents=True, exist_ok=True)
            pix.save(str(fname))
            page_pngs.append({"page": pno + 1, "file": str(fname)})
        except Exception as e:  # noqa: BLE001
            warnings.append("render page {} failed: {}".format(pno + 1, e))
    doc.close()
    return pages, images, page_pngs, warnings


# ---------------- pypdf ----------------
def extract_pypdf(pdf_path, out_dir, dpi):
    from pypdf import PdfReader
    reader = PdfReader(str(pdf_path))
    pages, images, page_pngs, warnings = [], [], [], []
    for pno, page in enumerate(reader.pages):
        try:
            text = page.extract_text() or ""
        except Exception as e:  # noqa: BLE001
            text = ""
            warnings.append("page {} text failed: {}".format(pno + 1, e))
        pages.append({"page": pno + 1, "text": text, "lines": _split_lines(text)})
        # pypdf 图片无版面坐标，bbox 记 None（整页）
        try:
            for imi, img in enumerate(page.images or []):
                fname = out_dir / "images" / "p{:02d}_emb{}.png".format(pno + 1, imi + 1)
                fname.parent.mkdir(parents=True, exist_ok=True)
                fname.write_bytes(img.data)
                images.append({"id": "p{:02d}_emb{}".format(pno + 1, imi + 1),
                               "page": pno + 1, "file": str(fname), "bbox": None, "kind": "embedded"})
        except Exception as e:  # noqa: BLE001
            warnings.append("page {} images failed: {}".format(pno + 1, e))
    # pypdf 不能渲染页面；若 pdftoppm 存在则渲染
    ppm = shutil.which("pdftoppm")
    if ppm:
        try:
            subprocess.run([ppm, "-png", "-r", str(dpi), str(pdf_path), str(out_dir / "pages" / "page")],
                           check=True, capture_output=True)
            for f in sorted((out_dir / "pages").glob("page-*.png")):
                m = re.search(r"page-(\d+)\.png$", f.name)
                if m:
                    page_pngs.append({"page": int(m.group(1)), "file": str(f)})
        except Exception as e:  # noqa: BLE001
            warnings.append("pdftoppm render failed: {}".format(e))
    else:
        warnings.append("no page renderer (fitz/pdftoppm); page_pngs empty")
    return pages, images, page_pngs, warnings


# ---------------- pdftotext ----------------
def extract_pdftotext(pdf_path, out_dir, dpi):
    exe = shutil.which("pdftotext")
    if not exe:
        raise RuntimeError("no pdf text extractor available (fitz/pypdf/pdftotext all missing)")
    pages, warnings = [], []
    # 先取总页数
    info = subprocess.run([exe, "-layout", str(pdf_path), "-"],
                          check=True, capture_output=True, text=True,
                          encoding="utf-8", errors="replace")
    all_text = info.stdout or ""
    for pno, chunk in enumerate(re.split(r"\f", all_text)):
        pages.append({"page": pno + 1, "text": chunk, "lines": _split_lines(chunk)})
    ppm = shutil.which("pdftoppm")
    page_pngs = []
    if ppm:
        try:
            subprocess.run([ppm, "-png", "-r", str(dpi), str(pdf_path), str(out_dir / "pages" / "page")],
                           check=True, capture_output=True)
            for f in sorted((out_dir / "pages").glob("page-*.png")):
                m = re.search(r"page-(\d+)\.png$", f.name)
                if m:
                    page_pngs.append({"page": int(m.group(1)), "file": str(f)})
        except Exception as e:  # noqa: BLE001
            warnings.append("pdftoppm render failed: {}".format(e))
    return pages, [], page_pngs, warnings


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", required=True)
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--label", default="paper")
    ap.add_argument("--dpi", type=int, default=120)
    args = ap.parse_args()

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    (out_dir / "images").mkdir(exist_ok=True)
    (out_dir / "pages").mkdir(exist_ok=True)

    tools_used, warnings, pages, images, page_pngs = [], [], [], [], []
    last_err = None
    for name, fn in (("fitz", extract_fitz), ("pypdf", extract_pypdf), ("pdftotext", extract_pdftotext)):
        try:
            pages, images, page_pngs, warnings = fn(args.pdf, out_dir, args.dpi)
            tools_used.append(name)
            break
        except Exception as e:  # noqa: BLE001
            last_err = "{}: {}".format(name, e)
            warnings.append(last_err)
    if not tools_used:
        print("FATAL: all extraction paths failed. last error: {}".format(last_err), file=sys.stderr)
        sys.exit(2)

    source = {
        "pdf": str(Path(args.pdf).resolve()),
        "label": args.label,
        "pages": pages,
        "full_text": "\n".join(p["text"] for p in pages),
        "images": images,
        "page_pngs": page_pngs,
        "tools_used": tools_used,
        "warnings": warnings,
    }
    out_json = out_dir / "source.json"
    out_json.write_text(json.dumps(source, ensure_ascii=False, indent=1), encoding="utf-8")
    print("OK source.json pages={} images={} page_pngs={} tools={}".format(
        len(pages), len(images), len(page_pngs), ",".join(tools_used)))
    for w in warnings:
        print("WARN", w)
    print(str(out_json))


if __name__ == "__main__":
    main()
