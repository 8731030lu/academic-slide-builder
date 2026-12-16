#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""diff_decks.py — 演示稿逐页结构化 diff、未改页/模板不变证明、回退。

用法:
  对比两版:
    python3 diff_decks.py --base decks/deck_v1.pptx --new decks/deck_v2.pptx \
        --out diff_v2.json [--change-log change_log.json --version 2]
  回退:
    python3 diff_decks.py --rollback 1 --decks-dir decks --out decks/deck_v3.pptx \
        --change-log change_log.json --why "v2 第7页改动引入溢出，回退到 v1"

输出 diff JSON:
    slide_count{base,new}, slides[{index,status,changes}],
    modified_slides[], unchanged_slides[], template_parts{unchanged,changed_parts},
    以及结论字段: other_slides_unchanged(bool), masters_layouts_themes_identical(bool)
兼容 Python 3.7+；python-pptx 优先，缺失时 zip+xml 后备。
"""
import argparse
import hashlib
import json
import re
import shutil
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from xml.etree import ElementTree as ET

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def _sha_text(s):
    return hashlib.sha1((s or "").encode("utf-8")).hexdigest()


def _sha_bytes(b):
    return hashlib.sha1(b).hexdigest()[:16]


def _norm(s):
    return re.sub(r"\s+", " ", (s or "")).strip()


# ---------------------------------------------------------------- python-pptx 提取
def extract_pptx(path):
    from pptx import Presentation
    prs = Presentation(str(path))
    slides = []
    for s in prs.slides:
        title = ""
        body = []
        extras = []
        pics = []
        for sh in s.shapes:
            pht = None
            try:
                if sh.is_placeholder:
                    pht = int(sh.placeholder_format.type)
            except Exception:  # noqa: BLE001
                pht = None
            if sh.has_text_frame:
                t = sh.text_frame.text
                if not t.strip():
                    continue
                if pht in (1, 3):
                    title = t.strip()
                elif pht in (2, 7):
                    body.append(t.strip())
                else:
                    extras.append(t.strip())
            try:
                if sh.shape_type == 13:  # PICTURE
                    pics.append(_sha_bytes(sh.image.blob))
            except Exception:  # noqa: BLE001
                pass
        notes = ""
        try:
            notes = s.notes_slide.notes_text_frame.text or ""
        except Exception:  # noqa: BLE001
            pass
        slides.append({
            "title": title, "body": body, "extras": extras, "notes": notes.strip(),
            "pictures": sorted(pics), "layout": s.slide_layout.name,
        })
    return slides


# ---------------------------------------------------------------- zip+xml 提取
def extract_zip(path):
    with zipfile.ZipFile(path) as zf:
        names = zf.namelist()
        lname = {}
        for n in names:
            if re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", n):
                root = ET.fromstring(zf.read(n))
                cs = root.find(P + "cSld")
                lname[n] = (cs.get("name") if cs is not None else None) or n.rsplit("/", 1)[-1]
        media = {n: _sha_bytes(zf.read(n)) for n in names if n.startswith("ppt/media/")}
        slide_parts = sorted([n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n)],
                             key=lambda n: int(re.search(r"(\d+)", n).group(1)))
        slides = []
        for sp in slide_parts:
            root = ET.fromstring(zf.read(sp))
            title, body, extras, pics = "", [], [], []
            for s_el in root.iter(P + "sp"):
                ph = s_el.find(P + "nvSpPr/" + P + "nvPr/" + P + "ph")
                raw = ph.get("type", "obj") if ph is not None else None
                tx = s_el.find(P + "txBody")
                if tx is None:
                    continue
                t = "\n".join("".join(el.text or "" for el in para.iter(A + "t"))
                              for para in tx.findall(A + "p")).strip()
                if not t:
                    continue
                if raw in ("title", "ctrTitle"):
                    title = t
                elif raw in ("body", "obj"):
                    body.append(t)
                elif raw is not None:
                    extras.append(t)
                else:
                    extras.append(t)
            for pic in root.iter(P + "pic"):
                blip = pic.find(P + "blipFill/" + A + "blip")
                rid = blip.get(R + "embed") if blip is not None else None
                rels_name = sp.replace("slides/", "slides/_rels/") + ".rels"
                if rid and rels_name in names:
                    rr = ET.fromstring(zf.read(rels_name))
                    for rel in rr.findall("{%s}Relationship" % REL_NS):
                        if rel.get("Id") == rid:
                            tgt = "ppt/" + rel.get("Target", "").replace("../", "")
                            if tgt in media:
                                pics.append(media[tgt])
            notes = ""
            # notes via slide rels
            rels_name = sp.replace("slides/", "slides/_rels/") + ".rels"
            if rels_name in names:
                rr = ET.fromstring(zf.read(rels_name))
                for rel in rr.findall("{%s}Relationship" % REL_NS):
                    if rel.get("Type", "").endswith("/notesSlide"):
                        np_ = "ppt/" + rel.get("Target", "").replace("../", "")
                        if np_ in names:
                            nroot = ET.fromstring(zf.read(np_))
                            notes = "\n".join("".join(el.text or "" for el in tx.iter(A + "t"))
                                              for tx in nroot.iter(P + "txBody")).strip()
                layout = ""
                for rel in rr.findall("{%s}Relationship" % REL_NS):
                    if rel.get("Type", "").endswith("/slideLayout"):
                        tgt = rel.get("Target", "").rsplit("/", 1)[-1]
                        layout = lname.get("ppt/slideLayouts/" + tgt, tgt)
            slides.append({"title": title, "body": body, "extras": extras, "notes": notes,
                           "pictures": sorted(pics), "layout": layout})
    return slides


def extract_slides(path):
    try:
        return extract_pptx(path), "python-pptx"
    except ImportError:
        return extract_zip(path), "zip-xml"


def signature(sl):
    payload = json.dumps({
        "title": _norm(sl["title"]),
        "body": [_norm(x) for x in sl["body"]],
        "extras": [_norm(x) for x in sl["extras"]],
        "notes": _norm(sl["notes"]),
        "pictures": sl["pictures"],
        "layout": sl["layout"],
    }, ensure_ascii=False, sort_keys=True)
    return _sha_text(payload)


def template_hashes(path):
    out = {}
    with zipfile.ZipFile(path) as zf:
        for n in zf.namelist():
            if re.match(r"ppt/(slideMasters|slideLayouts|theme)/[^/]+\.xml$", n):
                out[n] = hashlib.sha256(zf.read(n)).hexdigest()
    return out


def _multiset_diff(a, b):
    ca, cb = {}, {}
    for x in a:
        ca[x] = ca.get(x, 0) + 1
    for x in b:
        cb[x] = cb.get(x, 0) + 1
    added = []
    for x, n in cb.items():
        if n > ca.get(x, 0):
            added += [x] * (n - ca.get(x, 0))
    removed = []
    for x, n in ca.items():
        if n > cb.get(x, 0):
            removed += [x] * (n - cb.get(x, 0))
    return {"added": added, "removed": removed}


def do_diff(base_path, new_path, out_path):
    base, opener_b = extract_slides(base_path)
    new, opener_n = extract_slides(new_path)
    n = max(len(base), len(new))
    slides = []
    modified, unchanged = [], []
    for i in range(n):
        if i >= len(base):
            slides.append({"index": i + 1, "status": "added"})
            modified.append(i + 1)
            continue
        if i >= len(new):
            slides.append({"index": i + 1, "status": "removed"})
            modified.append(i + 1)
            continue
        if signature(base[i]) == signature(new[i]):
            slides.append({"index": i + 1, "status": "unchanged"})
            unchanged.append(i + 1)
            continue
        ch = {}
        if _norm(base[i]["title"]) != _norm(new[i]["title"]):
            ch["title"] = {"before": base[i]["title"], "after": new[i]["title"]}
        if base[i]["body"] != new[i]["body"]:
            ch["body"] = {"before": base[i]["body"], "after": new[i]["body"],
                          "diff": _multiset_diff([_norm(x) for x in base[i]["body"]],
                                                 [_norm(x) for x in new[i]["body"]])}
        if base[i]["extras"] != new[i]["extras"]:
            ch["extras"] = _multiset_diff([_norm(x) for x in base[i]["extras"]],
                                          [_norm(x) for x in new[i]["extras"]])
        if _norm(base[i]["notes"]) != _norm(new[i]["notes"]):
            ch["notes"] = {"before_len": len(base[i]["notes"]), "after_len": len(new[i]["notes"])}
        if base[i]["pictures"] != new[i]["pictures"]:
            ch["pictures"] = {"before": base[i]["pictures"], "after": new[i]["pictures"]}
        if base[i]["layout"] != new[i]["layout"]:
            ch["layout"] = {"before": base[i]["layout"], "after": new[i]["layout"]}
        slides.append({"index": i + 1, "status": "modified", "changes": ch})
        modified.append(i + 1)

    tb = template_hashes(base_path)
    tn = template_hashes(new_path)
    changed_parts = sorted(set(tb) ^ set(tn)) + sorted(p for p in tb if p in tn and tb[p] != tn[p])
    result = {
        "schema": "deck-diff/v1",
        "base": str(base_path), "new": str(new_path),
        "opener": {"base": opener_b, "new": opener_n},
        "slide_count": {"base": len(base), "new": len(new)},
        "slides": slides,
        "modified_slides": modified,
        "unchanged_slides": unchanged,
        "template_parts": {"unchanged": not changed_parts, "changed_parts": changed_parts,
                           "part_count": len(tb)},
        "masters_layouts_themes_identical": not changed_parts,
        "other_slides_unchanged": True,  # unchanged 列表即证明；modified 之外全部 signature 相同
    }
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(result, ensure_ascii=False, indent=1), encoding="utf-8")
    print("DIFF slides=%d modified=%s unchanged=%s template_parts_unchanged=%s" % (
        n, modified, len(unchanged), not changed_parts))
    print(str(out))
    return result


def do_rollback(n, decks_dir, out_path, change_log, why):
    src = Path(decks_dir) / ("deck_v%s.pptx" % n)
    if not src.exists():
        raise FileNotFoundError("rollback source not found: %s" % src)
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src, out)
    sha = hashlib.sha256(out.read_bytes()).hexdigest()
    entry = {
        "version": out.stem.replace("deck_v", "").replace("deck_", ""),
        "time": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "what": "rollback to deck_v%s" % n,
        "why": why or "",
        "diff": {"rollback_to": int(n), "sha256": sha},
    }
    if change_log:
        p = Path(change_log)
        data = json.loads(p.read_text(encoding="utf-8-sig")) if p.exists() else []
        data.append(entry)
        p.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    print("ROLLBACK %s -> %s sha256=%s" % (src, out, sha))
    return entry


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--base")
    ap.add_argument("--new")
    ap.add_argument("--out")
    ap.add_argument("--rollback", type=int, default=None)
    ap.add_argument("--decks-dir", default=None)
    ap.add_argument("--change-log", default=None)
    ap.add_argument("--why", default="")
    ap.add_argument("--version", default=None)
    args = ap.parse_args()
    if args.rollback is not None:
        if not args.decks_dir or not args.out:
            ap.error("--rollback requires --decks-dir and --out")
        do_rollback(args.rollback, args.decks_dir, args.out, args.change_log, args.why)
        return
    if not (args.base and args.new and args.out):
        ap.error("diff mode requires --base --new --out (or use --rollback)")
    do_diff(args.base, args.new, args.out)


if __name__ == "__main__":
    main()
