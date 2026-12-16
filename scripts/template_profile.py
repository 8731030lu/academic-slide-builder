#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""template_profile.py — 提取模板/起始稿的规范与部件哈希，产出 template_profile.json。

用法:
    python3 template_profile.py --template TEMPLATE.pptx --out template_profile.json
        [--start-deck START.pptx]      # 若不与模板同一文件（案例给起始稿时直接传 template 即可）
        [--label template]

输出（template_profile.json）:
    source, slide_size, part_hashes{ppt/slideMasters|slideLayouts|theme/*.xml: sha256},
    theme{fonts{major{latin,ea},minor{latin,ea}}, colors{...}},
    layouts[{part,name,type,placeholders[{type,idx,name,ph_type,box}],has_footer,has_slide_number,has_date}],
    masters[{part,placeholders[...]}],
    role_layout_map{role: layout_name},
    starting_deck{slide_count, slides:[{index, part, layout, title_preview}]},
    warnings[]

纯 zip+xml 与 python-pptx 双路径：python-pptx 可用时用它取版式名与占位符枚举，否则用 XML。
兼容 Python 3.7+。
"""
import argparse
import hashlib
import json
import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

# python-pptx 占位符类型值（PP_PLACEHOLDER）
PH_TYPE_NAMES = {
    1: "TITLE", 2: "BODY", 3: "CENTER_TITLE", 4: "SUBTITLE", 5: "VERTICAL_TITLE",
    6: "VERTICAL_BODY", 7: "OBJECT", 8: "CHART", 9: "TABLE", 10: "CLIP_ART",
    11: "DGM", 12: "MEDIA", 13: "SLIDE_NUMBER", 14: "PICTURE", 15: "FOOTER",
    16: "DATE", 17: "HEADER", 18: "PICTURE", 19: "SLIDE_NUMBER",
}
# XML 中的 p:ph/@type -> 统一数值
XML_PH_TYPES = {
    "title": 1, "body": 2, "ctrTitle": 3, "subTitle": 4, "vertTitle": 5, "vertBody": 6,
    "obj": 7, "chart": 8, "tbl": 9, "clipArt": 10, "dgm": 11, "media": 12,
    "sldNum": 13, "pic": 14, "ftr": 15, "dt": 16, "hdr": 17,
}
ROLE_CANDIDATES = {
    "title": ["title slide", "title", "cover", "标题幻灯片", "封面"],
    "section": ["section header", "section", "节标题", "章节"],
    "content": ["title and content", "content", "title and text", "标题和内容", "标题与内容"],
    "two_content": ["two content", "2 content", "comparison", "两栏内容", "比较"],
    "picture": ["picture with caption", "picture", "图片与标题", "图片"],
    "title_only": ["title only", "仅标题"],
    "blank": ["blank", "空白"],
}


def sha256_bytes(data):
    return hashlib.sha256(data).hexdigest()


def _local(tag):
    return tag.split("}")[-1] if "}" in tag else tag


def _ph_inventory_from_xml(root):
    """从 slideLayout/slideMaster XML 取占位符清单。"""
    out = []
    for sp in root.iter(P + "sp"):
        ph = None
        for el in sp.iter(P + "ph"):
            ph = el
            break
        if ph is None:
            continue
        raw_type = ph.get("type", "obj")
        ptype = XML_PH_TYPES.get(raw_type, 7)
        idx = int(ph.get("idx", "0"))
        name = ""
        cNvPr = sp.find(P + "nvSpPr/" + P + "cNvPr")
        if cNvPr is not None:
            name = cNvPr.get("name") or ""
        box = None
        xfrm = sp.find(P + "spPr/" + A + "xfrm")
        if xfrm is not None:
            off = xfrm.find(A + "off")
            ext = xfrm.find(A + "ext")
            if off is not None and ext is not None:
                box = {"x": int(off.get("x")), "y": int(off.get("y")),
                       "cx": int(ext.get("cx")), "cy": int(ext.get("cy"))}
        out.append({"type": ptype, "type_name": PH_TYPE_NAMES.get(ptype, str(ptype)),
                    "raw_type": raw_type, "idx": idx, "name": name, "box": box})
    return out


def _recommend_layout_map(layouts):
    """按版式名与占位符签名，为 build 的角色推荐版式名。"""
    names = [l["name"] for l in layouts]

    def by_name(cands):
        for c in cands:
            for n in names:
                if c.lower() in n.lower():
                    return n
        return None

    def has(lay, types):
        ts = {p["type"] for p in lay["placeholders"]}
        return types.issubset(ts)

    out = {}
    for role, cands in ROLE_CANDIDATES.items():
        hit = by_name(cands)
        if hit:
            out[role] = hit
            continue
        for lay in layouts:
            ts = {p["type"] for p in lay["placeholders"]}
            if role == "title" and (3 in ts or 1 in ts) and (4 in ts or 2 in ts):
                out[role] = lay["name"]
                break
            if role == "content" and 1 in ts and (2 in ts or 7 in ts):
                out[role] = lay["name"]
                break
            if role == "section" and 1 in ts and not (2 in ts or 7 in ts):
                out[role] = lay["name"]
                break
            if role == "picture" and 18 in ts:
                out[role] = lay["name"]
                break
            if role == "blank" and 1 not in ts and 2 not in ts and 7 not in ts:
                out[role] = lay["name"]
                break
    # 兜底
    if "content" not in out:
        for lay in layouts:
            if has(lay, {1, 7}) or has(lay, {1, 2}):
                out["content"] = lay["name"]
                break
    if "content" not in out and layouts:
        out["content"] = layouts[0]["name"]
    return out


def profile_pptx(path, label=None, warnings=None):
    path = Path(path)
    warnings = warnings if warnings is not None else []
    if not path.exists():
        raise FileNotFoundError("template not found: %s" % path)
    prof = {
        "schema": "template-profile/v1",
        "source": str(path.resolve()),
        "label": label or path.stem,
        "slide_size": None,
        "part_hashes": {},
        "theme": {"fonts": {}, "colors": {}},
        "layouts": [],
        "masters": [],
        "role_layout_map": {},
        "starting_deck": {"slide_count": 0, "slides": []},
        "warnings": warnings,
    }
    try:
        zf = zipfile.ZipFile(path)
    except Exception as e:  # noqa: BLE001
        raise RuntimeError("cannot open template pptx: %s" % e)
    with zf:
        names = zf.namelist()
        parts = {}
        for n in names:
            if re.match(r"ppt/(slideMasters|slideLayouts|theme)/[^/]+\.xml$", n):
                parts[n] = zf.read(n)
        prof["part_hashes"] = {n: sha256_bytes(parts[n]) for n in sorted(parts)}
        # 模板中显式出现过的字体名（layout/master/theme 的 typeface 属性）
        tf = set()
        for n in parts:
            try:
                txt = parts[n].decode("utf-8", "ignore")
            except Exception:  # noqa: BLE001
                continue
            for m in re.finditer(r'typeface="([^"]+)"', txt):
                v = m.group(1).strip()
                if v and not v.startswith("+"):
                    tf.add(v)
        prof["template_fonts"] = sorted(tf)
        # presentation.xml: slide size + slide order
        try:
            pres = ET.fromstring(zf.read("ppt/presentation.xml"))
        except KeyError:
            raise RuntimeError("not a valid pptx: ppt/presentation.xml missing")
        sz = pres.find(P + "sldSz")
        if sz is not None:
            prof["slide_size"] = {"cx": int(sz.get("cx")), "cy": int(sz.get("cy")),
                                  "width_in": round(int(sz.get("cx")) / 914400, 3),
                                  "height_in": round(int(sz.get("cy")) / 914400, 3)}
        # theme
        for n in sorted(parts):
            if not n.startswith("ppt/theme/"):
                continue
            try:
                troot = ET.fromstring(parts[n])
            except Exception:  # noqa: BLE001
                continue
            fs = troot.find(".//" + A + "fontScheme")
            if fs is not None and not prof["theme"]["fonts"]:
                def fonts_of(tag):
                    el = fs.find(A + tag)
                    if el is None:
                        return {}
                    return {
                        "latin": (el.find(A + "latin").get("typeface") if el.find(A + "latin") is not None else ""),
                        "ea": (el.find(A + "ea").get("typeface") if el.find(A + "ea") is not None else ""),
                        "cs": (el.find(A + "cs").get("typeface") if el.find(A + "cs") is not None else ""),
                    }
                prof["theme"]["fonts"] = {"major": fonts_of("majorFont"), "minor": fonts_of("minorFont")}
            cs = troot.find(".//" + A + "clrScheme")
            if cs is not None and not prof["theme"]["colors"]:
                colors = {}
                for ch in list(cs):
                    cname = _local(ch.tag)
                    for c in list(ch):
                        val = c.get("val") or c.get("lastClr")
                        if val:
                            colors[cname] = val
                prof["theme"]["colors"] = colors
        # layouts
        for n in sorted(parts):
            if not n.startswith("ppt/slideLayouts/"):
                continue
            try:
                lroot = ET.fromstring(parts[n])
            except Exception as e:  # noqa: BLE001
                warnings.append("parse %s failed: %s" % (n, e))
                continue
            cSld = lroot.find(P + "cSld")
            name = (cSld.get("name") if cSld is not None else None) or n.rsplit("/", 1)[-1]
            phs = _ph_inventory_from_xml(lroot)
            types = {p["type"] for p in phs}
            prof["layouts"].append({
                "part": n, "name": name, "type": lroot.get("type") or "",
                "placeholders": phs,
                "has_footer": 15 in types, "has_slide_number": 13 in types, "has_date": 16 in types,
            })
        # masters
        for n in sorted(parts):
            if not n.startswith("ppt/slideMasters/"):
                continue
            try:
                mroot = ET.fromstring(parts[n])
            except Exception:  # noqa: BLE001
                continue
            phs = _ph_inventory_from_xml(mroot)
            types = {p["type"] for p in phs}
            prof["masters"].append({"part": n, "placeholders": phs,
                                    "has_footer": 15 in types, "has_slide_number": 13 in types})
        prof["role_layout_map"] = _recommend_layout_map(prof["layouts"])
        # starting deck slides
        try:
            prels = ET.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
            relmap = {rel.get("Id"): rel.get("Target") for rel in prels.findall("{%s}Relationship" % REL_NS)}
        except Exception:  # noqa: BLE001
            relmap = {}
        slides = []
        for i, sldId in enumerate(pres.findall(P + "sldIdLst/" + P + "sldId")):
            rid = sldId.get(R + "id")
            target = relmap.get(rid, "")
            part = "ppt/" + target if not target.startswith("/") else target[1:]
            if not target:
                continue
            try:
                sroot = ET.fromstring(zf.read(part))
            except Exception:  # noqa: BLE001
                continue
            texts = []
            title = ""
            for sp in sroot.iter(P + "sp"):
                ph = sp.find(P + "nvSpPr/" + P + "nvPr/" + P + "ph")
                t = "".join(el.text or "" for el in sp.iter(A + "t")).strip()
                if not t:
                    continue
                texts.append(t)
                if ph is not None and ph.get("type") in ("title", "ctrTitle") and not title:
                    title = t
            # layout name via slide rels
            layout_name = ""
            rels_name = part.rsplit("/", 1)[0] + "/_rels/" + part.rsplit("/", 1)[-1] + ".rels"
            try:
                srels = ET.fromstring(zf.read(rels_name))
                for rel in srels.findall("{%s}Relationship" % REL_NS):
                    if rel.get("Type", "").endswith("/slideLayout"):
                        lt = rel.get("Target").rsplit("/", 1)[-1]
                        lp = "ppt/slideLayouts/" + lt
                        for lay in prof["layouts"]:
                            if lay["part"] == lp:
                                layout_name = lay["name"]
            except Exception:  # noqa: BLE001
                pass
            slides.append({"index": i + 1, "part": part, "layout": layout_name,
                           "title_preview": title[:80], "text_count": len(texts)})
        prof["starting_deck"] = {"slide_count": len(slides), "slides": slides}
    return prof


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", required=True, help="模板或起始稿 pptx（同一文件）")
    ap.add_argument("--out", required=True)
    ap.add_argument("--label", default=None)
    args = ap.parse_args()

    prof = profile_pptx(args.template, args.label)
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(prof, ensure_ascii=False, indent=1), encoding="utf-8")
    print("OK profile layouts=%d masters=%d parts=%d slides_in_template=%d" % (
        len(prof["layouts"]), len(prof["masters"]), len(prof["part_hashes"]),
        prof["starting_deck"]["slide_count"]))
    print("ROLE_MAP", json.dumps(prof["role_layout_map"], ensure_ascii=False))
    if prof["warnings"]:
        for w in prof["warnings"]:
            print("WARN", w)
    print(str(out))


if __name__ == "__main__":
    main()
