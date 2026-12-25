#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""build_deck.py — 把 plan.json(+facts.json) 构建为可编辑 .pptx。

用法:
    python3 build_deck.py --plan PLAN.json --out deck_v1.pptx
        [--template TEMPLATE.pptx] [--facts FACTS.json] [--work DIR]
        [--version 1] [--force-stdlib]

行为:
  - 优先 python-pptx；缺失时用纯标准库 OOXML 实现（--force-stdlib 可强制后备以自测）。
  - mode="generate": 从模板克隆并新建页面；无模板时用内置默认主题（白底黑字、Arial）。
  - mode="adapt":   克隆起始稿，只改写 plan.edits 指定的占位符/备注/图片，不动母版与版式。
  - 输出 deck_vN.pptx 与 build_log.json（含版式选择、字号回退、告警）。

原则: 不改动母版/slideLayout 定义; 模板字体配色默认继承;
      仅当文本溢出或 plan.font 显式要求时才改字号, 且记入日志;
      图片保持纵横比居中适配; 数字文本必须已存在于 facts/source（由 verify 复核）。
兼容 Python 3.7+。
"""
import argparse
import copy
import hashlib
import json
import math
import re
import shutil
import struct
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

EMU_PER_IN = 914400
PT_TO_EMU = 12700

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

ET.register_namespace("a", A_NS)
ET.register_namespace("r", R_NS)
ET.register_namespace("p", P_NS)

A = "{%s}" % A_NS
R = "{%s}" % R_NS
P = "{%s}" % P_NS


# ---------------------------------------------------------------- 文本度量
def _is_cjk(ch):
    return 0x2E80 <= ord(ch) <= 0x9FFF or 0x3000 <= ord(ch) <= 0x303F or 0xFF00 <= ord(ch) <= 0xFFEF


def units(text):
    return sum(2 if _is_cjk(c) else 1 for c in text)


def est_lines(text, width_emu, font_pt):
    """估算换行后的行数: 每行可容纳约 width/(0.52*pt) 个 ASCII 字符宽。"""
    cap = max(1, int(width_emu / (0.52 * font_pt * PT_TO_EMU)))
    n = 0
    for seg in (text or "").split("\n"):
        n += max(1, math.ceil(units(seg) / cap))
    return n


def est_height(text, width_emu, font_pt, line_spacing=1.25):
    return est_lines(text, width_emu, font_pt) * font_pt * line_spacing * PT_TO_EMU


def shrink_to_fit(text, width_emu, height_emu, font_pt, min_pt=14):
    pt = font_pt
    while pt > min_pt and est_height(text, width_emu, pt) > height_emu:
        pt -= 1
    return pt


def png_size(path):
    """纯标准库读取 PNG 宽高（IHDR）。非 PNG 返回 None。"""
    try:
        with open(path, "rb") as f:
            head = f.read(33)
        if head[:8] != b"\x89PNG\r\n\x1a\n":
            return None
        w, h = struct.unpack(">II", head[16:24])
        return w, h
    except Exception:  # noqa: BLE001
        return None


# ---------------------------------------------------------------- 几何布局
class LayoutBox:
    def __init__(self, w_in, h_in, margin=0.6):
        self.W = int(w_in * EMU_PER_IN)
        self.H = int(h_in * EMU_PER_IN)
        self.m = int(margin * EMU_PER_IN)
        self.title_top = int(0.05 * self.H)
        self.title_h = int(0.16 * self.H)
        self.body_top = int(0.24 * self.H)
        self.body_h = int(0.66 * self.H)

    def title_box(self):
        return dict(x=self.m, y=self.title_top, w=self.W - 2 * self.m, h=self.title_h)

    def body_box(self, side="full", ratio=0.45):
        if side == "left":
            w = int((self.W - 2 * self.m) * (1 - ratio) - int(0.2 * self.m))
            return dict(x=self.m, y=self.body_top, w=w, h=self.body_h)
        if side == "right":
            w = int((self.W - 2 * self.m) * ratio)
            x = self.W - self.m - w
            return dict(x=x, y=self.body_top, w=w, h=self.body_h)
        return dict(x=self.m, y=self.body_top, w=self.W - 2 * self.m, h=self.body_h)

    def caption_box(self, pic_box):
        cap_h = int(0.35 * EMU_PER_IN)
        return dict(x=pic_box["x"], y=pic_box["y"] + pic_box["h"] + int(0.08 * EMU_PER_IN),
                    w=pic_box["w"], h=cap_h)


def fit_rect(box, img_w, img_h):
    """保持纵横比、居中放入 box，返回 (x,y,w,h)。"""
    if not img_w or not img_h:
        return box["x"], box["y"], box["w"], box["h"]
    scale = min(box["w"] / img_w, box["h"] / img_h)
    w, h = int(img_w * scale), int(img_h * scale)
    x = box["x"] + (box["w"] - w) // 2
    y = box["y"] + (box["h"] - h) // 2
    return x, y, w, h


# ---------------------------------------------------------------- 后备 OOXML 片段
def _mk_sp(shape_id, name, box, paragraphs, font_pt, bold=False, color="1A1A1A",
           latin="Arial", ea=None, sz_override=None, wrap=True, align="l", sp_alpha=None, bullet=True):
    """构造一个文本框 sp 元素。paragraphs: [[level, text], ...]"""
    sp = ET.Element(P + "sp")
    nv = ET.SubElement(sp, P + "nvSpPr")
    ET.SubElement(nv, P + "cNvPr").set("id", str(shape_id))
    ET.SubElement(nv, P + "cNvPr").set("name", name)
    ET.SubElement(nv, P + "cNvSpPr")
    ET.SubElement(nv, P + "nvPr")
    spPr = ET.SubElement(sp, P + "spPr")
    xfrm = ET.SubElement(spPr, "a:xfrm")
    off = ET.SubElement(xfrm, "a:off")
    off.set("x", str(int(box["x"])))
    off.set("y", str(int(box["y"])))
    ext = ET.SubElement(xfrm, "a:ext")
    ext.set("cx", str(int(box["w"])))
    ext.set("cy", str(int(box["h"])))
    geom = ET.SubElement(spPr, "a:prstGeom")
    geom.set("prst", "rect")
    ET.SubElement(geom, "a:avLst")
    tx = ET.SubElement(sp, P + "txBody")
    bodyPr = ET.SubElement(tx, "a:bodyPr")
    bodyPr.set("wrap", "square" if wrap else "none")
    if align == "c":
        bodyPr.set("anchorCtr", "1")
    ET.SubElement(tx, "a:lstStyle")
    for level, text in paragraphs:
        ap = ET.SubElement(tx, "a:p")
        apPr = ET.SubElement(ap, "a:pPr")
        if bullet:
            if level == 0:
                apPr.set("marL", "228600")
                apPr.set("indent", "-228600")
                ET.SubElement(apPr, "a:buFont").set("typeface", "Arial")
                ET.SubElement(apPr, "a:buChar").set("char", "•")
            else:
                apPr.set("marL", "457200")
                apPr.set("indent", "-228600")
                ET.SubElement(apPr, "a:buFont").set("typeface", "Arial")
                ET.SubElement(apPr, "a:buChar").set("char", "–")
        apPr.set("algn", align)
        ar = ET.SubElement(ap, "a:r")
        rPr = ET.SubElement(ar, "a:rPr")
        rPr.set("lang", "zh-CN")
        rPr.set("sz", str(int((sz_override or font_pt) * 100)))
        if bold:
            rPr.set("b", "1")
        fill = ET.SubElement(rPr, "a:solidFill")
        ET.SubElement(fill, "a:srgbClr").set("val", color)
        if latin:
            lf = ET.SubElement(rPr, "a:latin")
            lf.set("typeface", latin)
        if ea:
            eaEl = ET.SubElement(rPr, "a:ea")
            eaEl.set("typeface", ea)
        ET.SubElement(ar, "a:t").text = text
    return sp


def _mk_pic(shape_id, name, box, r_id):
    pic = ET.Element(P + "pic")
    nv = ET.SubElement(pic, P + "nvPicPr")
    cNvPr = ET.SubElement(nv, P + "cNvPr")
    cNvPr.set("id", str(shape_id))
    cNvPr.set("name", name)
    ET.SubElement(nv, P + "cNvPicPr")
    ET.SubElement(nv, P + "nvPr")
    blip = ET.SubElement(pic, P + "blipFill")
    ET.SubElement(blip, "a:blip").set(R + "embed", r_id)
    stretch = ET.SubElement(blip, "a:stretch")
    ET.SubElement(stretch, "a:fillRect")
    spPr = ET.SubElement(pic, P + "spPr")
    xfrm = ET.SubElement(spPr, "a:xfrm")
    off = ET.SubElement(xfrm, "a:off")
    off.set("x", str(int(box["x"])))
    off.set("y", str(int(box["y"])))
    ext = ET.SubElement(xfrm, "a:ext")
    ext.set("cx", str(int(box["w"])))
    ext.set("cy", str(int(box["h"])))
    geom = ET.SubElement(spPr, "a:prstGeom")
    geom.set("prst", "rect")
    ET.SubElement(geom, "a:avLst")
    return pic


def _slide_xml(w_in, h_in, title, subtitle, bullets, bullets_box, bullets_pt, pic_meta, caption,
               font_pt, title_pt, latin, ea, img_r_id, color):
    lb = LayoutBox(w_in, h_in)
    spTree = ET.Element(P + "spTree")
    nv = ET.SubElement(spTree, P + "nvGrpSpPr")
    ET.SubElement(nv, P + "cNvPr").set("id", "1")
    ET.SubElement(nv, P + "cNvPr").set("name", "")
    ET.SubElement(nv, P + "cNvGrpSpPr")
    ET.SubElement(nv, P + "nvPr")
    ET.SubElement(spTree, P + "grpSpPr")
    sid = 2
    if title:
        spTree.append(_mk_sp(sid, "Title", lb.title_box(), [[0, title]], title_pt, bold=True, latin=latin, ea=ea,
                             bullet=False))
        sid += 1
    if subtitle:
        sub_box = dict(x=lb.m, y=lb.title_top + lb.title_h, w=lb.W - 2 * lb.m, h=lb.body_top - lb.title_top - lb.title_h)
        spTree.append(_mk_sp(sid, "Subtitle", sub_box, [[0, subtitle]], font_pt, latin=latin, ea=ea, color="444444",
                             bullet=False))
        sid += 1
    if bullets:
        spTree.append(_mk_sp(sid, "Body", bullets_box, bullets, bullets_pt, latin=latin, ea=ea))
        sid += 1
    if pic_meta:
        box = pic_meta["box"]
        spTree.append(_mk_pic(sid, pic_meta["name"], box, img_r_id))
        sid += 1
        if caption:
            cap_font = max(10, min(int(round((font_pt or 18) * 0.62)), 14))
            cap_box = pic_meta.get("caption_box")
            if cap_box is None:
                cap_h = max(int(0.35 * EMU_PER_IN),
                            est_lines(caption, box["w"], cap_font) * cap_font * 1.25 * PT_TO_EMU)
                cap_box = dict(x=int(box["x"]), y=int(box["y"] + box["h"] + int(0.06 * EMU_PER_IN)),
                               w=int(box["w"]), h=int(cap_h))
            spTree.append(_mk_sp(sid, "Caption", cap_box, [[0, caption]], cap_font,
                                 latin=latin, ea=ea, color="555555", bullet=False))
            sid += 1
    sld = ET.Element(P + "sld")
    cSld = ET.SubElement(sld, P + "cSld")
    cSld.append(spTree)
    ET.SubElement(sld, P + "clrMapOvr").append(ET.Element(A + "masterClrMapping"))
    return sld


def _notes_xml(notes_text, latin="Arial", ea=None):
    notes = ET.Element(P + "notes")
    cSld = ET.SubElement(notes, P + "cSld")
    spTree = ET.SubElement(cSld, P + "spTree")
    nv = ET.SubElement(spTree, P + "nvGrpSpPr")
    ET.SubElement(nv, P + "cNvPr").set("id", "1")
    ET.SubElement(nv, P + "cNvPr").set("name", "")
    ET.SubElement(nv, P + "cNvGrpSpPr")
    ET.SubElement(nv, P + "nvPr")
    ET.SubElement(spTree, P + "grpSpPr")
    sp = ET.Element(P + "sp")
    nv2 = ET.SubElement(sp, P + "nvSpPr")
    ET.SubElement(nv2, P + "cNvPr").set("id", "2")
    ET.SubElement(nv2, P + "cNvPr").set("name", "Notes")
    ET.SubElement(nv2, P + "cNvSpPr")
    nvpr = ET.SubElement(nv2, P + "nvPr")
    ph = ET.SubElement(nvpr, P + "ph")
    ph.set("type", "body")
    ph.set("idx", "1")
    spTree.append(sp)
    spPr = ET.SubElement(sp, P + "spPr")
    xfrm = ET.SubElement(spPr, "a:xfrm")
    off = ET.SubElement(xfrm, "a:off")
    off.set("x", "685800")
    off.set("y", "685800")
    ext = ET.SubElement(xfrm, "a:ext")
    ext.set("cx", "5943600")
    ext.set("cy", "4800600")
    geom = ET.SubElement(spPr, "a:prstGeom")
    geom.set("prst", "rect")
    ET.SubElement(geom, "a:avLst")
    tx = ET.SubElement(sp, P + "txBody")
    ET.SubElement(tx, "a:bodyPr")
    ET.SubElement(tx, "a:lstStyle")
    for para in (notes_text or "").split("\n"):
        ap = ET.SubElement(tx, "a:p")
        if para.strip():
            ar = ET.SubElement(ap, "a:r")
            rPr = ET.SubElement(ar, "a:rPr")
            rPr.set("lang", "zh-CN")
            rPr.set("sz", "1200")
            lf = ET.SubElement(rPr, "a:latin")
            lf.set("typeface", latin)
            if ea:
                eaEl = ET.SubElement(rPr, "a:ea")
                eaEl.set("typeface", ea)
            ET.SubElement(ar, "a:t").text = para
    ET.SubElement(notes, P + "clrMapOvr").append(ET.Element(A + "masterClrMapping"))
    return notes


# ---------------------------------------------------------------- 默认主题（无模板时）
DEFAULT_MASTER = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>
  <p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
  <p:sp><p:nvSpPr><p:cNvPr id="2" name="Title Placeholder 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>
  <p:sp><p:nvSpPr><p:cNvPr id="3" name="Body Placeholder 1"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>
  </p:spTree></p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
  <p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles>
</p:sldMaster>"""

DEFAULT_LAYOUT = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank">
  <p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>"""

DEFAULT_THEME = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Default">
<a:themeElements><a:clrScheme name="Default"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F497D"/></a:dk2><a:lt2><a:srgbClr val="EEECE1"/></a:lt2><a:accent1><a:srgbClr val="4F81BD"/></a:accent1><a:accent2><a:srgbClr val="C0504D"/></a:accent2><a:accent3><a:srgbClr val="9BBB59"/></a:accent3><a:accent4><a:srgbClr val="8064A2"/></a:accent4><a:accent5><a:srgbClr val="4BACC6"/></a:accent5><a:accent6><a:srgbClr val="F79646"/></a:accent6><a:hlink><a:srgbClr val="0000FF"/></a:hlink><a:folHlink><a:srgbClr val="800080"/></a:folHlink></a:clrScheme>
<a:fontScheme name="Default"><a:majorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>
<a:fmtScheme name="Default"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements>
<a:objectDefaults/><a:extraClrSchemeLst/>
</a:theme>"""

CT_BASE = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Default Extension="png" ContentType="image/png"/>
<Default Extension="jpeg" ContentType="image/jpeg"/>
<Default Extension="jpg" ContentType="image/jpeg"/>
<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
</Types>"""


def _default_presentation(w_in, h_in):
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
        '<p:sldIdLst/>'
        '<p:sldSz cx="{w}" cy="{h}" type="screen16x9"/>'
        '<p:notesSz cx="6858000" cy="9144000"/>'
        '</p:presentation>'
    ).format(w=int(w_in * EMU_PER_IN), h=int(h_in * EMU_PER_IN))


def _write_xml(elt):
    return ET.tostring(elt, encoding="unicode")


def _rel_xml(pairs):
    """pairs: [(id, type, target)]"""
    parts = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
             '<Relationships xmlns="%s">' % REL_NS]
    for rid, rtype, target in pairs:
        parts.append('<Relationship Id="%s" Type="%s" Target="%s"/>' % (rid, rtype, target))
    parts.append("</Relationships>")
    return "".join(parts)


REL_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
REL_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
REL_NOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
REL_NOTES_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster"
REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
REL_THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
REL_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"

try:
    from pptx.util import Pt, Emu  # noqa: F401  (python-pptx 可用时)
except ImportError:
    Pt = None
    Emu = None

# python-pptx 占位符类型枚举值（PP_PLACEHOLDER）
PH_TITLE = 1
PH_CENTER_TITLE = 3
PH_SUBTITLE = 4
PH_BODY = 2
PH_OBJECT = 7
PH_PICTURE = 18


# ---------------------------------------------------------------- 后备实现（纯标准库）
class FallbackDeck:
    def __init__(self, template_path, work_dir, force=False, keep_slides=False):
        self.work = Path(work_dir)
        self.work.mkdir(parents=True, exist_ok=True)
        self.template = Path(template_path) if template_path else None
        self.files = {}          # 包内路径 -> bytes 或 str
        self.slide_ids = []      # presentation.xml 中的 rIds（字符串）
        self.slide_index = []    # 已有 slideN 文件序号（int），与 rId 顺序对应
        self.slide_order = []    # [(rId, part_path, sldId)]，presentation 顺序
        self.layout_rids = {}    # layout 名 -> rId（来自 slideMaster1.xml.rels）
        self.slide_size = (13.333, 7.5)
        self.media_seq = 0
        self.has_notes_master = False
        self.keep_slides = keep_slides
        self._load()

    def _load(self):
        if self.template:
            if not self.template.exists():
                raise FileNotFoundError("template not found: %s" % self.template)
            with zipfile.ZipFile(self.template) as zf:
                for n in zf.namelist():
                    data = zf.read(n)
                    try:
                        self.files[n] = data.decode("utf-8")
                    except UnicodeDecodeError:
                        self.files[n] = data
            # 解析幻灯片列表与版式
            pres = ET.fromstring(self.files["ppt/presentation.xml"])
            sz = pres.find(P + "sldSz")
            if sz is not None:
                cx, cy = int(sz.get("cx")), int(sz.get("cy"))
                self.slide_size = (cx / EMU_PER_IN, cy / EMU_PER_IN)
            self.slide_ids = [e.get(R + "id") for e in pres.findall(P + "sldIdLst/" + P + "sldId")]
            rels = ET.fromstring(self.files["ppt/_rels/presentation.xml.rels"])
            tmap = {rel.get("Id"): rel.get("Target") for rel in rels.findall("{%s}Relationship" % REL_NS)}
            # 现有页清单（presentation 顺序）
            self.slide_order = []
            for sldId in pres.findall(P + "sldIdLst/" + P + "sldId"):
                rid = sldId.get(R + "id")
                tgt = tmap.get(rid, "")
                if tgt:
                    self.slide_order.append((rid, "ppt/" + tgt, sldId.get("id")))
            if self.keep_slides:
                # 保留起始稿的全部页：记录已有 slide 序号与 media 序号
                nums = []
                for n in self.files:
                    m = re.match(r"ppt/slides/slide(\d+)\.xml$", n)
                    if m:
                        nums.append(int(m.group(1)))
                self.slide_index = sorted(nums)
                mnums = []
                for n in self.files:
                    m = re.match(r"ppt/media/image(\d+)\.", n)
                    if m:
                        mnums.append(int(m.group(1)))
                self.media_seq = max(mnums) if mnums else 0
            # 清除模板自带样例页（仅删页，母版/版式/主题保留）
            if self.slide_ids and not self.keep_slides:
                lst = pres.find(P + "sldIdLst")
                for e in list(lst):
                    lst.remove(e)
                self.files["ppt/presentation.xml"] = ET.tostring(pres, encoding="unicode")
                for name in list(self.files):
                    if re.match(r"ppt/slides/slide\d+\.xml$", name) or \
                            re.match(r"ppt/slides/_rels/slide\d+\.xml\.rels$", name) or \
                            re.match(r"ppt/notesSlides/notesSlide\d+\.xml$", name) or \
                            re.match(r"ppt/notesSlides/_rels/notesSlide\d+\.xml\.rels$", name):
                        del self.files[name]
                prels = ET.fromstring(self.files["ppt/_rels/presentation.xml.rels"])
                for rel in list(prels.findall("{%s}Relationship" % REL_NS)):
                    if rel.get("Type", "").endswith("/slide") and (rel.get("Target") or "").startswith("slides/"):
                        prels.remove(rel)
                self.files["ppt/_rels/presentation.xml.rels"] = ET.tostring(prels, encoding="unicode")
                self.slide_ids = []
            master_target = None
            for rid, tgt in tmap.items():
                if tgt.endswith("/slideMaster1.xml"):
                    master_target = tgt
            if master_target and master_target.startswith("slideMasters/"):
                mrels_name = "ppt/slideMasters/_rels/%s.rels" % master_target.rsplit("/", 1)[1]
                if mrels_name in self.files:
                    mrels = ET.fromstring(self.files[mrels_name])
                    lt = {rel.get("Id"): rel.get("Target") for rel in mrels.findall("{%s}Relationship" % REL_NS)}
                    for rid, tgt in lt.items():
                        if "slideLayout" in tgt:
                            lname = "ppt/" + tgt.replace("../", "")
                            if lname in self.files:
                                name = self._layout_name(lname)
                                self.layout_rids[name] = rid
            # notesMaster 是否存在
            self.has_notes_master = any("notesMaster" in t for t in tmap.values())
        else:
            self.files = {
                "[Content_Types].xml": CT_BASE,
                "_rels/.rels": _rel_xml([
                    ("rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
                     "ppt/presentation.xml")]),
                "ppt/presentation.xml": _default_presentation(*self.slide_size),
                "ppt/_rels/presentation.xml.rels": _rel_xml([
                    ("rId1", REL_MASTER, "slideMasters/slideMaster1.xml"),
                    ("rId2", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
                     "theme/theme1.xml")]),
                "ppt/slideMasters/slideMaster1.xml": DEFAULT_MASTER,
                "ppt/slideMasters/_rels/slideMaster1.xml.rels": _rel_xml([
                    ("rId1", REL_LAYOUT, "../slideLayouts/slideLayout1.xml"),
                    ("rId2", REL_THEME, "../theme/theme1.xml")]),
                "ppt/slideLayouts/slideLayout1.xml": DEFAULT_LAYOUT,
                "ppt/theme/theme1.xml": DEFAULT_THEME,
            }
            self.layout_rids = {"blank": "rId1"}
            self.slide_ids = []

    def _layout_name(self, layout_path):
        try:
            root = ET.fromstring(self.files[layout_path])
            cs = root.find(P + "cSld")
            return cs.get("name") or "blank"
        except Exception:  # noqa: BLE001
            return "blank"

    def _best_layout_rid(self, role):
        want = {
            "title": ["title slide", "title", "标题幻灯片", "标题"],
            "section": ["section header", "section", "节标题", "章节"],
            "content": ["title and content", "content", "title and text", "标题和内容", "标题与内容"],
            "two_content": ["two content", "2 content", "comparison", "两栏内容", "比较"],
            "picture": ["picture with caption", "picture", "图片与标题", "图片"],
            "title_only": ["title only", "仅标题", "section header"],
            "blank": ["blank", "空白"],
        }.get(role, ["title and content", "content"])
        names = {n.lower(): rid for n, rid in self.layout_rids.items()}
        for w in want:
            for n, rid in names.items():
                if w in n:
                    return rid
        # 兜底：任何含 body 占位符的版式
        for rid in self.layout_rids.values():
            if self._layout_has_body(rid):
                return rid
        return next(iter(self.layout_rids.values()), "rId1")

    def _layout_has_body(self, rid):
        for path in self.files:
            if path.startswith("ppt/slideLayouts/"):
                root = ET.fromstring(self.files[path])
                for ph in root.iter(P + "ph"):
                    if ph.get("type") == "body":
                        return True
        return False

    def _add_media(self, img_path):
        ext = Path(img_path).suffix.lower().lstrip(".") or "png"
        self.media_seq += 1
        name = "ppt/media/image%d.%s" % (self.media_seq, ext)
        self.files[name] = Path(img_path).read_bytes()
        ctype = "image/jpeg" if ext in ("jpg", "jpeg") else "image/png"
        self._ensure_default(ext, ctype)
        return name

    def _ensure_default(self, ext, ctype):
        root = ET.fromstring(self.files["[Content_Types].xml"])
        for d in root.findall("{%s}Default" % CT_NS):
            if d.get("Extension") == ext:
                return
        el = ET.SubElement(root, "{%s}Default" % CT_NS)
        el.set("Extension", ext)
        el.set("ContentType", ctype)
        self.files["[Content_Types].xml"] = ET.tostring(root, encoding="unicode")

    def _ensure_override(self, part, ctype):
        root = ET.fromstring(self.files["[Content_Types].xml"])
        for o in root.findall("{%s}Override" % CT_NS):
            if o.get("PartName") == part:
                return
        el = ET.SubElement(root, "{%s}Override" % CT_NS)
        el.set("PartName", part)
        el.set("ContentType", ctype)
        self.files["[Content_Types].xml"] = ET.tostring(root, encoding="unicode")

    def add_slide(self, role, title, subtitle, bullets, pic_file, caption,
                  notes, font_pt, title_pt, latin, ea, slide_kind="", table=None):
        n = max(self.slide_index, default=0) + 1
        self.slide_index.append(n)
        w_in, h_in = self.slide_size
        # 图片
        img_r_id = None
        media_name = None
        if pic_file and Path(pic_file).exists():
            media_name = self._add_media(pic_file)
        # 几何：按角色
        lb = LayoutBox(w_in, h_in)
        pic_meta = None
        bullets_box = lb.body_box("full")
        bullets_fitted = False
        if role in ("title",):
            # 标题页通常无正文；若 plan 明确给了 bullets 仍落到正文区，避免静默丢内容
            if not bullets:
                bullets = None
        elif role in ("two_content", "picture", "content"):
            if pic_file and Path(pic_file).exists():
                if role == "picture":
                    box = lb.body_box("full")
                else:
                    box = lb.body_box("right")
                    bullets_box = lb.body_box("left")
                if caption:
                    cap_font = max(10, min(int(round((font_pt or 18) * 0.62)), 14))
                    cap_h = max(int(0.35 * EMU_PER_IN),
                                est_lines(caption, box["w"], cap_font) * cap_font * 1.25 * PT_TO_EMU)
                    col_box = dict(box)
                    box = dict(box)
                    box["h"] = int(max(int(0.3 * EMU_PER_IN), box["h"] - cap_h))
                iw, ih = png_size(pic_file) or (1, 1)
                x, y, w, h = fit_rect(box, iw, ih)
                pic_meta = {"name": "Fig", "box": dict(x=x, y=y, w=w, h=h)}
                if caption:
                    pic_meta["caption_box"] = dict(x=int(col_box["x"]), y=int(y + h + int(0.06 * EMU_PER_IN)),
                                                   w=int(col_box["w"]), h=int(cap_h))
                if role == "picture":
                    bullets = None
                elif bullets:
                    bullets_box = lb.body_box("left")
                    self._fit_bullets(bullets, bullets_box, font_pt)
                    bullets_fitted = True
            elif role == "two_content":
                bullets_box = lb.body_box("left")
        if bullets is not None and not bullets_fitted:
            bullets_pt = self._fit_bullets(bullets, bullets_box, font_pt)
        else:
            bullets_pt = self._fit_bullets(bullets, bullets_box, font_pt) if bullets else font_pt
        sld = _slide_xml(w_in, h_in, title, subtitle, bullets, bullets_box, bullets_pt, pic_meta, caption,
                         font_pt, title_pt, latin, ea, "rId2", "1A1A1A")
        if table:
            spTree = sld.find(P + "cSld/" + P + "spTree")
            tbox = lb.body_box("full")
            gf = _table_graphic_frame(20, tbox, table, font_pt, latin, ea)
            if gf is not None:
                spTree.append(gf)
                tcap = table.get("caption")
                if tcap:
                    cap_font = max(10, min(int(round((font_pt or 18) * 0.62)), 14))
                    cap_box = dict(x=int(tbox["x"]), y=int(tbox["y"] + tbox["h"] - int(0.1 * EMU_PER_IN)),
                                   w=int(tbox["w"]), h=int(0.4 * EMU_PER_IN))
                    spTree.append(_mk_sp(21, "Table Caption", cap_box, [[0, tcap]], cap_font,
                                         latin=latin, ea=ea, color="555555", bullet=False))
        slide_xml = _write_xml(sld)
        # rels
        pairs = [("rId1", REL_LAYOUT, "../slideLayouts/slideLayout1.xml" if not self.template else None)]
        if self.template:
            pairs = [("rId1", REL_LAYOUT, self._layout_target(self._best_layout_rid(role)))]
        if media_name:
            pairs.append(("rId2", REL_IMAGE, "../media/" + media_name.rsplit("/", 1)[1]))
        pairs.append(("rId10", REL_NOTES, "../notesSlides/notesSlide%d.xml" % n))
        self.files["ppt/slides/slide%d.xml" % n] = slide_xml
        self.files["ppt/slides/_rels/slide%d.xml.rels" % n] = _rel_xml(pairs)
        # notes
        notes_xml = _write_xml(_notes_xml(notes, latin, ea))
        self.files["ppt/notesSlides/notesSlide%d.xml" % n] = notes_xml
        npairs = [("rId1", REL_SLIDE, "../slides/slide%d.xml" % n)]
        if self.has_notes_master:
            npairs.insert(0, ("rId0", REL_NOTES_MASTER, "../notesMaster/notesMaster1.xml"))
        self.files["ppt/notesSlides/_rels/notesSlide%d.xml.rels" % n] = _rel_xml(npairs)
        self._ensure_override("/ppt/slides/slide%d.xml" % n,
                              "application/vnd.openxmlformats-officedocument.presentationml.slide+xml")
        self._ensure_override("/ppt/notesSlides/notesSlide%d.xml" % n,
                              "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml")
        # 注册到 presentation
        pres = ET.fromstring(self.files["ppt/presentation.xml"])
        lst = pres.find(P + "sldIdLst")
        e = ET.SubElement(lst, P + "sldId")
        e.set("id", str(255 + n))
        e.set(R + "id", "rId%d" % (100 + n))
        self.files["ppt/presentation.xml"] = ET.tostring(pres, encoding="unicode")
        prels = ET.fromstring(self.files["ppt/_rels/presentation.xml.rels"])
        rel = ET.SubElement(prels, "{%s}Relationship" % REL_NS)
        rel.set("Id", "rId%d" % (100 + n))
        rel.set("Type", REL_SLIDE)
        rel.set("Target", "slides/slide%d.xml" % n)
        self.files["ppt/_rels/presentation.xml.rels"] = ET.tostring(prels, encoding="unicode")
        return n

    def _layout_target(self, rid):
        for path in ("ppt/slideMasters/_rels/slideMaster1.xml.rels",):
            if path not in self.files:
                continue
            rels = ET.fromstring(self.files[path])
            for rel in rels.findall("{%s}Relationship" % REL_NS):
                if rel.get("Id") == rid:
                    tgt = rel.get("Target")
                    return "../slideLayouts/" + tgt.rsplit("/", 1)[1]
        return "../slideLayouts/slideLayout1.xml"

    def _fit_bullets(self, bullets, box, font_pt):
        pt = font_pt
        while pt > 14:
            total = sum(est_lines(t, box["w"] - (int(0.3 * EMU_PER_IN) if lv else 0), pt)
                        for lv, t in bullets)
            if total * pt * 1.25 * PT_TO_EMU <= box["h"]:
                break
            pt -= 1
        return pt

    # ---------------- adapt（纯标准库 OOXML 编辑，保留母版/版式/主题） ----------------
    def _slide_root(self, idx0):
        rid, part, sid = self.slide_order[idx0]
        return rid, part, ET.fromstring(self.files[part])

    def _store_slide(self, part, root):
        self.files[part] = _write_xml(root)

    @staticmethod
    def _find_shape_by_ph(root, raw_types=None, idx=None, prefer_idx_ge=None):
        for sp in root.iter(P + "sp"):
            ph = sp.find(P + "nvSpPr/" + P + "nvPr/" + P + "ph")
            if ph is None:
                continue
            rt = ph.get("type", "obj")
            pi = int(ph.get("idx", "0"))
            if raw_types is not None and rt not in raw_types:
                continue
            if idx is not None and pi != idx:
                continue
            if prefer_idx_ge is not None and pi < prefer_idx_ge:
                continue
            return sp
        return None

    @staticmethod
    def _set_txbody_text(sp, paragraphs):
        tx = sp.find(P + "txBody")
        if tx is None:
            return False
        a_ps = tx.findall(A + "p")
        tmpl_ppr = None
        if a_ps:
            p0 = a_ps[0]
            tmpl_ppr = p0.find(A + "pPr")
            tmpl_rpr = p0.find(A + "r/" + A + "rPr")
        else:
            tmpl_rpr = None
        for p in a_ps:
            tx.remove(p)
        for lvl, text in paragraphs:
            ap = ET.SubElement(tx, A + "p")
            if tmpl_ppr is not None:
                ppr = copy.deepcopy(tmpl_ppr)
                if lvl:
                    ppr.set("lvl", str(lvl))
                ap.append(ppr)
            elif lvl:
                ppr = ET.SubElement(ap, A + "pPr")
                ppr.set("lvl", str(lvl))
            ar = ET.SubElement(ap, A + "r")
            if tmpl_rpr is not None:
                rpr = copy.deepcopy(tmpl_rpr)
                for el in list(rpr):
                    if el.tag in (A + "t",):
                        rpr.remove(el)
                ar.append(rpr)
            else:
                rpr = ET.SubElement(ar, A + "rPr")
                rpr.set("lang", "zh-CN")
            ET.SubElement(ar, A + "t").text = text
        return True

    def _rels_path(self, part):
        d, f = part.rsplit("/", 1)
        return d + "/_rels/" + f + ".rels"

    def _read_rels(self, part):
        rp = self._rels_path(part)
        if rp not in self.files:
            return None, []
        root = ET.fromstring(self.files[rp])
        return root, root.findall("{%s}Relationship" % REL_NS)

    def _write_rels(self, part, root):
        self.files[self._rels_path(part)] = ET.tostring(root, encoding="unicode")

    def _next_rid(self, rels):
        nums = []
        for rel in rels:
            m = re.match(r"rId(\d+)$", rel.get("Id") or "")
            if m:
                nums.append(int(m.group(1)))
        return "rId%d" % ((max(nums) if nums else 0) + 1)

    def adapt_set_title(self, idx0, text):
        rid, part, root = self._slide_root(idx0)
        sp = self._find_shape_by_ph(root, raw_types=("title", "ctrTitle"))
        if sp is None:
            sp = self._find_shape_by_ph(root, idx=0)
        if sp is None:
            return False
        self._set_txbody_text(sp, [[0, text]])
        self._store_slide(part, root)
        return True

    def adapt_set_body(self, idx0, paragraphs):
        rid, part, root = self._slide_root(idx0)
        sp = self._find_shape_by_ph(root, raw_types=("body", "obj"))
        if sp is None:
            return False
        self._set_txbody_text(sp, paragraphs)
        self._store_slide(part, root)
        return True

    def adapt_set_caption(self, idx0, text):
        rid, part, root = self._slide_root(idx0)
        sp = self._find_shape_by_ph(root, raw_types=("subTitle",))
        if sp is None:
            sp = self._find_shape_by_ph(root, raw_types=("body", "obj"), prefer_idx_ge=2)
        if sp is None:
            sp = self._find_shape_by_ph(root, raw_types=("body", "obj"), idx=2)
        if sp is None:
            return False
        self._set_txbody_text(sp, [[0, text]])
        self._store_slide(part, root)
        return True

    def adapt_set_notes(self, idx0, notes_text):
        rid, part, root = self._slide_root(idx0)
        rels_root, rels = self._read_rels(part)
        notes_part = None
        for rel in rels:
            if (rel.get("Type") or "").endswith("/notesSlide"):
                notes_part = "ppt/" + (rel.get("Target") or "").replace("../", "")
                break
        paragraphs = [[0, t] for t in (notes_text or "").split("\n")]
        if notes_part and notes_part in self.files:
            nroot = ET.fromstring(self.files[notes_part])
            sp = None
            for s in nroot.iter(P + "sp"):
                ph = s.find(P + "nvSpPr/" + P + "nvPr/" + P + "ph")
                if ph is not None and ph.get("type") in (None, "body"):
                    sp = s
                    break
            if sp is not None:
                self._set_txbody_text(sp, paragraphs)
                self.files[notes_part] = _write_xml(nroot)
                return True
            # 无 body 占位符的 notes：直接替换文本
            return False
        # 新建 notesSlide 部件
        m = re.search(r"slide(\d+)\.xml$", part)
        snum = int(m.group(1)) if m else (idx0 + 1)
        existing = [int(x) for x in re.findall(r"notesSlide(\d+)\.xml", "\n".join(self.files.keys()))]
        nnum = (max(existing) if existing else 0) + 1
        notes_part = "ppt/notesSlides/notesSlide%d.xml" % nnum
        self.files[notes_part] = _write_xml(_notes_xml(notes_text or ""))
        # notesSlide rels
        npairs = []
        if self.has_notes_master:
            npairs.append(("rId1", REL_NOTES_MASTER, "../notesMaster/notesMaster1.xml"))
        npairs.append(("rId2", REL_SLIDE, "../slides/slide%d.xml" % snum))
        self.files[self._rels_path(notes_part)] = _rel_xml(npairs)
        self._ensure_override("/" + notes_part,
                              "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml")
        # slide -> notesSlide 关系
        if rels_root is None:
            rels_root = ET.Element("{%s}Relationships" % REL_NS)
        new_id = self._next_rid(rels)
        rel = ET.SubElement(rels_root, "{%s}Relationship" % REL_NS)
        rel.set("Id", new_id)
        rel.set("Type", REL_NOTES)
        rel.set("Target", "../notesSlides/notesSlide%d.xml" % nnum)
        self._write_rels(part, rels_root)
        return True

    def adapt_replace_picture(self, idx0, file_path):
        rid, part, root = self._slide_root(idx0)
        pics = list(root.iter(P + "pic"))
        if not pics:
            return False
        pic = pics[0]
        blip = pic.find(P + "blipFill/" + A + "blip")
        if blip is None:
            return False
        embed = blip.get(R + "embed")
        rels_root, rels = self._read_rels(part)
        if rels_root is None:
            return False
        target_rel = None
        for rel in rels:
            if rel.get("Id") == embed:
                target_rel = rel
                break
        if target_rel is None:
            return False
        old_target = target_rel.get("Target") or ""
        old_media = "ppt/" + old_target.replace("../", "")
        old_ext = old_media.rsplit(".", 1)[-1].lower() if "." in old_media else "png"
        new_ext = Path(file_path).suffix.lower().lstrip(".") or "png"
        data = Path(file_path).read_bytes()
        if new_ext == old_ext or (new_ext in ("jpg", "jpeg") and old_ext in ("jpg", "jpeg")):
            self.files[old_media] = data
        else:
            new_media = self._add_media(file_path)  # 增加 ppt/media/imageN.ext
            target_rel.set("Target", "../media/" + new_media.rsplit("/", 1)[-1])
            self._write_rels(part, rels_root)
        return True

    @staticmethod
    def _ph_raw(sp):
        ph = sp.find(P + "nvSpPr/" + P + "nvPr/" + P + "ph")
        if ph is None:
            return None
        return ph.get("type", "obj")

    @staticmethod
    def _style_run(r, act):
        rpr = r.find(A + "rPr")
        if rpr is None:
            rpr = ET.Element(A + "rPr")
            r.insert(0, rpr)
        if act.get("bold") is not None:
            rpr.set("b", "1" if act.get("bold") else "0")
        if act.get("italic") is not None:
            rpr.set("i", "1" if act.get("italic") else "0")
        if act.get("font_pt"):
            rpr.set("sz", str(int(round(float(act["font_pt"]) * 100))))
        if act.get("color"):
            for sf in rpr.findall(A + "solidFill"):
                rpr.remove(sf)
            sf = ET.Element(A + "solidFill")
            clr = ET.SubElement(sf, A + "srgbClr")
            clr.set("val", str(act["color"]).lstrip("#").upper())
            pos = len(rpr)
            for i, child in enumerate(list(rpr)):
                if child.tag in (A + "latin", A + "ea", A + "cs", A + "sym",
                                 A + "hlinkClick", A + "hlinkMouseOver"):
                    pos = i
                    break
            rpr.insert(pos, sf)

    def adapt_set_style(self, idx0, act):
        rid, part, root = self._slide_root(idx0)
        target = (act.get("target") or "body").lower()
        if target == "title":
            sps = [sp for sp in root.iter(P + "sp") if self._ph_raw(sp) in ("title", "ctrTitle")]
        elif target == "body":
            sps = [sp for sp in root.iter(P + "sp") if self._ph_raw(sp) in ("body", "obj")]
        elif target == "caption":
            sps = [sp for sp in root.iter(P + "sp") if self._ph_raw(sp) in ("subTitle", "body", "obj")]
        else:
            sps = list(root.iter(P + "sp"))
        n = 0
        for sp in sps:
            for r in sp.iter(A + "r"):
                self._style_run(r, act)
                n += 1
        if n:
            self._store_slide(part, root)
        return n

    def adapt_move_slide(self, idx0, to_idx0):
        if idx0 < 0 or idx0 >= len(self.slide_order) or to_idx0 < 0 or to_idx0 >= len(self.slide_order):
            return False
        item = self.slide_order.pop(idx0)
        self.slide_order.insert(to_idx0, item)
        rid = item[0]
        pres = ET.fromstring(self.files["ppt/presentation.xml"])
        lst = pres.find(P + "sldIdLst")
        el = None
        for e in list(lst):
            if e.get(R + "id") == rid:
                el = e
                break
        if el is None:
            return False
        lst.remove(el)
        lst.insert(to_idx0, el)
        self.files["ppt/presentation.xml"] = ET.tostring(pres, encoding="unicode")
        return True

    def adapt_add_slide(self, act, font_pt, title_pt, latin, ea):
        role = act.get("role", "content")
        bullets = _normalize_bullets(act.get("bullets") or act.get("paragraphs") or [])
        n = self.add_slide(role, act.get("title"), act.get("subtitle"), bullets, None, None,
                           act.get("notes") or "", font_pt, title_pt, latin, ea)
        rid = "rId%d" % (100 + n)
        # 避免 sldId/@id 与起始稿已有 id 冲突：新页 id 取现有最大值 + 1
        pres = ET.fromstring(self.files["ppt/presentation.xml"])
        lst = pres.find(P + "sldIdLst")
        ids, target = [], None
        for e in list(lst):
            if e.get(R + "id") == rid:
                target = e
            else:
                try:
                    ids.append(int(e.get("id")))
                except Exception:  # noqa: BLE001
                    pass
        sid_new = str(255 + n)
        if target is not None and ids:
            sid_new = str(max(ids) + 1)
            if target.get("id") != sid_new:
                target.set("id", sid_new)
                self.files["ppt/presentation.xml"] = ET.tostring(pres, encoding="unicode")
        self.slide_order.append((rid, "ppt/slides/slide%d.xml" % n, sid_new))
        return n

    def adapt_delete_slide(self, idx0):
        if idx0 < 0 or idx0 >= len(self.slide_order):
            return False
        rid, part, sid = self.slide_order.pop(idx0)
        # presentation.xml
        pres = ET.fromstring(self.files["ppt/presentation.xml"])
        lst = pres.find(P + "sldIdLst")
        for e in list(lst):
            if e.get(R + "id") == rid:
                lst.remove(e)
        self.files["ppt/presentation.xml"] = ET.tostring(pres, encoding="unicode")
        # presentation rels
        prels_root, prels = self._read_rels("ppt/presentation.xml")
        for rel in list(prels):
            if rel.get("Id") == rid:
                prels_root.remove(rel)
        self._write_rels("ppt/presentation.xml", prels_root)
        # notes part
        rels_root, rels = self._read_rels(part)
        notes_part = None
        if rels:
            for rel in rels:
                if (rel.get("Type") or "").endswith("/notesSlide"):
                    notes_part = "ppt/" + (rel.get("Target") or "").replace("../", "")
                    break
        # content types: 移除 slide/notes override
        ct = ET.fromstring(self.files["[Content_Types].xml"])
        remove_names = {"/" + part}
        if notes_part:
            remove_names.add("/" + notes_part)
        for o in list(ct.findall("{%s}Override" % CT_NS)):
            if o.get("PartName") in remove_names:
                ct.remove(o)
        self.files["[Content_Types].xml"] = ET.tostring(ct, encoding="unicode")
        for n in [part, self._rels_path(part)] + ([notes_part, self._rels_path(notes_part)] if notes_part else []):
            if n in self.files:
                del self.files[n]
        return True

    def save(self, out_path):
        out = Path(out_path)
        if out.exists():
            out.unlink()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zf:
            for name, data in sorted(self.files.items()):
                if isinstance(data, str):
                    data = data.encode("utf-8")
                zf.writestr(name, data)
        return out


# ---------------------------------------------------------------- python-pptx 路径
def _layout_candidates():
    return {
        "title": ["title slide", "title", "标题幻灯片"],
        "section": ["section header", "section", "节标题", "章节"],
        "content": ["title and content", "content", "title and text", "标题和内容", "标题与内容"],
        "two_content": ["two content", "2 content", "comparison", "两栏内容", "比较"],
        "picture": ["picture with caption", "picture", "图片与标题", "图片"],
        "title_only": ["title only", "仅标题"],
        "blank": ["blank", "空白"],
    }


def _pick_layout(prs, role, layout_map=None):
    cands = (layout_map or {}).get(role) or _layout_candidates()[role]
    if isinstance(cands, str):
        cands = [cands]
    layouts = list(prs.slide_layouts)
    for c in cands:
        for lay in layouts:
            if c.lower() in (lay.name or "").lower():
                return lay
    for lay in layouts[1:] + layouts[:1]:
        types = {int(ph.placeholder_format.type) for ph in lay.placeholders if ph.placeholder_format.type is not None}
        if role == "content" and {PH_TITLE, PH_BODY} <= types:
            return lay
        if role == "title" and PH_CENTER_TITLE in types:
            return lay
    return layouts[1] if len(layouts) > 1 else layouts[0]


def _set_title_ph(slide, title, font_pt):
    for ph in slide.shapes.placeholders:
        t = int(ph.placeholder_format.type)
        if t in (PH_TITLE, PH_CENTER_TITLE):
            ph.text = title
            if font_pt:
                for p in ph.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.size = Pt(font_pt)
            return True
    return False


def _normalize_bullets(bullets):
    out = []
    for b in bullets or []:
        if isinstance(b, dict):
            out.append([int(b.get("level", 0)), b.get("text", "")])
        elif isinstance(b, (list, tuple)) and len(b) >= 2:
            out.append([int(b[0]), b[1]])
        elif isinstance(b, str):
            out.append([0, b])
    return out


def _fill_body_ph(slide, bullets, font_pt):
    for ph in slide.shapes.placeholders:
        t = int(ph.placeholder_format.type)
        if t in (PH_BODY, PH_OBJECT):
            tf = ph.text_frame
            tf.clear()
            for i, (level, text) in enumerate(bullets):
                p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                p.level = min(level, 4)
                r = p.add_run()
                r.text = text
                if font_pt:
                    r.font.size = Pt(font_pt)
            return ph
    return None


def _table_data(spec):
    headers = [str(x) for x in (spec.get("headers") or [])]
    rows = [[str(x) for x in r] for r in (spec.get("rows") or [])]
    ncols = max([len(headers)] + [len(r) for r in rows] + [0])
    if ncols == 0:
        return [], []
    headers = headers + [""] * (ncols - len(headers))
    rows = [r + [""] * (ncols - len(r)) for r in rows]
    return headers, rows


def _resolve_slide_table(s, facts):
    """plan.slides[].table：可直接给 headers/rows（逐字），或给 ref/source_table 指向 facts.tables[].cells。"""
    t = s.get("table")
    if not isinstance(t, dict):
        return None
    if any(t.get(k) for k in ("headers", "rows")):
        return t
    ref = t.get("ref") or t.get("source_table") or t.get("id")
    if ref and facts:
        for tab in facts.get("tables") or []:
            if tab.get("id") == ref:
                cells = tab.get("cells") or []
                if cells:
                    out = dict(t)
                    out["headers"] = cells[0]
                    out["rows"] = cells[1:]
                    out.setdefault("caption", tab.get("paper_label"))
                    return out
    return None


def _add_table_pptx(prs, slide, spec, font_pt, latin, ea, log):
    from pptx.util import Emu, Pt as _Pt
    headers, rows = _table_data(spec)
    if not any(headers) and not rows:
        return None
    data = ([headers] if any(headers) else []) + rows
    nrows, ncols = len(data), len(headers)
    W, H = prs.slide_width, prs.slide_height
    box = LayoutBox(W / EMU_PER_IN, H / EMU_PER_IN).body_box("full")
    shape = slide.shapes.add_table(nrows, ncols, Emu(box["x"]), Emu(box["y"]), Emu(box["w"]), Emu(box["h"]))
    tbl = shape.table
    colw = int(box["w"] / ncols)
    for c in range(ncols):
        tbl.columns[c].width = Emu(colw)
    rowh = int(box["h"] / nrows)
    for r in range(nrows):
        tbl.rows[r].height = Emu(rowh)
    pt = float(spec.get("font_pt") or font_pt or 14)
    pt = max(9.0, min(pt, 20.0))
    for r in range(nrows):
        for c in range(ncols):
            cell = tbl.cell(r, c)
            tf = cell.text_frame
            tf.clear()
            p = tf.paragraphs[0]
            run = p.add_run()
            run.text = data[r][c]
            run.font.size = _Pt(pt)
            if any(headers) and r == 0:
                run.font.bold = True
            if latin:
                try:
                    run.font.name = latin
                except Exception:  # noqa: BLE001
                    pass
            if ea:
                try:
                    _set_run_ea(run, ea)
                except Exception:  # noqa: BLE001
                    pass
    caption = spec.get("caption")
    if caption:
        try:
            _add_caption_textbox(slide, caption, Emu(box["x"]),
                                 Emu(box["y"] + box["h"] - int(0.05 * EMU_PER_IN)),
                                 Emu(box["w"]), Emu(int(0.3 * EMU_PER_IN)), pt)
        except Exception as e:  # noqa: BLE001
            log.append("WARN table caption failed: %s" % e)
    log.append("table added: %dx%d font=%gpt%s" % (nrows, ncols, pt, " with caption" if caption else ""))
    return shape


def _table_graphic_frame(shape_id, box, spec, font_pt, latin, ea):
    """纯标准库 OOXML 表格（a:tbl），单元格文字逐字来自 spec。"""
    headers, rows = _table_data(spec)
    data = ([headers] if any(headers) else []) + rows
    if not data:
        return None
    nrows, ncols = len(data), len(headers)
    gf = ET.Element(P + "graphicFrame")
    nv = ET.SubElement(gf, P + "nvGraphicFramePr")
    c = ET.SubElement(nv, P + "cNvPr")
    c.set("id", str(shape_id))
    c.set("name", "Table %d" % shape_id)
    cnv = ET.SubElement(nv, P + "cNvGraphicFramePr")
    lk = ET.SubElement(cnv, A + "graphicFrameLocks")
    lk.set("noGrp", "1")
    ET.SubElement(nv, P + "nvPr")
    xfrm = ET.SubElement(gf, P + "xfrm")
    off = ET.SubElement(xfrm, A + "off")
    off.set("x", str(int(box["x"])))
    off.set("y", str(int(box["y"])))
    ext = ET.SubElement(xfrm, A + "ext")
    ext.set("cx", str(int(box["w"])))
    ext.set("cy", str(int(box["h"])))
    g = ET.SubElement(gf, A + "graphic")
    gd = ET.SubElement(g, A + "graphicData")
    gd.set("uri", "http://schemas.openxmlformats.org/drawingml/2006/table")
    tbl = ET.SubElement(gd, A + "tbl")
    tpr = ET.SubElement(tbl, A + "tblPr")
    tpr.set("firstRow", "1")
    tpr.set("bandRow", "1")
    grid = ET.SubElement(tbl, A + "tblGrid")
    colw = int(box["w"] / ncols)
    for _ in range(ncols):
        gc = ET.SubElement(grid, A + "gridCol")
        gc.set("w", str(colw))
    rowh = int(box["h"] / nrows)
    pt = float(spec.get("font_pt") or font_pt or 14)
    sz = str(int(max(9, min(pt, 20)) * 100))
    for ri, row in enumerate(data):
        tr = ET.SubElement(tbl, A + "tr")
        tr.set("h", str(rowh))
        for ci in range(ncols):
            tc = ET.SubElement(tr, A + "tc")
            tx = ET.SubElement(tc, A + "txBody")
            ET.SubElement(tx, A + "bodyPr")
            ET.SubElement(tx, A + "lstStyle")
            p = ET.SubElement(tx, A + "p")
            r = ET.SubElement(p, A + "r")
            rpr = ET.SubElement(r, A + "rPr")
            rpr.set("lang", "en-US")
            rpr.set("sz", sz)
            if any(headers) and ri == 0:
                rpr.set("b", "1")
            if latin:
                l = ET.SubElement(rpr, A + "latin")
                l.set("typeface", latin)
            if ea:
                e = ET.SubElement(rpr, A + "ea")
                e.set("typeface", ea)
            ET.SubElement(r, A + "t").text = row[ci]
            ET.SubElement(tc, A + "tcPr")
    return gf


def _set_picture(prs, slide, pic_file, right=True, caption=None, font_pt=None):
    """有 PICTURE 占位符则用；否则按几何放右侧/整幅。返回 Placed（caption 几何）或 None。"""
    from pptx.util import Emu

    class Placed:
        def __init__(self, x, y, w, h):
            self.left, self.top, self.width, self.height = Emu(int(x)), Emu(int(y)), Emu(int(w)), Emu(int(h))

    for ph in list(slide.shapes.placeholders):
        if int(ph.placeholder_format.type) == PH_PICTURE:
            # 不用 insert_picture：它会用 a:srcRect 裁切填满占位符，且生成的 p:pic 无自身 xfrm
            # （依赖版式占位符几何，WPS 等渲染器可能不绘制）。改为移除空占位符 + 显式等比适配加图。
            try:
                g = _ph_geometry(slide, ph)
                left, top, width, height = g
            except Exception:  # noqa: BLE001
                left = top = width = height = None
            parent = ph._element.getparent()  # noqa: SLF001
            if parent is not None:
                parent.remove(ph._element)  # noqa: SLF001
            if left is None:
                break
            box = {"x": int(left), "y": int(top), "w": int(width), "h": int(height)}
            iw, ih = png_size(pic_file) or (1, 1)
            x, y, w, h = fit_rect(box, iw, ih)
            slide.shapes.add_picture(str(pic_file), Emu(x), Emu(y), Emu(w), Emu(h))
            return Placed(x, y, w, h)
    W, H = prs.slide_width, prs.slide_height
    lb = LayoutBox(W / EMU_PER_IN, H / EMU_PER_IN)
    box = lb.body_box("right" if right else "full")
    cap_h = int(0.35 * EMU_PER_IN)
    if caption:
        cap_font = max(10, int((font_pt or 18) * 0.62))
        cap_h = max(cap_h, est_lines(caption, box["w"], cap_font) * cap_font * 1.25 * PT_TO_EMU)
        box = dict(box)
        box["h"] = max(int(0.3 * EMU_PER_IN), box["h"] - cap_h)
    iw, ih = png_size(pic_file) or (1, 1)
    x, y, w, h = fit_rect(box, iw, ih)
    slide.shapes.add_picture(str(pic_file), Emu(x), Emu(y), Emu(w), Emu(h))
    return Placed(box["x"], y + h, box["w"], cap_h)


def _ph_geometry(slide, ph):
    """占位符几何：优先自身 xfrm，否则取版式同名占位符几何，最后回退整页。"""
    try:
        if ph.left is not None and ph.width is not None and ph.height is not None:
            return ph.left, ph.top or 0, ph.width, ph.height
    except Exception:  # noqa: BLE001
        pass
    try:
        for lph in slide.slide_layout.placeholders:
            if (int(lph.placeholder_format.type), lph.placeholder_format.idx) == \
                    (int(ph.placeholder_format.type), ph.placeholder_format.idx):
                return lph.left, lph.top, lph.width, lph.height
    except Exception:  # noqa: BLE001
        pass
    from pptx.util import Emu as _Emu
    W = int(slide.part.package.presentation_part.presentation.slide_width or 12192000)
    H = int(slide.part.package.presentation_part.presentation.slide_height or 6858000)
    return _Emu(int(0.1 * W)), _Emu(int(0.3 * H)), _Emu(int(0.8 * W)), _Emu(int(0.6 * H))


def _replace_existing_picture(slide, pic_file, log=None):
    """adapt 的 replace_picture：删掉页上第一个图片/图片占位符，按原几何等比放入新图（不裁切）。"""
    from pptx.util import Emu
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    target = None
    for sh in list(slide.shapes):
        try:
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                target = sh
                break
        except Exception:  # noqa: BLE001
            pass
        try:
            if sh.is_placeholder and int(sh.placeholder_format.type) == PH_PICTURE:
                target = sh
                break
        except Exception:  # noqa: BLE001
            pass
    if target is None:
        if log is not None:
            log.append("WARN replace_picture: no picture on slide; added fitted picture instead")
        try:
            prs_obj = slide.part.package.presentation_part.presentation
        except Exception:  # noqa: BLE001
            prs_obj = None
        _set_picture(prs_obj, slide, pic_file, right=True)
        return True
    try:
        g = _ph_geometry(slide, target)
        left, top, width, height = [int(v) for v in g]
    except Exception:  # noqa: BLE001
        left, top, width, height = int(target.left or 0), int(target.top or 0), \
            int(target.width or 0), int(target.height or 0)
    parent = target._element.getparent()  # noqa: SLF001
    if parent is not None:
        parent.remove(target._element)  # noqa: SLF001
    box = {"x": left, "y": top, "w": width, "h": height}
    iw, ih = png_size(pic_file) or (1, 1)
    x, y, w, h = fit_rect(box, iw, ih)
    slide.shapes.add_picture(str(pic_file), Emu(x), Emu(y), Emu(w), Emu(h))
    return True


def _add_caption_textbox(slide, caption, left, top, width, height, font_pt):
    from pptx.util import Emu, Pt as _Pt
    box = slide.shapes.add_textbox(left, top + height, width, Emu(int(0.4 * EMU_PER_IN)))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = caption or ""
    r.font.size = _Pt(max(10, int((font_pt or 18) * 0.62)))
    r.font.italic = True
    return box


def _set_notes(prs_slide, notes_text):
    try:
        ns = prs_slide.notes_slide
        ns.notes_text_frame.text = notes_text or ""
    except Exception:  # noqa: BLE001
        pass


def _set_run_ea(run, ea):
    """给 run 的 rPr 写入 a:ea（东亚字体），不破坏已有 latin。"""
    rPr = run._r.get_or_add_rPr()  # noqa: SLF001
    from pptx.oxml.ns import qn
    el = rPr.find(qn("a:ea"))
    if el is None:
        el = rPr.makeelement(qn("a:ea"), {})
        latin = rPr.find(qn("a:latin"))
        if latin is not None:
            latin.addnext(el)
        else:
            rPr.append(el)
    el.set("typeface", ea)


def _ph_lvl1_sz(ph_el):
    """占位符 txBody/lstStyle/lvl1pPr/defRPr@sz → pt；无则 None。"""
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


def _layout_pt_for_ph(slide, ph, master_pt):
    """占位符继承字号：slide 自身 lstStyle → layout 同 (type,idx) → layout 同 type → master_pt。"""
    try:
        sz = _ph_lvl1_sz(ph._element)
        if sz:
            return sz
        key = (int(ph.placeholder_format.type), ph.placeholder_format.idx)
        lphs = list(slide.slide_layout.placeholders)
        for lph in lphs:
            if (int(lph.placeholder_format.type), lph.placeholder_format.idx) == key:
                sz = _ph_lvl1_sz(lph._element)
                if sz:
                    return sz
        for lph in lphs:
            if int(lph.placeholder_format.type) == key[0]:
                sz = _ph_lvl1_sz(lph._element)
                if sz:
                    return sz
    except Exception:  # noqa: BLE001
        pass
    return master_pt


def _bullets_for_fit(s):
    out = []
    for b in s.get("bullets") or []:
        if isinstance(b, dict):
            out.append((int(b.get("level", 0)), str(b.get("text", ""))))
        elif isinstance(b, (list, tuple)) and len(b) >= 2:
            out.append((int(b[0]), str(b[1])))
        else:
            out.append((0, str(b)))
    return out


def _estimate_body_height(bullets, width_emu, pt):
    total = 0.0
    for lvl, txt in bullets:
        w = max(int(0.25 * EMU_PER_IN), width_emu - int(min(lvl, 4) * 0.30 * EMU_PER_IN))
        total += est_lines(txt, w, pt) * pt * 1.25 * PT_TO_EMU
    return total


def fit_sizes_for_slide(s, body_pt, title_pt, body_box, title_box):
    """模板字号继承时的适配：估算溢出则逐级下调（body ≥14pt、title ≥20pt）。
    返回 (explicit_body_pt_or_None, explicit_title_pt_or_None, notes)；None = 不写 sz，继续继承模板。"""
    eff_body = None
    eff_title = None
    notes = []
    if body_pt and body_box and body_box.get("w") and body_box.get("h"):
        bullets = _bullets_for_fit(s)
        if bullets and _estimate_body_height(bullets, body_box["w"], body_pt) > body_box["h"]:
            pt = body_pt
            while pt > 14 and _estimate_body_height(bullets, body_box["w"], pt) > body_box["h"]:
                pt -= 1
            eff_body = pt
            tail = "" if _estimate_body_height(bullets, body_box["w"], pt) <= body_box["h"] else " (still tight at min)"
            notes.append("body %g->%gpt%s" % (body_pt, pt, tail))
    if title_pt and title_box and title_box.get("w") and title_box.get("h") and s.get("title"):
        if est_height(s["title"], title_box["w"], title_pt) > title_box["h"]:
            pt = title_pt
            while pt > 20 and est_height(s["title"], title_box["w"], pt) > title_box["h"]:
                pt -= 1
            eff_title = pt
            tail = "" if est_height(s["title"], title_box["w"], pt) <= title_box["h"] else " (still tight at min)"
            notes.append("title %g->%gpt%s" % (title_pt, pt, tail))
    return eff_body, eff_title, notes


def _add_bullets_textbox(slide, bullets, box, font_pt, log):
    """版式无正文占位符（如 blank）时，用文本框承载要点，避免静默丢内容。"""
    from pptx.util import Emu, Pt as _Pt
    tb = slide.shapes.add_textbox(Emu(box["x"]), Emu(box["y"]), Emu(box["w"]), Emu(box["h"]))
    tf = tb.text_frame
    tf.word_wrap = True
    for i, (level, text) in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if level > 0:
            p.level = min(int(level), 4)
        r = p.add_run()
        r.text = ("• " if level <= 0 else "– ") + str(text)
        r.font.size = _Pt(float(font_pt or 18))
    log.append("bullets via textbox (layout has no body ph): %d item(s)" % len(bullets))
    return tb


def _add_subtitle_textbox(slide, subtitle, box, font_pt, log):
    from pptx.util import Emu, Pt as _Pt
    tb = slide.shapes.add_textbox(Emu(box["x"]), Emu(box["y"]), Emu(box["w"]), Emu(box["h"]))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = str(subtitle)
    r.font.size = _Pt(float(font_pt or 18))
    log.append("subtitle via textbox (layout has no subtitle ph)")
    return tb


def _fill_slide(prs, slide, s, latin, ea, font_pt, title_pt, log, apply_fonts=False):
    from pptx.util import Pt as _Pt
    title_set = False
    if s.get("title"):
        title_set = _set_title_ph(slide, s["title"], title_pt)
    sub_used = False
    if s.get("subtitle"):
        for ph in slide.shapes.placeholders:
            if int(ph.placeholder_format.type) == PH_SUBTITLE and not s.get("bullets"):
                ph.text = s["subtitle"]
                sub_used = True
                break
        if not sub_used:
            if not title_set and s.get("title"):
                _set_title_ph(slide, s["title"] + " — " + s["subtitle"], title_pt)
            elif title_set:
                try:
                    W, H = prs.slide_width, prs.slide_height
                    lb = LayoutBox(W / EMU_PER_IN, H / EMU_PER_IN)
                    sub_box = dict(x=lb.m, y=lb.title_top + lb.title_h, w=lb.W - 2 * lb.m,
                                   h=int(0.10 * lb.H))
                    _add_subtitle_textbox(slide, s["subtitle"], sub_box, font_pt, log)
                except Exception as e:  # noqa: BLE001
                    log.append("WARN subtitle textbox failed: %s" % e)
    bullets = _normalize_bullets(s.get("bullets"))
    if bullets:
        ph = _fill_body_ph(slide, bullets, font_pt)
        if ph is None:
            try:
                W, H = prs.slide_width, prs.slide_height
                lb = LayoutBox(W / EMU_PER_IN, H / EMU_PER_IN)
                use_left = bool(s.get("figure")) and s.get("role") != "picture"
                _add_bullets_textbox(slide, bullets, lb.body_box("left" if use_left else "full"),
                                     font_pt, log)
            except Exception as e:  # noqa: BLE001
                log.append("WARN bullets textbox failed: %s" % e)
    else:
        ph = None
    if s.get("table"):
        try:
            _add_table_pptx(prs, slide, s["table"], font_pt, (latin if apply_fonts else ""), ea, log)
        except Exception as e:  # noqa: BLE001
            log.append("WARN table build failed: %s" % e)
    pic = s.get("figure")
    pic_file = None
    if pic:
        if pic.get("missing"):
            log.append("WARN slide[%s]: figure ref '%s' unresolved in facts" % (s.get("kind", ""), pic.get("ref")))
        pic_file = pic.get("file")
    caption = (s.get("caption") or "") if s.get("caption") else None
    if pic_file and Path(pic_file).exists():
        used = _set_picture(prs, slide, pic_file, right=(s.get("role") != "picture"), caption=caption, font_pt=font_pt)
        if caption and used is not None:
            cap_ph = None
            for ph in slide.shapes.placeholders:
                t = int(ph.placeholder_format.type)
                if t in (PH_BODY, PH_OBJECT) and (ph.placeholder_format.idx or 0) >= 2:
                    cap_ph = ph
                    break
            if cap_ph is not None:
                cap_ph.text = caption
            else:
                try:
                    _add_caption_textbox(slide, caption, used.left, used.top, used.width, used.height, font_pt)
                except Exception as e:  # noqa: BLE001
                    log.append("WARN caption textbox failed: %s" % e)
        if s.get("role") in ("content", "two_content") and ph is not None:
            try:
                from pptx.util import Emu as _Emu
                W, H = prs.slide_width, prs.slide_height
                lb = LayoutBox(W / EMU_PER_IN, H / EMU_PER_IN)
                b = lb.body_box("left")
                ph.left, ph.top, ph.width, ph.height = _Emu(b["x"]), _Emu(b["y"]), _Emu(b["w"]), _Emu(b["h"])
            except Exception as e:  # noqa: BLE001
                log.append("WARN body placeholder resize failed: %s" % e)
    if not title_set and s.get("title"):
        from pptx.util import Emu, Pt as _Pt2
        W, H = prs.slide_width, prs.slide_height
        lb = LayoutBox(W / EMU_PER_IN, H / EMU_PER_IN)
        box = slide.shapes.add_textbox(Emu(lb.title_box()["x"]), Emu(lb.title_box()["y"]),
                                       Emu(lb.title_box()["w"]), Emu(lb.title_box()["h"]))
        tf = box.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        r = p.add_run()
        r.text = s["title"]
        r.font.bold = True
        r.font.size = _Pt2(title_pt or 28)
        log.append("slide[%s]: title via textbox (layout has no title ph)" % s.get("kind", ""))
    if apply_fonts and latin:
        for sh in slide.shapes:
            if not sh.has_text_frame:
                continue
            for para in sh.text_frame.paragraphs:
                for run in para.runs:
                    try:
                        run.font.name = latin
                    except Exception:  # noqa: BLE001
                        pass
    if ea:
        for sh in slide.shapes:
            if not sh.has_text_frame:
                continue
            for para in sh.text_frame.paragraphs:
                for run in para.runs:
                    try:
                        _set_run_ea(run, ea)
                    except Exception:  # noqa: BLE001
                        pass
    _set_notes(slide, s.get("notes") or "")
    return slide


def build_generate_pptx(plan, out_path, facts, log):
    from pptx import Presentation
    template = plan.get("template", {}).get("path")
    has_template = bool(template and Path(template).exists())
    if has_template:
        prs = Presentation(template)
        log.append("template cloned: %s" % template)
    else:
        prs = Presentation()
        log.append("no template: python-pptx default theme")
    # 清除模板自带样例页（仅删页，母版/版式保留）
    xml_slides = prs.slides._sldIdLst  # noqa: SLF001
    for sldId in list(xml_slides):
        rId = sldId.get(R + "id")
        prs.part.drop_rel(rId)
        xml_slides.remove(sldId)
    font = plan.get("font", {})
    font_pt = font.get("size_body", 18)
    title_pt = font.get("size_title", 28)
    # 有模板：默认继承模板字号层级与主题字体（不覆盖）；仅 override_template=True 时应用 plan.font
    inherit = has_template and not font.get("override_template", False)
    size_body = None if inherit else font_pt
    size_title = None if inherit else title_pt
    master_sizes = read_master_font_sizes(template) if inherit else None
    master_body = (master_sizes or {}).get("body_pt")
    master_title = (master_sizes or {}).get("title_pt")
    W_in = prs.slide_width / EMU_PER_IN
    H_in = prs.slide_height / EMU_PER_IN
    if inherit:
        log.append("template typography inherited (size_body/size_title not applied); per-slide fit fallback applies when estimated overflow; set font.override_template=true to override")
    layout_map = plan.get("template", {}).get("layout_map")
    latin_override = font.get("latin_override") or ""
    apply_fonts = (not has_template) or bool(latin_override)
    latin_run = latin_override or font.get("latin", "Arial")
    for idx, s in enumerate(plan["slides"], 1):
        role = s.get("role", "content")
        lay = _pick_layout(prs, role, layout_map)
        slide = prs.slides.add_slide(lay)
        s_fill = s
        if s.get("table"):
            t = _resolve_slide_table(s, facts)
            s_fill = dict(s)
            s_fill["table"] = t
            if t is None:
                log.append("WARN slide %d: table ref unresolved" % idx)
        eff_body, eff_title = size_body, size_title
        if inherit:
            body_ph = title_ph = None
            for ph in slide.shapes.placeholders:
                t = int(ph.placeholder_format.type)
                if body_ph is None and t in (PH_BODY, PH_OBJECT):
                    body_ph = ph
                if title_ph is None and t in (PH_TITLE, PH_CENTER_TITLE):
                    title_ph = ph
            body_box = title_box = None
            base_body = base_title = None
            if body_ph is not None:
                try:
                    _, _, bw, bh = _ph_geometry(slide, body_ph)
                    body_box = {"w": int(bw), "h": int(bh)}
                except Exception:  # noqa: BLE001
                    body_box = None
                base_body = _layout_pt_for_ph(slide, body_ph, master_body) or font_pt
                if s.get("figure") and role in ("content", "two_content"):
                    try:
                        body_box = LayoutBox(W_in, H_in).body_box("left")
                    except Exception:  # noqa: BLE001
                        pass
            if title_ph is not None:
                try:
                    _, _, tw, th = _ph_geometry(slide, title_ph)
                    title_box = {"w": int(tw), "h": int(th)}
                except Exception:  # noqa: BLE001
                    title_box = None
                base_title = _layout_pt_for_ph(slide, title_ph, master_title) or title_pt
            eff_body, eff_title, notes = fit_sizes_for_slide(s, base_body, base_title, body_box, title_box)
            if notes:
                log.append("slide %d (%s): template size fit → %s" % (idx, role, "; ".join(notes)))
        _fill_slide(prs, slide, s_fill, latin_run, font.get("east_asian", None),
                    eff_body, eff_title, log, apply_fonts=apply_fonts)
        log.append("slide added: role=%s layout=%s title=%s" % (role, lay.name, (s.get("title") or "")[:40]))
    prs.save(str(out_path))
    return out_path


def _style_slide_pptx(slide, act, log):
    """adapt set_style：对指定占位符（title/body/caption/all）的 runs 设置 bold/italic/size/color。"""
    target = (act.get("target") or "body").lower()
    try:
        from pptx.dml.color import RGBColor
    except Exception:  # noqa: BLE001
        RGBColor = None
    n = 0
    for ph in slide.shapes.placeholders:
        try:
            t = int(ph.placeholder_format.type)
        except Exception:  # noqa: BLE001
            continue
        if target == "title":
            match = t in (PH_TITLE, PH_CENTER_TITLE)
        elif target == "body":
            match = t in (PH_BODY, PH_OBJECT)
        elif target == "caption":
            match = t in (PH_SUBTITLE, PH_BODY, PH_OBJECT)
        else:
            match = True
        if not match or not ph.has_text_frame:
            continue
        for p in ph.text_frame.paragraphs:
            for r in p.runs:
                if act.get("bold") is not None:
                    r.font.bold = bool(act.get("bold"))
                if act.get("italic") is not None:
                    r.font.italic = bool(act.get("italic"))
                if act.get("font_pt"):
                    r.font.size = Pt(float(act["font_pt"]))
                if act.get("color") and RGBColor is not None:
                    try:
                        r.font.color.rgb = RGBColor.from_string(str(act["color"]).lstrip("#").upper())
                    except Exception:  # noqa: BLE001
                        pass
        n += 1
    return n


def build_adapt_pptx(plan, out_path, facts, log):
    from pptx import Presentation
    template = plan.get("template", {}).get("path")
    if not template or not Path(template).exists():
        raise RuntimeError("adapt mode requires template/starting deck path")
    prs = Presentation(template)
    font = plan.get("font", {})
    font_pt = font.get("size_body", 18)
    title_pt = font.get("size_title", 28)
    for edit in plan.get("edits", []):
        slide_no = edit.get("slide")
        idx = (int(slide_no) - 1) if isinstance(slide_no, (int, float)) else -1
        for act in edit.get("actions", []):
            t = act.get("type")
            if t == "add_slide":
                role = act.get("role", "content")
                lay = _pick_layout(prs, role, plan.get("template", {}).get("layout_map"))
                new_slide = prs.slides.add_slide(lay)
                payload = {"title": act.get("title"), "subtitle": act.get("subtitle"),
                           "bullets": act.get("bullets") or act.get("paragraphs") or [],
                           "notes": act.get("notes") or "", "kind": act.get("kind", role)}
                _fill_slide(prs, new_slide, payload, act.get("latin") or font.get("latin", "Arial"),
                            font.get("east_asian"), None, act.get("title_pt") or title_pt, log, apply_fonts=False)
                log.append("adapt add_slide: role=%s title=%s" % (role, (act.get("title") or "")[:40]))
                continue
            if t == "move_slide":
                src_i = int(act.get("slide") or slide_no or 0) - 1
                to_i = int(act.get("to") or 0) - 1
                lst = prs.slides._sldIdLst  # noqa: SLF001
                if 0 <= src_i < len(lst) and 0 <= to_i < len(lst):
                    el = lst[src_i]
                    lst.remove(el)
                    lst.insert(to_i, el)
                    log.append("adapt move_slide: %d -> %d" % (src_i + 1, to_i + 1))
                else:
                    log.append("WARN move_slide out of range: %s -> %s" % (src_i + 1, to_i + 1))
                continue
            if idx < 0 or idx >= len(prs.slides):
                log.append("WARN edit slide index out of range: %s" % slide_no)
                continue
            slide = prs.slides[idx]
            if t == "set_title":
                _set_title_ph(slide, act.get("text", ""), None)
                log.append("adapt slide %d: set_title" % (idx + 1))
            elif t == "set_body":
                _fill_body_ph(slide, _normalize_bullets(act.get("paragraphs", [])),
                              act.get("font_pt") or font_pt)
                log.append("adapt slide %d: set_body" % (idx + 1))
            elif t == "set_notes":
                _set_notes(slide, act.get("text", ""))
                log.append("adapt slide %d: set_notes" % (idx + 1))
            elif t == "set_caption":
                ph = None
                for p in slide.shapes.placeholders:
                    if int(p.placeholder_format.type) == PH_SUBTITLE:
                        ph = p
                        break
                if ph is None:
                    for p in slide.shapes.placeholders:
                        if int(p.placeholder_format.type) in (PH_BODY, PH_OBJECT) and (p.placeholder_format.idx or 0) >= 2:
                            ph = p
                            break
                if ph is None:
                    for p in slide.shapes.placeholders:
                        if int(p.placeholder_format.type) in (PH_BODY, PH_OBJECT) and (p.placeholder_format.idx or 0) == 1:
                            ph = p
                            break
                if ph is not None:
                    ph.text = act.get("text", "")
                log.append("adapt slide %d: set_caption" % (idx + 1))
            elif t == "replace_picture":
                _replace_existing_picture(slide, act.get("file"), log)
                log.append("adapt slide %d: replace_picture" % (idx + 1))
            elif t == "set_style":
                try:
                    n = _style_slide_pptx(slide, act, log)
                    log.append("adapt slide %d: set_style (%d shape(s))" % (idx + 1, n))
                except Exception as e:  # noqa: BLE001
                    log.append("WARN adapt slide %d set_style failed: %s" % (idx + 1, e))
            elif t == "delete_slide":
                rId = prs.slides._sldIdLst[idx].get(R + "id")  # noqa: SLF001
                prs.part.drop_rel(rId)
                prs.slides._sldIdLst.remove(prs.slides._sldIdLst[idx])  # noqa: SLF001
                log.append("adapt slide %d: delete_slide" % (idx + 1))
                break
            else:
                log.append("WARN unknown action type: %s" % t)
    prs.save(str(out_path))
    return out_path


def apply_edits_stdlib(deck, plan, log):
    """纯标准库 OOXML 的 adapt：与 python-pptx 路径同语义（文本/备注/换图/删页/加页/移页/样式）。"""
    font = plan.get("font", {})
    font_pt = font.get("size_body", 18)
    title_pt = font.get("size_title", 28)
    template = plan.get("template", {}).get("path")
    if template and Path(template).exists() and not font.get("override_template"):
        ms = read_master_font_sizes(template)
        if ms:
            font_pt = float(ms.get("body_pt") or font_pt)
            title_pt = float(ms.get("title_pt") or title_pt)
    latin = font.get("latin_override") or ("" if template else font.get("latin", "Arial"))
    ea = font.get("east_asian") or None
    for edit in plan.get("edits", []):
        try:
            idx = int(edit.get("slide")) - 1 if edit.get("slide") is not None else -1
        except Exception:  # noqa: BLE001
            idx = -1
        for act in edit.get("actions", []):
            t = act.get("type")
            if t == "add_slide":
                n = deck.adapt_add_slide(act, font_pt, act.get("title_pt") or title_pt, latin, ea)
                log.append("adapt add_slide: slide %s role=%s (stdlib)" % (n, act.get("role", "content")))
                continue
            if t == "move_slide":
                src = int(act.get("slide") or edit.get("slide") or 0) - 1
                to = int(act.get("to") or 0) - 1
                ok = deck.adapt_move_slide(src, to)
                log.append("adapt move_slide %d->%d ok=%s (stdlib)" % (src + 1, to + 1, bool(ok)))
                continue
            if idx < 0 or idx >= len(deck.slide_order):
                log.append("WARN edit slide index out of range: %s" % edit.get("slide"))
                continue
            ok = False
            if t == "set_title":
                ok = deck.adapt_set_title(idx, act.get("text", ""))
            elif t == "set_body":
                ok = deck.adapt_set_body(idx, _normalize_bullets(act.get("paragraphs", [])))
            elif t == "set_notes":
                ok = deck.adapt_set_notes(idx, act.get("text", ""))
            elif t == "set_caption":
                ok = deck.adapt_set_caption(idx, act.get("text", ""))
            elif t == "replace_picture":
                ok = deck.adapt_replace_picture(idx, act.get("file"))
            elif t == "set_style":
                ok = deck.adapt_set_style(idx, act) > 0
            elif t == "delete_slide":
                ok = deck.adapt_delete_slide(idx)
                if ok:
                    log.append("adapt slide %d: delete_slide" % (idx + 1))
                break
            else:
                log.append("WARN unknown action type: %s" % t)
            log.append("adapt slide %d: %s ok=%s (stdlib)" % (idx + 1, t, bool(ok)))
    return deck


def read_master_font_sizes(template_path):
    """从模板 slideMaster 的 txStyles 读 title/body lvl1 字号（pt）。失败返回 None。"""
    try:
        with zipfile.ZipFile(template_path) as zf:
            names = [n for n in zf.namelist() if re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", n)]
            if not names:
                return None
            root = ET.fromstring(zf.read(names[0]))
        ts = root.find(P + "txStyles")
        if ts is None:
            return None

        def lvl1_sz(style_tag):
            st = ts.find(P + style_tag)
            if st is None:
                return None
            for ppr in st.iter(A + "lvl1pPr"):
                d = ppr.find(A + "defRPr")
                if d is not None and d.get("sz"):
                    return int(d.get("sz")) / 100.0
            return None

        t = lvl1_sz("titleStyle")
        b = lvl1_sz("bodyStyle")
        return {"title_pt": t, "body_pt": b} if (t or b) else None
    except Exception:  # noqa: BLE001
        return None


def build_stdlib(plan, out_path, facts, log):
    template = plan.get("template", {}).get("path")
    work = Path(out_path).parent / "fallback_work"
    font = plan.get("font", {})
    font_pt = font.get("size_body", 18)
    title_pt = font.get("size_title", 28)
    has_template = bool(template and Path(template).exists())
    if plan.get("mode") == "adapt":
        if not has_template:
            raise RuntimeError("adapt mode requires template/starting deck path")
        deck = FallbackDeck(template, work, keep_slides=True)
        apply_edits_stdlib(deck, plan, log)
        deck.save(out_path)
        return out_path
    deck = FallbackDeck(template, work)
    # 有模板：默认继承主题字体（latin 留空 = 不写 a:latin，走主题 minor/major）；可用 latin_override 强制
    if has_template:
        latin = font.get("latin_override", "")
        if not font.get("override_template", False):
            ms = read_master_font_sizes(template)
            if ms:
                if ms.get("body_pt"):
                    font_pt = float(ms["body_pt"])
                if ms.get("title_pt"):
                    title_pt = float(ms["title_pt"])
                log.append("fallback inherits template txStyles sizes (per-slide fit applies): title=%s body=%s" % (title_pt, font_pt))
    else:
        latin = font.get("latin", "Arial")
    ea = font.get("east_asian") or None
    w_in, h_in = deck.slide_size
    lb_fit = LayoutBox(w_in, h_in)
    for idx, s in enumerate(plan["slides"], 1):
        role = s.get("role", "content")
        pic = s.get("figure") or {}
        t_pt = title_pt
        if s.get("title") and t_pt:
            tb = lb_fit.title_box()
            while t_pt > 20 and est_height(s["title"], tb["w"], t_pt) > tb["h"]:
                t_pt -= 1
            if t_pt != title_pt:
                log.append("fallback slide %d: title %g->%gpt (overflow est)" % (idx, title_pt, t_pt))
        deck.add_slide(
            role,
            s.get("title"),
            s.get("subtitle"),
            [[b.get("level", 0), b["text"]] if isinstance(b, dict) else [0, b] for b in (s.get("bullets") or [])],
            pic.get("file") if Path(pic.get("file", "")).exists() else None,
            s.get("caption"),
            s.get("notes") or "",
            font_pt, t_pt, latin, ea,
            table=_resolve_slide_table(s, facts),
        )
        log.append("fallback slide added: role=%s title=%s" % (role, (s.get("title") or "")[:40]))
    deck.save(out_path)
    return out_path


# ---------------------------------------------------------------- 主流程
def resolve_figures(plan, facts):
    """把 plan 每页的 figure_refs 解析为 figure.file（指向 facts.figures[].image）。"""
    if not facts:
        return
    fig_index = {f.get("id"): f for f in facts.get("figures", [])}
    for s in plan.get("slides", []):
        if s.get("figure") or not s.get("figure_refs"):
            continue
        ref = s["figure_refs"][0]
        fig = fig_index.get(ref)
        if fig and fig.get("image"):
            s["figure"] = {"file": fig["image"], "ref": ref, "note": fig.get("note", "")}
            if not s.get("caption") and fig.get("caption_verbatim"):
                s["caption"] = fig["caption_verbatim"]
        else:
            s["figure"] = {"ref": ref, "missing": True}


def load_plan(path):
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError("plan.json not found: %s" % p)
    return json.loads(p.read_text(encoding="utf-8-sig"))


def part_hashes(path):
    """ppt/(slideMasters|slideLayouts|theme)/*.xml 的 sha256；非 pptx 返回 None。"""
    out = {}
    try:
        with zipfile.ZipFile(path) as zf:
            for n in zf.namelist():
                if re.match(r"ppt/(slideMasters|slideLayouts|theme)/[^/]+\.xml$", n):
                    out[n] = hashlib.sha256(zf.read(n)).hexdigest()
    except Exception:  # noqa: BLE001
        return None
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--plan", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--template")
    ap.add_argument("--facts")
    ap.add_argument("--profile")
    ap.add_argument("--max-slides", type=int, default=None)
    ap.add_argument("--work", default=None)
    ap.add_argument("--version", default="1")
    ap.add_argument("--force-stdlib", action="store_true")
    args = ap.parse_args()

    plan = load_plan(args.plan)
    if args.template:
        plan.setdefault("template", {})["path"] = args.template
    facts = None
    if args.facts:
        facts = load_plan(args.facts)
        plan["facts_path"] = args.facts
    resolve_figures(plan, facts)

    template = plan.get("template", {}).get("path")
    has_template = bool(template and Path(template).exists())

    # ---- 页数上限保护（方向：固定页数约束） ----
    max_slides = args.max_slides
    if max_slides is None:
        max_slides = (plan.get("deck_meta") or {}).get("max_slides")
    if plan.get("mode") != "adapt" and max_slides:
        try:
            max_slides = int(max_slides)
        except Exception:  # noqa: BLE001
            max_slides = None
        if max_slides and len(plan.get("slides", [])) > max_slides:
            print("FATAL plan has %d slides > max_slides=%d. Merge/remove pages (e.g. compress method/limitations, "
                  "merge result pages) or split into two decks; refusing to build." % (
                      len(plan.get("slides", [])), max_slides), file=sys.stderr)
            sys.exit(3)

    # ---- 模板部件哈希（构建前） ----
    tpl_hashes = part_hashes(template) if has_template else None

    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    log = []
    try:
        if plan.get("mode") == "adapt" and not args.force_stdlib:
            build_adapt_pptx(plan, out_path, facts, log)
            engine = "python-pptx(adapt)"
        else:
            try:
                import pptx  # noqa: F401
                have_pptx = True
            except ImportError:
                have_pptx = False
            if have_pptx and not args.force_stdlib:
                build_generate_pptx(plan, out_path, facts, log)
                engine = "python-pptx"
            else:
                build_stdlib(plan, out_path, facts, log)
                engine = "stdlib-ooXML"
    except Exception as e:  # noqa: BLE001
        # python-pptx 失败则尝试后备
        if not args.force_stdlib:
            log.append("python-pptx failed: %s; retrying stdlib" % e)
            try:
                build_stdlib(plan, out_path, facts, log)
                engine = "stdlib-ooXML(fallback)"
            except Exception as e2:  # noqa: BLE001
                print("FATAL build failed: %s | fallback: %s" % (e, e2), file=sys.stderr)
                sys.exit(2)
        else:
            print("FATAL build failed: %s" % e, file=sys.stderr)
            sys.exit(2)

    # ---- 模板完整性（构建后哈希比对） ----
    ti = {"checked": bool(tpl_hashes), "ok": None, "changed_parts": [], "missing_parts": []}
    if tpl_hashes:
        out_hashes = part_hashes(out_path) or {}
        for part, h in tpl_hashes.items():
            if part not in out_hashes:
                ti["missing_parts"].append(part)
            elif out_hashes[part] != h:
                ti["changed_parts"].append(part)
        ti["ok"] = not ti["changed_parts"] and not ti["missing_parts"]
        if not ti["ok"]:
            log.append("FATAL template integrity violated: changed=%s missing=%s" % (
                ti["changed_parts"], ti["missing_parts"]))

    # ---- 实际幻灯片页数（从输出文件数） ----
    try:
        out_hashes2 = out_path.read_bytes()
        with zipfile.ZipFile(out_path) as zf:
            actual_slides = len([n for n in zf.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)])
    except Exception:  # noqa: BLE001
        actual_slides = None

    log_path = out_path.parent / ("build_log_v%s.json" % args.version)
    log_path.write_text(json.dumps({
        "version": args.version, "engine": engine, "log": log,
        "template_integrity": ti, "actual_slides": actual_slides,
        "max_slides": max_slides, "profile": args.profile,
    }, ensure_ascii=False, indent=1), encoding="utf-8")
    if ti["checked"] and not ti["ok"]:
        print("FATAL template integrity violated: changed=%s missing=%s" % (
            ti["changed_parts"], ti["missing_parts"]), file=sys.stderr)
        sys.exit(4)
    print("OK %s engine=%s slides_out=%s template_ok=%s" % (out_path, engine, actual_slides, ti["ok"]))
    for l in log[-8:]:
        print("LOG", l)
    print(str(log_path))


if __name__ == "__main__":
    main()
