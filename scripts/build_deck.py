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
           latin="Arial", ea=None, sz_override=None, wrap=True, align="l", sp_alpha=None):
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
        spTree.append(_mk_sp(sid, "Title", lb.title_box(), [[0, title]], title_pt, bold=True, latin=latin, ea=ea))
        sid += 1
    if subtitle:
        sub_box = dict(x=lb.m, y=lb.title_top + lb.title_h, w=lb.W - 2 * lb.m, h=lb.body_top - lb.title_top - lb.title_h)
        spTree.append(_mk_sp(sid, "Subtitle", sub_box, [[0, subtitle]], font_pt, latin=latin, ea=ea, color="444444"))
        sid += 1
    if bullets:
        spTree.append(_mk_sp(sid, "Body", bullets_box, bullets, bullets_pt, latin=latin, ea=ea))
        sid += 1
    if pic_meta:
        box = pic_meta["box"]
        spTree.append(_mk_pic(sid, pic_meta["name"], box, img_r_id))
        sid += 1
        if caption:
            cap_font = max(10, int(font_pt * 0.62))
            cap_h = max(int(0.35 * EMU_PER_IN),
                        est_lines(caption, box["w"], cap_font) * cap_font * 1.25 * PT_TO_EMU)
            cap_box = dict(x=int(box["x"]), y=int(box["y"] + box["h"] + int(0.06 * EMU_PER_IN)),
                           w=int(box["w"]), h=int(cap_h))
            spTree.append(_mk_sp(sid, "Caption", cap_box, [[0, caption]], cap_font,
                                 latin=latin, ea=ea, color="555555"))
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
    def __init__(self, template_path, work_dir, force=False):
        self.work = Path(work_dir)
        self.work.mkdir(parents=True, exist_ok=True)
        self.template = Path(template_path) if template_path else None
        self.files = {}          # 包内路径 -> bytes 或 str
        self.slide_ids = []      # presentation.xml 中的 rIds（字符串）
        self.slide_index = []    # 已有 slideN 文件序号（int），与 rId 顺序对应
        self.layout_rids = {}    # layout 名 -> rId（来自 slideMaster1.xml.rels）
        self.slide_size = (13.333, 7.5)
        self.media_seq = 0
        self.has_notes_master = False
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
            # 清除模板自带样例页（仅删页，母版/版式/主题保留）
            if self.slide_ids:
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
                  notes, font_pt, title_pt, latin, ea, slide_kind=""):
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
            bullets = None
        elif role in ("section",):
            bullets = None
        elif role in ("two_content", "picture", "content"):
            if pic_file and Path(pic_file).exists():
                if role == "picture":
                    box = lb.body_box("full")
                else:
                    box = lb.body_box("right")
                    bullets_box = lb.body_box("left")
                if caption:
                    cap_font = max(10, int(font_pt * 0.62))
                    cap_h = max(int(0.35 * EMU_PER_IN),
                                est_lines(caption, box["w"], cap_font) * cap_font * 1.25 * PT_TO_EMU)
                    box = dict(box)
                    box["h"] = int(max(int(0.3 * EMU_PER_IN), box["h"] - cap_h))
                iw, ih = png_size(pic_file) or (1, 1)
                x, y, w, h = fit_rect(box, iw, ih)
                pic_meta = {"name": "Fig", "box": dict(x=x, y=y, w=w, h=h)}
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


def _set_picture(prs, slide, pic_file, right=True, caption=None, font_pt=None):
    """有 PICTURE 占位符则用；否则按几何放右侧/整幅。返回 Placed（caption 几何）或 None。"""
    from pptx.util import Emu

    class Placed:
        def __init__(self, x, y, w, h):
            self.left, self.top, self.width, self.height = Emu(int(x)), Emu(int(y)), Emu(int(w)), Emu(int(h))

    for ph in slide.shapes.placeholders:
        if int(ph.placeholder_format.type) == PH_PICTURE:
            # 插入前取几何（插入后占位符会失去 placeholder_format）
            try:
                left, top, width, height = _ph_geometry(slide, ph)
            except Exception:  # noqa: BLE001
                left = top = width = height = None
            try:
                ph.insert_picture(str(pic_file))
            except Exception:  # noqa: BLE001
                ph._element.getparent().remove(ph._element)  # noqa: SLF001
                break
            if left is None:
                return None
            return Placed(left, top, width, height)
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


def _fill_slide(prs, slide, s, latin, ea, font_pt, title_pt, log):
    from pptx.util import Pt as _Pt
    title_set = False
    if s.get("title"):
        title_set = _set_title_ph(slide, s["title"], title_pt)
    if s.get("subtitle"):
        for ph in slide.shapes.placeholders:
            if int(ph.placeholder_format.type) == PH_SUBTITLE and not s.get("bullets"):
                ph.text = s["subtitle"]
                break
        else:
            if not title_set and s.get("title"):
                _set_title_ph(slide, s["title"] + " — " + s["subtitle"], title_pt)
    bullets = _normalize_bullets(s.get("bullets"))
    if bullets:
        ph = _fill_body_ph(slide, bullets, font_pt)
    else:
        ph = None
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
    _set_notes(slide, s.get("notes") or "")
    return slide


def build_generate_pptx(plan, out_path, facts, log):
    from pptx import Presentation
    template = plan.get("template", {}).get("path")
    if template and Path(template).exists():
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
    layout_map = plan.get("template", {}).get("layout_map")
    for s in plan["slides"]:
        role = s.get("role", "content")
        lay = _pick_layout(prs, role, layout_map)
        slide = prs.slides.add_slide(lay)
        _fill_slide(prs, slide, s, font.get("latin", "Arial"), font.get("east_asian", None),
                    font_pt, title_pt, log)
        log.append("slide added: role=%s layout=%s title=%s" % (role, lay.name, (s.get("title") or "")[:40]))
    prs.save(str(out_path))
    return out_path


def build_adapt_pptx(plan, out_path, facts, log):
    from pptx import Presentation
    template = plan.get("template", {}).get("path")
    if not template or not Path(template).exists():
        raise RuntimeError("adapt mode requires template/starting deck path")
    prs = Presentation(template)
    font_pt = plan.get("font", {}).get("size_body", 18)
    for edit in plan.get("edits", []):
        idx = edit.get("slide") - 1
        if idx < 0 or idx >= len(prs.slides):
            log.append("WARN edit slide index out of range: %s" % edit.get("slide"))
            continue
        slide = prs.slides[idx]
        for act in edit.get("actions", []):
            t = act.get("type")
            if t == "set_title":
                _set_title_ph(slide, act.get("text", ""), None)
            elif t == "set_body":
                _fill_body_ph(slide, _normalize_bullets(act.get("paragraphs", [])),
                              act.get("font_pt") or font_pt)
            elif t == "set_notes":
                _set_notes(slide, act.get("text", ""))
            elif t == "set_caption":
                for ph in slide.shapes.placeholders:
                    if int(ph.placeholder_format.type) == PH_SUBTITLE or (
                            int(ph.placeholder_format.type) == PH_BODY and ph.placeholder_format.idx == 1):
                        ph.text = act.get("text", "")
                        break
            elif t == "replace_picture":
                _set_picture(slide, act.get("file"), right=True)
            elif t == "delete_slide":
                rId = prs.slides._sldIdLst[idx].get(R + "id")  # noqa: SLF001
                prs.part.drop_rel(rId)
                prs.slides._sldIdLst.remove(prs.slides._sldIdLst[idx])  # noqa: SLF001
                break
            log.append("adapt slide %d: %s" % (idx + 1, t))
    prs.save(str(out_path))
    return out_path


def build_stdlib(plan, out_path, facts, log):
    template = plan.get("template", {}).get("path")
    work = Path(out_path).parent / "fallback_work"
    deck = FallbackDeck(template, work)
    font = plan.get("font", {})
    font_pt = font.get("size_body", 18)
    title_pt = font.get("size_title", 28)
    latin = font.get("latin", "Arial")
    ea = font.get("east_asian")
    if plan.get("mode") == "adapt":
        for edit in plan.get("edits", []):
            log.append("fallback adapt (text/notes only): %s" % json.dumps(edit, ensure_ascii=False)[:120])
        raise RuntimeError("adapt mode requires python-pptx; fallback supports generate only")
    for s in plan["slides"]:
        role = s.get("role", "content")
        pic = s.get("figure") or {}
        deck.add_slide(
            role,
            s.get("title"),
            s.get("subtitle"),
            [[b.get("level", 0), b["text"]] if isinstance(b, dict) else [0, b] for b in (s.get("bullets") or [])],
            pic.get("file") if Path(pic.get("file", "")).exists() else None,
            s.get("caption"),
            s.get("notes") or "",
            font_pt, title_pt, latin, ea,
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


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--plan", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--template")
    ap.add_argument("--facts")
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
    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    log = []
    try:
        if plan.get("mode") == "adapt" and not args.force_stdlib:
            build_adapt_pptx(plan, out_path, args.facts, log)
            engine = "python-pptx(adapt)"
        else:
            try:
                import pptx  # noqa: F401
                have_pptx = True
            except ImportError:
                have_pptx = False
            if have_pptx and not args.force_stdlib:
                build_generate_pptx(plan, out_path, args.facts, log)
                engine = "python-pptx"
            else:
                build_stdlib(plan, out_path, args.facts, log)
                engine = "stdlib-ooXML"
    except Exception as e:  # noqa: BLE001
        # python-pptx 失败则尝试后备
        if not args.force_stdlib:
            log.append("python-pptx failed: %s; retrying stdlib" % e)
            try:
                build_stdlib(plan, out_path, args.facts, log)
                engine = "stdlib-ooXML(fallback)"
            except Exception as e2:  # noqa: BLE001
                print("FATAL build failed: %s | fallback: %s" % (e, e2), file=sys.stderr)
                sys.exit(2)
        else:
            print("FATAL build failed: %s" % e, file=sys.stderr)
            sys.exit(2)
    log_path = out_path.parent / ("build_log_v%s.json" % args.version)
    log_path.write_text(json.dumps({"version": args.version, "engine": engine, "log": log},
                                   ensure_ascii=False, indent=1), encoding="utf-8")
    print("OK %s engine=%s slides=%d" % (out_path, engine,
          len(plan.get("slides", [])) if plan.get("mode") != "adapt" else len(plan.get("edits", []))))
    for l in log:
        print("LOG", l)
    print(str(log_path))


if __name__ == "__main__":
    main()
