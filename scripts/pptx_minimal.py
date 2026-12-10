#!/usr/bin/env python3
"""pptx_minimal.py — pure-stdlib minimal OOXML .pptx writer (offline fallback).

Builds an editable 16:9 deck from a slide spec list WITHOUT python-pptx.
Each slide dict supports:
  layout: title|section|bullets|bullets+figure|figure|two-col|table|closing
  title, subtitle, bullets(list[str]), columns(list[list[str]]),
  figure{"path","caption"}, table{"rows":[[str,...]]},
  notes(str), font sizes: title_size, body_size

Usage:
  python3 pptx_minimal.py spec.json out.pptx
  spec.json = {"deck_meta": {...}, "slides": [ ... ]}

Escapes all XML text; images are copied into ppt/media. Result opens in
PowerPoint / WPS / LibreOffice and remains fully editable.
"""
import json
import os
import posixpath
import re
import shutil
import sys
import zipfile
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

EMU_IN = 914400
SLIDE_W, SLIDE_H = 12192000, 6858000  # 13.333 x 7.5 in (16:9)


def _xml(s):
    return escape(str(s))


def _r(text, size, bold=False, italic=False, color="1A1A1A", font_latin="Arial", font_ea="Noto Sans CJK SC"):
    b = ' b="1"' if bold else ""
    i = ' i="1"' if italic else ""
    return (
        '<a:r><a:rPr lang="zh-CN" altLang="en-US" sz="%d"%s%s dirty="0">'
        '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>'
        '<a:latin typeface="%s"/><a:ea typeface="%s"/></a:rPr>'
        '<a:t>%s</a:t></a:r>'
        % (int(size * 100), b, i, color, _xml(font_latin), _xml(font_ea), _xml(text))
    )


def _p(text, size, bullet=False, bold=False, italic=False, color="1A1A1A",
       font_latin="Arial", font_ea="Noto Sans CJK SC", space_after=6, align=None):
    # 项目符号必须同时给 marL/indent，否则符号与首字重叠（"•500 ng"），
    # 换行也不会悬挂缩进——这是纯标准库路径最容易出现的版式缺陷。
    if bullet:
        bu = '<a:buChar char="•"/>'
        indent = ' marL="228600" indent="-228600"'
    else:
        bu = '<a:buNone/>'
        indent = ''
    al = '<a:pPr algn="%s"%s><a:spcAft><a:spcPts val="%d"/></a:spcAft>%s</a:pPr>' % (
        align or "l", indent, space_after * 100, bu)
    if not text:
        return "<a:p>%s<a:endParaRPr/></a:p>" % al
    return "<a:p>%s%s</a:p>" % (al, _r(text, size, bold, italic, color, font_latin, font_ea))


def _txbox(name, x, y, w, h, paras, wrap="square", anchor="t"):
    return (
        '<p:sp><p:nvSpPr><p:cNvPr id="0" name="%s"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
        '<p:txBody><a:bodyPr wrap="%s" lIns="36000" tIns="18000" rIns="36000" bIns="18000" anchor="%s">'
        '<a:noAutofit/></a:bodyPr><a:lstStyle/>%s</p:txBody></p:sp>'
        % (_xml(name), int(x * EMU_IN), int(y * EMU_IN), int(w * EMU_IN), int(h * EMU_IN),
           wrap, anchor, "".join(paras))
    )


def _pic(rel_id, x, y, w, h, crop=None):
    """crop=[l,t,r,b] 0~1 比例，写成 a:srcRect，只显示多面板图中的关键面板。"""
    src = ""
    if crop and any(crop):
        l, t, r, b = [max(0.0, min(0.45, float(c))) for c in crop]
        src = '<a:srcRect l="%d" t="%d" r="%d" b="%d"/>' % (
            int(l * 100000), int(t * 100000), int(r * 100000), int(b * 100000))
    return (
        '<p:pic><p:nvPicPr><p:cNvPr id="0" name="figure"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
        '<p:blipFill><a:blip r:embed="%s"/>%s<a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
        % (rel_id, src, int(x * EMU_IN), int(y * EMU_IN), int(w * EMU_IN), int(h * EMU_IN))
    )


def _tbl(rows, x, y, w, h, size=12, header_color="1F4E79"):
    nrows, ncols = len(rows), max(len(r) for r in rows)
    col_w = int(w * EMU_IN / ncols)
    grid = "".join('<a:gridCol w="%d"/>' % col_w for _ in range(ncols))
    trs = []
    for ri, row in enumerate(rows):
        tcs = []
        for ci in range(ncols):
            val = row[ci] if ci < len(row) else ""
            if ri == 0:
                # 表头：主题色底 + 白字，避免深底深字读不出
                tcpr = ('<a:tcPr><a:solidFill><a:srgbClr val="%s"/></a:solidFill>'
                        '<a:lnB w="9525"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:lnB>'
                        '</a:tcPr>' % (header_color, header_color))
                para = _p(val, size, bold=True, color="FFFFFF")
            else:
                fill = "F2F2F2" if ri % 2 == 0 else "FFFFFF"
                tcpr = ('<a:tcPr><a:solidFill><a:srgbClr val="%s"/></a:solidFill>'
                        '<a:lnB w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:lnB>'
                        '</a:tcPr>' % fill)
                para = _p(val, size)
            tcs.append('<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>%s</a:txBody>%s</a:tc>' % (para, tcpr))
        trs.append('<a:tr h="%d">%s</a:tr>' % (int(h * EMU_IN / max(1, nrows)), "".join(tcs)))
    return (
        '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="0" name="table"/><p:cNvGraphicFramePr/>'
        '<p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></p:xfrm>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
        '<a:tbl><a:tblPr firstRow="1"/><a:tblGrid>%s</a:tblGrid>%s</a:tbl></a:graphicData>'
        '</a:graphic></p:graphicFrame>' % (int(x * EMU_IN), int(y * EMU_IN), int(w * EMU_IN), int(h * EMU_IN), grid, "".join(trs))
    )


def _slide_xml(sp_shapes, pic_rels=None):
    body = "".join(sp_shapes)
    xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
        '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        + body + '</p:spTree></p:cSld><p:clrMapOvr><a:overrideClrMapping bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2"/></p:clrMapOvr></p:sld>'
    )
    # cNvPr ids must be unique within a slide. Duplicate zero IDs are tolerated by
    # some readers but rejected by LibreOffice and can break downstream editing.
    root = ET.fromstring(xml)
    for index, node in enumerate(root.iter("{%s}cNvPr" % _P_NS), start=1):
        node.set("id", str(index))
    return ET.tostring(root, encoding="unicode")


def _notes_xml(text):
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr/>'
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
        '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>'
        '<a:p><a:r><a:rPr lang="zh-CN" dirty="0"/><a:t>%s</a:t></a:r></a:p>'
        '</p:txBody></p:sp></p:spTree></p:cSld></p:notes>' % _xml(text)
    )


def _contain_fit(img_w, img_h, box_w, box_h):
    """Return (w,h) inches preserving aspect inside box (values in EMU already /EMU_IN floats)."""
    if img_w <= 0 or img_h <= 0:
        return box_w, box_h
    scale = min(box_w / img_w, box_h / img_h)
    return img_w * scale, img_h * scale


def resolve_asset(path, plan_dir=None):
    """Resolve a plan-referenced asset (figure image) to a real file.

    Priority: absolute path → relative to the plan file's directory → relative to
    the current working directory. Plan-relative comes first so a plan stays
    portable when the caller's cwd changes (e.g. run from repo root vs. run dir).

    Raises FileNotFoundError when nothing exists: a missing figure must break the
    build loudly. Silently emitting a deck with the figure dropped produces a
    deck that *looks* built and is wrong — the exact failure mode the gates exist
    to prevent.
    """
    if not path:
        return None
    if os.path.isabs(path):
        if os.path.isfile(path):
            return path
        raise FileNotFoundError("asset not found (absolute): %s" % path)
    candidates = []
    if plan_dir:
        candidates.append(os.path.normpath(os.path.join(plan_dir, path)))
    candidates.append(os.path.normpath(os.path.abspath(path)))
    for cand in candidates:
        if os.path.isfile(cand):
            return cand
    raise FileNotFoundError(
        "asset not found: %r (tried: %s)" % (path, ", ".join(candidates)))


def png_size(path):
    try:
        with open(path, "rb") as f:
            head = f.read(24)
        if head[:8] == b"\x89PNG\r\n\x1a\n":
            w = int.from_bytes(head[16:20], "big")
            h = int.from_bytes(head[20:24], "big")
            return w, h
    except Exception:
        pass
    return None


def jpg_size(path):
    try:
        with open(path, "rb") as f:
            data = f.read()
        i = 2
        while i < len(data):
            if data[i] != 0xFF:
                i += 1
                continue
            marker = data[i + 1]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3):
                h = int.from_bytes(data[i + 5:i + 7], "big")
                w = int.from_bytes(data[i + 7:i + 9], "big")
                return w, h
            if marker in (0xD8, 0x01) or 0xD0 <= marker <= 0xD7:
                i += 2
                continue
            seglen = int.from_bytes(data[i + 2:i + 4], "big")
            i += 2 + seglen
    except Exception:
        pass
    return None


CONTENT_TYPES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Default Extension="png" ContentType="image/png"/>'
    '<Default Extension="jpg" ContentType="image/jpeg"/>'
    '<Default Extension="jpeg" ContentType="image/jpeg"/>'
    '<Default Extension="gif" ContentType="image/gif"/>'
    '<Default Extension="bmp" ContentType="image/bmp"/>'
    '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
    '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
    '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
    '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
    '<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/>'
    '%s'
    '</Types>'
)

ROOT_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
    '</Relationships>'
)

PRESENTATION = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">'
    '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
    '<p:sldIdLst>%SLIDES%</p:sldIdLst>'
    '<p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>'
)

SLIDE_MASTER = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
    '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>'
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="hlink" accent2="folHlink" accent3="accent1" accent4="accent2" accent5="accent3" accent6="accent4" hlink="accent5" folHlink="accent6"/>'
    '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>'
)

SLIDE_LAYOUT = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">'
    '<p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>'
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>'
)

THEME = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Minimal Acad">'
    '<a:themeElements>'
    '<a:clrScheme name="Minimal"><a:dk1><a:srgbClr val="1A1A1A"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
    '<a:dk2><a:srgbClr val="2B3A55"/></a:dk2><a:lt2><a:srgbClr val="F2F5F9"/></a:lt2>'
    '<a:accent1><a:srgbClr val="2B5BA8"/></a:accent1><a:accent2><a:srgbClr val="3E7CB1"/></a:accent2>'
    '<a:accent3><a:srgbClr val="6AA1C4"/></a:accent3><a:accent4><a:srgbClr val="8FB8D8"/></a:accent4>'
    '<a:accent5><a:srgbClr val="B3CFE5"/></a:accent5><a:accent6><a:srgbClr val="D7E6F2"/></a:accent6>'
    '<a:hlink><a:srgbClr val="2B5BA8"/></a:hlink><a:folHlink><a:srgbClr val="6AA1C4"/></a:folHlink></a:clrScheme>'
    '<a:fontScheme name="Minimal"><a:majorFont><a:latin typeface="Arial"/><a:ea typeface="Noto Sans CJK SC"/><a:cs typeface=""/></a:majorFont>'
    '<a:minorFont><a:latin typeface="Arial"/><a:ea typeface="Noto Sans CJK SC"/><a:cs typeface=""/></a:minorFont></a:fontScheme>'
    '<a:fmtScheme name="Minimal"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
    '<a:lnStyleLst><a:ln><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
    '<a:ln><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
    '<a:ln><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
    '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle>'
    '<a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
    '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>'
    '</a:fmtScheme></a:themeElements></a:theme>'
)

NOTES_MASTER = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:notesMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
    '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    '<p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr/>'
    '<p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/>'
    '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>'
    '</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" '
    'accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" '
    'accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
    '<p:notesStyle><a:lvl1pPr><a:defRPr lang="en-US"/></a:lvl1pPr></p:notesStyle></p:notesMaster>'
)


def _build_standalone(spec, out_path):
    meta = spec.get("deck_meta", {})
    slides = spec.get("slides", [])
    font_latin = meta.get("font_latin", "Arial")
    font_ea = meta.get("font_ea", "Noto Sans CJK SC")
    title_color = meta.get("title_color", "2B3A55")
    body_color = meta.get("body_color", "1A1A1A")
    muted_color = meta.get("muted_color", "555555")
    footer_color = meta.get("footer_color", "808080")

    tmp = out_path + ".tmpdir"
    if os.path.exists(tmp):
        shutil.rmtree(tmp)
    os.makedirs(os.path.join(tmp, "ppt", "slides", "_rels"), exist_ok=True)
    os.makedirs(os.path.join(tmp, "ppt", "_rels"), exist_ok=True)
    os.makedirs(os.path.join(tmp, "ppt", "slideLayouts", "_rels"), exist_ok=True)
    os.makedirs(os.path.join(tmp, "ppt", "slideMasters", "_rels"), exist_ok=True)
    os.makedirs(os.path.join(tmp, "ppt", "notesSlides", "_rels"), exist_ok=True)
    os.makedirs(os.path.join(tmp, "ppt", "notesMasters", "_rels"), exist_ok=True)
    os.makedirs(os.path.join(tmp, "ppt", "media"), exist_ok=True)
    os.makedirs(os.path.join(tmp, "ppt", "theme"), exist_ok=True)
    os.makedirs(os.path.join(tmp, "_rels"), exist_ok=True)

    overrides = []
    slide_id_entries = []
    pres_rels = [
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>',
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="notesMasters/notesMaster1.xml"/>'
    ]

    for idx, sl in enumerate(slides, start=1):
        layout = sl.get("layout", "bullets")
        tsize = sl.get("title_size", 28)
        bsize = sl.get("body_size", 18)
        shapes = []
        slide_rels = ['<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>']
        img_rel = 2

        # page number footer
        shapes.append(_txbox("pageno", 12.45, 7.05, 0.6, 0.35,
                             [_p(str(idx), 10, color=footer_color, align="r",
                                 font_latin=font_latin, font_ea=font_ea, space_after=0)],
                             wrap="none", anchor="t"))

        if layout in ("title", "closing"):
            shapes.append(_txbox("title", 1.0, 2.7, 11.33, 1.3,
                                 [_p(sl.get("title", ""), tsize + 8, bold=True, color=title_color, align="ctr",
                                     font_latin=font_latin, font_ea=font_ea, space_after=10)],
                                 wrap="square", anchor="ctr"))
            if sl.get("subtitle"):
                shapes.append(_txbox("subtitle", 1.0, 4.0, 11.33, 1.4,
                                     [_p(line, 16, color="444444", align="ctr",
                                         font_latin=font_latin, font_ea=font_ea, space_after=4)
                                      for line in (sl.get("subtitle") if isinstance(sl.get("subtitle"), list) else [sl.get("subtitle")])],
                                     wrap="square", anchor="t"))
        elif layout == "section":
            shapes.append(_txbox("section", 1.0, 3.0, 11.33, 1.5,
                                 [_p(sl.get("title", ""), 34, bold=True, color="2B5BA8", align="ctr",
                                     font_latin=font_latin, font_ea=font_ea, space_after=0)],
                                 wrap="square", anchor="ctr"))
        elif layout in ("bullets", "bullets+figure", "two-col", "table", "figure"):
            tw = 12.13
            shapes.append(_txbox("title", 0.6, 0.35, tw, 0.9,
                                 [_p(sl.get("title", ""), tsize, bold=True, color=title_color,
                                     font_latin=font_latin, font_ea=font_ea, space_after=0)],
                                 wrap="square", anchor="t"))
            fig = sl.get("figure")
            has_bullets = bool(sl.get("bullets"))
            # 与 python-pptx 路径一致：figure 版式再放要点会把文字压到图上，
            # 这里自动降级为左右分栏，而不是产出重叠页面。
            eff = layout
            if layout == "figure" and has_bullets:
                eff = "bullets+figure"
            elif layout == "table" and has_bullets:
                eff = "table+bullets"
            if fig and fig.get("path") and eff in ("bullets+figure", "figure"):
                fpath = resolve_asset(fig["path"], spec.get("_plan_dir"))
                dims = png_size(fpath) or jpg_size(fpath) or (1600, 1200)
                crop = fig.get("crop") or [0, 0, 0, 0]
                crop = [max(0.0, min(0.45, float(c))) for c in (list(crop) + [0, 0, 0, 0])[:4]]
                cl, ct, cr, cb = crop
                vis_w = max(0.05, 1.0 - cl - cr)
                vis_h = max(0.05, 1.0 - ct - cb)
                if eff == "figure":
                    bx, by, bw, bh = 1.2, 1.35, 10.9, 5.1
                else:
                    bx, by, bw, bh = 8.35, 1.45, 4.35, 4.6
                bw_pts, bh_pts = _contain_fit(dims[0] * vis_w / 96.0, dims[1] * vis_h / 96.0, bw, bh)
                fx = bx + (bw - bw_pts) / 2
                fy = by + (bh - bh_pts) / 2
                shapes.append(_pic("rId%d" % img_rel, fx, fy, bw_pts, bh_pts, crop=crop))
                slide_rels.append('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/img%d%s"/>' % (img_rel, idx, os.path.splitext(fpath)[1].lower()))
                shutil.copyfile(fpath, os.path.join(tmp, "ppt", "media", "img%d%s" % (idx, os.path.splitext(fpath)[1].lower())))
                img_rel += 1
                if fig.get("caption"):
                    if eff == "figure":
                        shapes.append(_txbox("caption", 1.2, 6.5, 10.9, 0.5,
                                             [_p(fig["caption"], 11, italic=True, color=muted_color, align="ctr",
                                                 font_latin=font_latin, font_ea=font_ea, space_after=0)],
                                             wrap="square", anchor="t"))
                    else:
                        shapes.append(_txbox("caption", bx, min(fy + bh_pts + 0.08, 6.95), bw, 0.75,
                                             [_p(fig["caption"], 10, italic=True, color=muted_color,
                                                 font_latin=font_latin, font_ea=font_ea, space_after=0)],
                                             wrap="square", anchor="t"))
                        tw = 7.5
            if eff in ("table", "table+bullets"):
                rows = sl.get("table", {}).get("rows", sl.get("rows", [[""]]))
                th = 3.7 if eff == "table+bullets" else min(0.75 * len(rows), 4.6)
                shapes.append(_tbl(rows, 0.7, 1.5, 11.9, th, size=sl.get("body_size", 14),
                                   header_color=(sl.get("deck_meta") or {}).get("title_color", "1F4E79")))
                if eff == "table+bullets" and has_bullets:
                    paras = [_p(b, bsize, bullet=True, font_latin=font_latin, font_ea=font_ea)
                             for b in sl.get("bullets", [])]
                    shapes.append(_txbox("body", 0.7, 5.45, 11.9, 1.6, paras, wrap="square", anchor="t"))
            elif layout == "two-col":
                cols = sl.get("columns", [[], []])
                colw = 5.85
                for ci, col in enumerate(cols[:2]):
                    cx = 0.6 + ci * (colw + 0.35)
                    paras = [_p(b, bsize, bullet=True, font_latin=font_latin, font_ea=font_ea) for b in col]
                    shapes.append(_txbox("col%d" % ci, cx, 1.45, colw, 5.3, paras, wrap="square", anchor="t"))
            else:
                paras = []
                for b in sl.get("bullets", []):
                    if isinstance(b, dict):
                        paras.append(_p(b.get("text", ""), b.get("size", bsize), bullet=b.get("bullet", True),
                                        bold=b.get("bold", False), color=b.get("color", body_color),
                                        font_latin=font_latin, font_ea=font_ea))
                    else:
                        paras.append(_p(b, bsize, bullet=True, font_latin=font_latin, font_ea=font_ea))
                if paras:
                    anchor = "ctr" if sl.get("_anchor") == "ctr" else "t"
                    shapes.append(_txbox("body", 0.6, 1.45, tw, 5.3, paras, wrap="square", anchor=anchor))

        slide_path = os.path.join(tmp, "ppt", "slides", "slide%d.xml" % idx)
        with open(slide_path, "w", encoding="utf-8") as f:
            f.write(_slide_xml(shapes))
        if sl.get("notes"):
            with open(os.path.join(tmp, "ppt", "notesSlides", "notesSlide%d.xml" % idx), "w", encoding="utf-8") as f:
                f.write(_notes_xml(sl["notes"]))
            with open(os.path.join(tmp, "ppt", "notesSlides", "_rels", "notesSlide%d.xml.rels" % idx), "w", encoding="utf-8") as f:
                f.write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="../notesMasters/notesMaster1.xml"/>'
                        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide%d.xml"/>'
                        "</Relationships>" % idx)
            # link slide -> notesSlide so PowerPoint actually shows the note
            slide_rels.append('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide%d.xml"/>' % (img_rel, idx))
            img_rel += 1
            overrides.append('<Override PartName="/ppt/notesSlides/notesSlide%d.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>' % idx)
        with open(os.path.join(tmp, "ppt", "slides", "_rels", "slide%d.xml.rels" % idx), "w", encoding="utf-8") as f:
            f.write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    + "".join(slide_rels) + "</Relationships>")
        overrides.append('<Override PartName="/ppt/slides/slide%d.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' % idx)
        slide_id_entries.append('<p:sldId id="%d" r:id="rId%d"/>' % (255 + idx, idx + 2))
        pres_rels.append('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide%d.xml"/>' % (idx + 2, idx))

    with open(os.path.join(tmp, "[Content_Types].xml"), "w", encoding="utf-8") as f:
        f.write(CONTENT_TYPES % "".join(overrides))
    with open(os.path.join(tmp, "_rels", ".rels"), "w", encoding="utf-8") as f:
        f.write(ROOT_RELS)
    with open(os.path.join(tmp, "ppt", "presentation.xml"), "w", encoding="utf-8") as f:
        f.write(PRESENTATION.replace("%SLIDES%", "".join(slide_id_entries)))
    with open(os.path.join(tmp, "ppt", "_rels", "presentation.xml.rels"), "w", encoding="utf-8") as f:
        f.write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                + "".join(pres_rels) + "</Relationships>")
    with open(os.path.join(tmp, "ppt", "slideMasters", "slideMaster1.xml"), "w", encoding="utf-8") as f:
        f.write(SLIDE_MASTER)
    with open(os.path.join(tmp, "ppt", "slideMasters", "_rels", "slideMaster1.xml.rels"), "w", encoding="utf-8") as f:
        f.write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
                "</Relationships>")
    with open(os.path.join(tmp, "ppt", "slideLayouts", "slideLayout1.xml"), "w", encoding="utf-8") as f:
        f.write(SLIDE_LAYOUT)
    with open(os.path.join(tmp, "ppt", "slideLayouts", "_rels", "slideLayout1.xml.rels"), "w", encoding="utf-8") as f:
        f.write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
                "</Relationships>")
    with open(os.path.join(tmp, "ppt", "theme", "theme1.xml"), "w", encoding="utf-8") as f:
        f.write(THEME)
    with open(os.path.join(tmp, "ppt", "notesMasters", "notesMaster1.xml"), "w", encoding="utf-8") as f:
        f.write(NOTES_MASTER)
    with open(os.path.join(tmp, "ppt", "notesMasters", "_rels", "notesMaster1.xml.rels"), "w", encoding="utf-8") as f:
        f.write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
                '</Relationships>')

    if os.path.exists(out_path):
        os.remove(out_path)
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        for root, _dirs, files in os.walk(tmp):
            for fn in files:
                full = os.path.join(root, fn)
                rel = os.path.relpath(full, tmp)
                z.write(full, rel.replace(os.sep, "/"))
    shutil.rmtree(tmp)
    return out_path


# Minimal namespaces used when transplanting editable slides into an existing
# template package. The original master/layout/theme parts remain byte-for-byte.
_P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
_SLIDE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
_LAYOUT_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
_IMAGE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
_NOTES_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
_NOTES_MASTER_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster"

ET.register_namespace("a", _A_NS)
ET.register_namespace("r", _R_NS)
ET.register_namespace("p", _P_NS)
ET.register_namespace("", _REL_NS)


def _rels_part(part_name):
    directory, filename = posixpath.split(part_name)
    return posixpath.join(directory, "_rels", filename + ".rels")


def _resolve_part(source_part, target):
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(source_part), target))


def _relative_part(source_part, target_part):
    return posixpath.relpath(target_part, posixpath.dirname(source_part))


def _relationship_target(files, source_part, relationship_type):
    rels_name = _rels_part(source_part)
    if rels_name not in files:
        return None
    root = ET.fromstring(files[rels_name])
    for rel in root.findall("{%s}Relationship" % _REL_NS):
        if rel.get("Type") == relationship_type:
            return _resolve_part(source_part, rel.get("Target", ""))
    return None


def _xml_bytes(root):
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def _scale_slide_xml(data, sx, sy):
    root = ET.fromstring(data)
    for off in root.iter("{%s}off" % _A_NS):
        if off.get("x") is not None:
            off.set("x", str(int(round(int(off.get("x")) * sx))))
        if off.get("y") is not None:
            off.set("y", str(int(round(int(off.get("y")) * sy))))
    for ext in root.iter("{%s}ext" % _A_NS):
        if ext.get("cx") is not None:
            ext.set("cx", str(int(round(int(ext.get("cx")) * sx))))
        if ext.get("cy") is not None:
            ext.set("cy", str(int(round(int(ext.get("cy")) * sy))))
    # 表格的列宽/行高存在 a:gridCol/@w 与 a:tr/@h 里，独立于 graphicFrame 的 ext。
    # 只缩放 ext 会让表框变窄而列仍按原宽排，4:3 下表格直接冲出右边界。
    for grid in root.iter("{%s}gridCol" % _A_NS):
        if grid.get("w") is not None:
            grid.set("w", str(int(round(int(grid.get("w")) * sx))))
    for tr in root.iter("{%s}tr" % _A_NS):
        if tr.get("h") is not None:
            tr.set("h", str(int(round(int(tr.get("h")) * sy))))
    # A template slide must use the template's own color mapping.
    clr = root.find("{%s}clrMapOvr" % _P_NS)
    if clr is not None:
        for child in list(clr):
            clr.remove(child)
        clr.append(ET.Element("{%s}masterClrMapping" % _A_NS))
    root.set("showMasterSp", "1")
    return _xml_bytes(root)



def _template_layouts(files, master_part):
    rels_name = _rels_part(master_part)
    if rels_name not in files:
        return []
    root = ET.fromstring(files[rels_name])
    layouts = []
    for rel in root.findall("{%s}Relationship" % _REL_NS):
        if rel.get("Type") != _LAYOUT_REL:
            continue
        part = _resolve_part(master_part, rel.get("Target", ""))
        if part not in files:
            continue
        layout_root = ET.fromstring(files[part])
        csld = layout_root.find("{%s}cSld" % _P_NS)
        name = (csld.get("name") if csld is not None else None) or posixpath.basename(part)
        ph_types = []
        for ph in layout_root.findall(".//{%s}ph" % _P_NS):
            ph_types.append(ph.get("type") or "body")
        layouts.append({"name": name, "part": part, "placeholders": ph_types})
    return layouts


def _choose_template_layout(layouts, deck_layout):
    if not layouts:
        return None
    kind = (deck_layout or "bullets").lower()
    if kind in ("title", "closing"):
        preferred = ("title slide", "标题幻灯片", "cover", "封面")
    elif kind == "section":
        preferred = ("section header", "节标题", "section", "节")
    elif kind in ("two-col", "bullets+figure"):
        preferred = ("two content", "two column", "两栏", "双栏", "comparison")
    elif kind == "figure":
        preferred = ("picture", "图片", "figure")
    else:
        preferred = ("title and content", "标题和内容", "title only", "仅标题")
    names = [row["name"].lower() for row in layouts]
    for key in preferred:
        kl = key.lower()
        for i, name in enumerate(names):
            if name == kl:
                return layouts[i]["part"]
        for i, name in enumerate(names):
            if name.startswith(kl):
                return layouts[i]["part"]
    for key in preferred:
        kl = key.lower()
        for i, name in enumerate(names):
            if kl in name:
                return layouts[i]["part"]
    # Prefer a blank layout for absolute-positioned fallback shapes; otherwise use
    # a title/body layout so the template's intended content background survives.
    for row in layouts:
        if "blank" in row["name"].lower() or "空白" in row["name"]:
            return row["part"]
    for row in layouts:
        ptypes = set(row["placeholders"])
        if "title" in ptypes and ("body" in ptypes or "obj" in ptypes):
            return row["part"]
    return layouts[0]["part"]



def _ensure_notes_master(files, pres_part, pres_rels_root, ct_root):
    """Add a minimal notes master when a supplied template has none."""
    for rel in pres_rels_root.findall("{%s}Relationship" % _REL_NS):
        if rel.get("Type") == _NOTES_MASTER_REL:
            return _resolve_part(pres_part, rel.get("Target", ""))
    index = 1
    while "ppt/notesMasters/notesMaster%d.xml" % index in files:
        index += 1
    part = "ppt/notesMasters/notesMaster%d.xml" % index
    rels_part = _rels_part(part)
    root = ET.Element("{%s}notesMaster" % _P_NS)
    c_sld = ET.SubElement(root, "{%s}cSld" % _P_NS)
    tree = ET.SubElement(c_sld, "{%s}spTree" % _P_NS)
    nv = ET.SubElement(tree, "{%s}nvGrpSpPr" % _P_NS)
    ET.SubElement(nv, "{%s}cNvPr" % _P_NS, {"id": "1", "name": ""})
    ET.SubElement(nv, "{%s}cNvGrpSpPr" % _P_NS)
    ET.SubElement(nv, "{%s}nvPr" % _P_NS)
    ET.SubElement(tree, "{%s}grpSpPr" % _P_NS)
    shape = ET.SubElement(tree, "{%s}sp" % _P_NS)
    nvsp = ET.SubElement(shape, "{%s}nvSpPr" % _P_NS)
    ET.SubElement(nvsp, "{%s}cNvPr" % _P_NS, {"id": "2", "name": "Notes Placeholder"})
    ET.SubElement(nvsp, "{%s}cNvSpPr" % _P_NS)
    nvpr = ET.SubElement(nvsp, "{%s}nvPr" % _P_NS)
    ET.SubElement(nvpr, "{%s}ph" % _P_NS, {"type": "body", "idx": "1"})
    ET.SubElement(shape, "{%s}spPr" % _P_NS)
    tx = ET.SubElement(shape, "{%s}txBody" % _P_NS)
    ET.SubElement(tx, "{%s}bodyPr" % _A_NS)
    ET.SubElement(tx, "{%s}lstStyle" % _A_NS)
    para = ET.SubElement(tx, "{%s}p" % _A_NS)
    ET.SubElement(para, "{%s}endParaRPr" % _A_NS, {"lang": "en-US"})
    ET.SubElement(root, "{%s}clrMap" % _P_NS, {
        "bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2",
        "accent1": "accent1", "accent2": "accent2", "accent3": "accent3",
        "accent4": "accent4", "accent5": "accent5", "accent6": "accent6",
        "hlink": "hlink", "folHlink": "folHlink"})
    notes_style = ET.SubElement(root, "{%s}notesStyle" % _P_NS)
    lvl = ET.SubElement(notes_style, "{%s}lvl1pPr" % _A_NS)
    ET.SubElement(lvl, "{%s}defRPr" % _A_NS, {"lang": "en-US"})
    files[part] = _xml_bytes(root)

    theme_part = next((n for n in sorted(files)
                       if n.startswith("ppt/theme/") and n.endswith(".xml")), None)
    rels_root = ET.Element("{%s}Relationships" % _REL_NS)
    if theme_part:
        ET.SubElement(rels_root, "{%s}Relationship" % _REL_NS,
                      {"Id": "rId1",
                       "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
                       "Target": _relative_part(part, theme_part)})
    files[rels_part] = _xml_bytes(rels_root)

    used = []
    for rel in pres_rels_root:
        m = re.fullmatch(r"rId(\d+)", rel.get("Id", ""))
        if m:
            used.append(int(m.group(1)))
    new_rid = "rId%d" % (max(used + [0]) + 1)
    ET.SubElement(pres_rels_root, "{%s}Relationship" % _REL_NS,
                  {"Id": new_rid, "Type": _NOTES_MASTER_REL,
                   "Target": _relative_part(pres_part, part)})
    if not any(x.get("PartName") == "/" + part for x in ct_root.findall("{%s}Override" % _CT_NS)):
        ET.SubElement(ct_root, "{%s}Override" % _CT_NS,
                      {"PartName": "/" + part,
                       "ContentType": "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"})
    return part


def _merge_template_package(minimal_pptx, template_pptx, out_path, spec=None):
    """Use the template package as the base and transplant editable slide parts.

    This stdlib-only path preserves the original slide master, layout collection,
    theme, theme colors, notes master and template-level assets. Slides use the
    first layout of the first master; text/figure positions remain the Skill's
    measured fallback geometry and are explicitly recorded as such.
    """
    with zipfile.ZipFile(template_pptx, "r") as zt:
        files = {n: zt.read(n) for n in zt.namelist() if not n.endswith("/")}
    with zipfile.ZipFile(minimal_pptx, "r") as zm:
        mini = {n: zm.read(n) for n in zm.namelist() if not n.endswith("/")}

    pres_part = "ppt/presentation.xml"
    pres_rels_part = "ppt/_rels/presentation.xml.rels"
    if pres_part not in files or pres_rels_part not in files:
        raise ValueError("template is missing presentation.xml or its relationships")

    # Relationship types are absolute URIs; use the exact slideMaster URI.
    layout_part = _relationship_target(files, pres_part,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster")
    if not layout_part:
        raise ValueError("template has no slide master relationship")
    layouts = _template_layouts(files, layout_part)
    if not layouts:
        raise ValueError("template master has no readable slide layouts")
    notes_master_part = _relationship_target(files, pres_part, _NOTES_MASTER_REL)

    pres_root = ET.fromstring(files[pres_part])
    size = pres_root.find("{%s}sldSz" % _P_NS)
    template_w = int(size.get("cx")) if size is not None else SLIDE_W
    template_h = int(size.get("cy")) if size is not None else SLIDE_H
    mini_pres = ET.fromstring(mini[pres_part])
    mini_size = mini_pres.find("{%s}sldSz" % _P_NS)
    mini_w = int(mini_size.get("cx")) if mini_size is not None else SLIDE_W
    mini_h = int(mini_size.get("cy")) if mini_size is not None else SLIDE_H
    sx, sy = template_w / float(mini_w), template_h / float(mini_h)

    slide_names = sorted([n for n in mini if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)],
                         key=lambda n: int(re.search(r"(\d+)", n).group(1)))
    if not slide_names:
        raise ValueError("minimal fallback produced no slide parts")

    # Rebuild the presentation slide list while preserving all non-slide rels.
    sld_id_list = pres_root.find("{%s}sldIdLst" % _P_NS)
    if sld_id_list is None:
        sld_id_list = ET.Element("{%s}sldIdLst" % _P_NS)
        insert_before = pres_root.find("{%s}sldSz" % _P_NS)
        if insert_before is not None:
            pres_root.insert(list(pres_root).index(insert_before), sld_id_list)
        else:
            pres_root.append(sld_id_list)
    existing_ids = [int(x.get("id", "255")) for x in sld_id_list]
    next_slide_id = max(existing_ids + [255]) + 1
    for child in list(sld_id_list):
        sld_id_list.remove(child)

    rels_root = ET.fromstring(files[pres_rels_part])
    for rel in list(rels_root):
        if rel.get("Type", "").endswith("/slide"):
            rels_root.remove(rel)
    used_rids = []
    for rel in rels_root:
        m = re.fullmatch(r"rId(\d+)", rel.get("Id", ""))
        if m:
            used_rids.append(int(m.group(1)))
    next_rid = max(used_rids + [0]) + 1

    content_types_part = "[Content_Types].xml"
    if content_types_part not in files:
        raise ValueError("template is missing [Content_Types].xml")
    ct_root = ET.fromstring(files[content_types_part])
    existing_defaults = {e.get("Extension", "").lower() for e in ct_root.findall("{%s}Default" % _CT_NS)}
    existing_overrides = {e.get("PartName") for e in ct_root.findall("{%s}Override" % _CT_NS)}
    if not notes_master_part:
        notes_master_part = _ensure_notes_master(files, pres_part, rels_root, ct_root)

    for idx, mini_slide in enumerate(slide_names, start=1):
        slide_part = "ppt/slides/slide%d.xml" % idx
        mini_rels_part = _rels_part(mini_slide)
        if mini_rels_part not in mini:
            raise ValueError("missing relationships for %s" % mini_slide)
        slide_rels_root = ET.fromstring(mini[mini_rels_part])
        slide_rels_new = ET.Element("{%s}Relationships" % _REL_NS)
        notes_part = None
        slide_specs = (spec or {}).get("slides", [])
        slide_spec = slide_specs[idx - 1] if idx - 1 < len(slide_specs) else {}
        layout_target = _choose_template_layout(layouts, slide_spec.get("layout", "bullets"))
        if not layout_target or layout_target not in files:
            raise ValueError("could not select a template layout for slide %d" % idx)
        for rel in slide_rels_root.findall("{%s}Relationship" % _REL_NS):
            rtype = rel.get("Type", "")
            rid = rel.get("Id")
            target = rel.get("Target", "")
            if rtype == _LAYOUT_REL:
                ET.SubElement(slide_rels_new, "{%s}Relationship" % _REL_NS,
                              {"Id": rid, "Type": _LAYOUT_REL,
                               "Target": _relative_part(slide_part, layout_target)})
            elif rtype == _IMAGE_REL:
                src_media = _resolve_part(mini_slide, target)
                if src_media not in mini:
                    raise ValueError("missing embedded image part: %s" % src_media)
                ext = os.path.splitext(src_media)[1].lower() or ".bin"
                media_name = "paper2deck_s%d_%s%s" % (idx, rid, ext)
                dst_media = "ppt/media/" + media_name
                files[dst_media] = mini[src_media]
                ET.SubElement(slide_rels_new, "{%s}Relationship" % _REL_NS,
                              {"Id": rid, "Type": _IMAGE_REL,
                               "Target": _relative_part(slide_part, dst_media)})
                if ext.lstrip(".") not in existing_defaults:
                    mime = {"png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg",
                            "gif": "image/gif", "bmp": "image/bmp"}.get(ext.lstrip("."), "application/octet-stream")
                    ET.SubElement(ct_root, "{%s}Default" % _CT_NS,
                                  {"Extension": ext.lstrip("."), "ContentType": mime})
                    existing_defaults.add(ext.lstrip("."))
            elif rtype == _NOTES_REL:
                notes_part = _resolve_part(mini_slide, target)
            else:
                # Preserve any other slide-level relationship (e.g. tags/comments).
                ET.SubElement(slide_rels_new, "{%s}Relationship" % _REL_NS,
                              {"Id": rid, "Type": rtype, "Target": target})

        # A template-aware fallback keeps speaker notes when its notes master exists.
        if notes_part and notes_master_part and notes_part in mini:
            dst_notes = "ppt/notesSlides/notesSlide%d.xml" % idx
            files[dst_notes] = mini[notes_part]
            notes_rels_new = ET.Element("{%s}Relationships" % _REL_NS)
            ET.SubElement(notes_rels_new, "{%s}Relationship" % _REL_NS,
                          {"Id": "rId1", "Type": _NOTES_MASTER_REL,
                           "Target": _relative_part(dst_notes, notes_master_part)})
            ET.SubElement(notes_rels_new, "{%s}Relationship" % _REL_NS,
                          {"Id": "rId2", "Type": _SLIDE_REL,
                           "Target": _relative_part(dst_notes, slide_part)})
            files[_rels_part(dst_notes)] = _xml_bytes(notes_rels_new)
            ET.SubElement(slide_rels_new, "{%s}Relationship" % _REL_NS,
                          {"Id": "rIdNotes", "Type": _NOTES_REL,
                           "Target": _relative_part(slide_part, dst_notes)})
            if "/" + dst_notes not in existing_overrides:
                ET.SubElement(ct_root, "{%s}Override" % _CT_NS,
                              {"PartName": "/" + dst_notes,
                               "ContentType": "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"})
                existing_overrides.add("/" + dst_notes)

        files[slide_part] = _scale_slide_xml(mini[mini_slide], sx, sy)
        files[_rels_part(slide_part)] = _xml_bytes(slide_rels_new)
        override_name = "/" + slide_part
        if override_name not in existing_overrides:
            ET.SubElement(ct_root, "{%s}Override" % _CT_NS,
                          {"PartName": override_name,
                           "ContentType": "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"})
            existing_overrides.add(override_name)

        rid = "rId%d" % next_rid
        next_rid += 1
        ET.SubElement(rels_root, "{%s}Relationship" % _REL_NS,
                      {"Id": rid, "Type": _SLIDE_REL,
                       "Target": "slides/slide%d.xml" % idx})
        ET.SubElement(sld_id_list, "{%s}sldId" % _P_NS,
                      {"id": str(next_slide_id), "{%s}id" % _R_NS: rid})
        next_slide_id += 1

    files[pres_part] = _xml_bytes(pres_root)
    ET.register_namespace("", _REL_NS)
    files[pres_rels_part] = _xml_bytes(rels_root)
    ET.register_namespace("", _CT_NS)
    files[content_types_part] = _xml_bytes(ct_root)

    tmp_out = out_path + ".tmp"
    if os.path.exists(tmp_out):
        os.remove(tmp_out)
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    with zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in files.items():
            zout.writestr(name, data)
    os.replace(tmp_out, out_path)
    chosen_layouts = []
    layout_by_part = {row["part"]: row["name"] for row in layouts}
    for row in (spec or {}).get("slides", []):
        part = _choose_template_layout(layouts, row.get("layout", "bullets"))
        chosen_layouts.append({"deck_layout": row.get("layout", "bullets"),
                              "template_layout": layout_by_part.get(part),
                              "template_layout_part": part})
    return {"layout_parts": chosen_layouts, "notes_master": bool(notes_master_part),
            "notes_embedded": bool(notes_master_part), "slides": len(slide_names),
            "scale": {"x": round(sx, 4), "y": round(sy, 4)}}


def build(spec, out_path, template_path=None, template_report=None):
    """Build standalone, or preserve a supplied template with a stdlib OOXML merge."""
    if template_path and os.path.isfile(template_path):
        temp_deck = out_path + ".standalone.tmp.pptx"
        try:
            _build_standalone(spec, temp_deck)
            result = _merge_template_package(temp_deck, template_path, out_path, spec)
            return {"path": out_path, "template_applied": True,
                    "inheritance": "template_master_theme_preserved; selected_layout; fallback_geometry",
                    "template_merge": result}
        finally:
            if os.path.exists(temp_deck):
                os.remove(temp_deck)
    _build_standalone(spec, out_path)
    return {"path": out_path, "template_applied": False,
            "inheritance": "standalone_minimal_fallback"}


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("usage: pptx_minimal.py spec.json out.pptx [template.pptx]", file=sys.stderr)
        sys.exit(2)
    try:
        with open(sys.argv[1], "r", encoding="utf-8") as f:
            spec = json.load(f)
        spec["_plan_dir"] = os.path.dirname(os.path.abspath(sys.argv[1]))
        result = build(spec, sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else None)
        print("written:", json.dumps(result, ensure_ascii=False))
    except Exception as exc:
        print("pptx_minimal failed: %s: %s" % (type(exc).__name__, exc), file=sys.stderr)
        sys.exit(1)
