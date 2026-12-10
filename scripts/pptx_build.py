#!/usr/bin/env python3
"""pptx_build.py — deck.json -> deck.pptx with pre-flight layout budget.

Preferred path: python-pptx (better fidelity, template inheritance).
Fallback path: pptx_minimal (pure stdlib, always works offline).

Usage:
  python3 pptx_build.py deck.json out.pptx [template.pptx] [--log layout_log.json]

Behavior:
  1. Runs layout_budget on every slide; shrinks fonts along the ladder or
     flags "trim" when even the floor size overflows.
  2. If a template is given AND python-pptx is available, clones the template
     and fills its own blank/layout placeholders only if usable; otherwise
     builds standalone slides (template master untouched where possible).
  3. Writes layout_log.json recording every size decision (auditable).
"""
import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import layout_budget as LB  # noqa: E402
from pptx_minimal import resolve_asset  # noqa: E402

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    HAVE_PPTX = True
except Exception:
    HAVE_PPTX = False


def _layout_catalog(prs):
    """Map layout name + its placeholder types for template slot filling."""
    from pptx.oxml.ns import qn
    cat = []
    for lay in prs.slide_layouts:
        phs = []
        try:
            for ph in lay.placeholders:
                el = ph._element
                pe = el.find(qn("p:nvSpPr") + "/" + qn("p:nvPr") + "/" + qn("p:ph"))
                ptype = pe.get("type") if pe is not None else None
                phs.append({"idx": ph.placeholder_format.idx, "type": ptype or "body",
                            "name": ph.name})
        except Exception:
            pass
        cat.append({"layout": lay, "name": lay.name, "placeholders": phs})
    return cat


def _pick_template_layout(cat, want):
    """Keyword mapping deck layout -> template layout object (best match).

    Matching order per key: exact name -> name startswith -> substring. Ambiguous
    short keys like bare "title"/"标题" are avoided so a title slide does not fall
    onto "Title and Content" (whose name merely contains "title").
    """
    keymap = {
        "title": ("title slide", "标题幻灯片", "cover", "封面"),
        "closing": ("title slide", "thank", "thanks", "封面", "标题幻灯片"),
        "section": ("section header", "节标题", "section"),
        "bullets": ("title and content", "标题和内容", "1 title and content", "title only", "仅标题"),
        "bullets+figure": ("two content", "two column", "两栏", "双栏", "comparison", "title and content"),
        "two-col": ("two content", "two column", "两栏", "双栏", "comparison"),
        "table": ("title only", "仅标题", "title and content", "blank"),
        "figure": ("title only", "仅标题", "picture", "title and content", "blank"),
        "blank": ("blank", "空白"),
    }
    keys = keymap.get(want, keymap["bullets"])
    lowered = [(k["name"].lower(), k) for k in cat]
    for key in keys:
        kl = key.lower()
        for name, entry in lowered:
            if name == kl:
                return entry
        for name, entry in lowered:
            if name.startswith(kl):
                return entry
    for key in keys:
        kl = key.lower()
        for name, entry in lowered:
            if kl in name:
                return entry
    # fallback: layout with a title placeholder, else blank-ish last layout
    for name, entry in lowered:
        if any(p["type"] in ("title", "ctrTitle") for p in entry["placeholders"]):
            return entry
    return cat[-1] if cat else None


def _fill_placeholder(ph, text, size=None, bold=None, italic=None, color=None,
                      latin=None, ea=None, clear=True, anchor=None):
    tf = ph.text_frame
    if clear:
        tf.clear()
    if anchor is not None:
        try:
            tf.vertical_anchor = anchor
        except Exception:
            pass
    lines = text if isinstance(text, list) else [text]
    first = True
    for line in lines:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        r = p.add_run()
        r.text = str(line)
        if size is not None:
            r.font.size = Pt(size)
        if bold is not None:
            r.font.bold = bold
        if italic is not None:
            r.font.italic = italic
        if color is not None:
            r.font.color.rgb = color
        if latin:
            r.font.name = latin
        if ea:
            try:
                rPr = r._r.get_or_add_rPr()
                from pptx.oxml.ns import qn
                ea_el = rPr.find(qn("a:ea"))
                if ea_el is None:
                    ea_el = rPr.makeelement(qn("a:ea"), {})
                    rPr.append(ea_el)
                ea_el.set("typeface", ea)
            except Exception:
                pass


def _theme_accent(report):
    """模板主题 accent1，用于强调色（真实继承主题色而非自造配色）。"""
    try:
        cols = [c for c in (report or {}).get("theme_colors") or [] if c and len(c) == 6]
        return RGBColor.from_string(cols[0]) if cols else None
    except Exception:
        return None


def build_with_pythonpptx(spec, out_path, template_path=None, log=None, report=None):
    try:
        prs = Presentation(template_path) if template_path else Presentation()
    except Exception as e:
        # 模板不可用：降级为学术默认版式，如实登记，不中断构建
        if log is not None:
            log["warnings"].append({"issue": "template_unusable",
                                    "detail": "%s: %s" % (type(e).__name__, e),
                                    "fallback": "academic_default_layout"})
        template_path = None
        prs = Presentation()
    if not template_path:
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
    else:
        # A supplied template may contain example/content slides. Keep its masters,
        # layouts and theme, but replace those sample slides instead of appending to
        # them; otherwise the final deck silently contains unrelated template pages.
        try:
            existing_ids = list(prs.slides._sldIdLst)
            if log is not None:
                log["template_source_slide_count"] = len(existing_ids)
            for slide_id in existing_ids:
                rel_id = slide_id.rId
                prs.part.drop_rel(rel_id)
                prs.slides._sldIdLst.remove(slide_id)
        except Exception as exc:
            if log is not None:
                log["warnings"].append({"issue": "template_sample_slide_cleanup_failed",
                                        "detail": "%s: %s" % (type(exc).__name__, str(exc)[:200])})
            raise
    blank = None
    try:
        for lay in prs.slide_layouts:
            if lay.name.lower() in ("blank", "空白"):
                blank = lay
                break
        if blank is None:
            blank = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[-1]
    except Exception:
        blank = prs.slide_layouts[-1]
    catalog = _layout_catalog(prs) if template_path else []

    DARK = RGBColor(0x2B, 0x3A, 0x55)
    BODY = RGBColor(0x1A, 0x1A, 0x1A)
    GREY = RGBColor(0x55, 0x55, 0x55)
    META = RGBColor(0x80, 0x80, 0x80)
    BLUE = RGBColor(0x2B, 0x5B, 0xA8)

    def set_font(run, size, bold=False, italic=False, color=BODY, latin=None, ea=None):
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        if color is not None:
            run.font.color.rgb = color
        if latin:
            run.font.name = latin
        if ea:
            try:
                rPr = run._r.get_or_add_rPr()
                from pptx.oxml.ns import qn
                ea_el = rPr.find(qn("a:ea"))
                if ea_el is None:
                    ea_el = rPr.makeelement(qn("a:ea"), {})
                    rPr.append(ea_el)
                ea_el.set("typeface", ea)
            except Exception:
                pass

    def add_text(slide, x, y, w, h, wrap_text=True):
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = wrap_text
        try:
            tf.auto_size = None
        except Exception:
            pass
        return tb, tf

    def para(tf, text, size, bullet=False, bold=False, italic=False, color=BODY,
             align=None, first=False, latin=None, ea=None):
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        if align:
            p.alignment = align
        try:
            p.space_after = Pt(6)
        except Exception:
            pass
        r = p.add_run()
        r.text = str(text)
        set_font(r, size, bold, italic, color, latin, ea)
        return p

    def _ph_by_type(placeholder_list, *types):
        for ph in placeholder_list:
            el = ph._element
            from pptx.oxml.ns import qn
            pe = el.find(qn("p:nvSpPr") + "/" + qn("p:nvPr") + "/" + qn("p:ph"))
            pt = (pe.get("type") if pe is not None else None) or "body"
            if pt in types:
                return ph
        return None

    meta = spec.get("deck_meta", {})
    # 有模板且 deck_meta 未显式指定字体 -> 完全不设 typeface，交给母版主题继承
    # （真实继承：改主题即整册换字，run 上不残留硬化字体）
    if template_path and not (meta.get("font_latin") or meta.get("font_ea")):
        latin = ea = None
        inherit_fonts = True
    else:
        latin = meta.get("font_latin", "Arial")
        ea = meta.get("font_ea", "Noto Sans CJK SC")
        inherit_fonts = False
    accent = _theme_accent(report) if template_path else None
    BLUE = accent or BLUE
    if template_path:
        # 占位符内标题颜色不显式设置 -> 继承版式/母版主题色（真实继承，改主题即变色）
        DARK = None
    if log is not None:
        log["font_mode"] = "theme_inherit" if inherit_fonts else "explicit"
        log["accent_color"] = str(accent) if accent else None

    # 页码：模板版式带 sldNum 占位符时按该几何补真实页码域；否则用右下角兜底。
    # 缺页码会让"页脚要求"这一项在模板适配里直接失分，也让逐页证据定位变难。
    sldnum_geom = None
    for lay in (report or {}).get("layouts") or []:
        for p in lay.get("placeholders") or []:
            if p.get("type") == "sldNum":
                g = p.get("geom") or {}
                if g.get("w") and g.get("h"):
                    sldnum_geom = (g.get("x", 12.4), g.get("y", 7.05), g.get("w", 0.7), g.get("h", 0.35))
                    break
        if sldnum_geom:
            break
    if sldnum_geom is None and template_path:
        sldnum_geom = (prs.slide_width / 914400.0 - 0.95,
                       prs.slide_height / 914400.0 - 0.42, 0.7, 0.35)

    def add_slide_number(slide, idx, geom):
        x, y, w, h = geom
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tb.name = "pageno"
        tf = tb.text_frame
        tf.word_wrap = False
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.RIGHT
        from pptx.oxml.ns import qn
        import uuid
        fld = p._p.makeelement(
            qn("a:fld"),
            {"id": "{%s}" % str(uuid.uuid5(uuid.NAMESPACE_DNS, "p2d-%d" % idx)).upper(),
             "type": "slidenum"})
        rpr = fld.makeelement(qn("a:rPr"), {"lang": "en-US", "sz": "1000"})
        fill = rpr.makeelement(qn("a:solidFill"), {})
        fill.append(fill.makeelement(qn("a:srgbClr"), {"val": "808080"}))
        rpr.append(fill)
        fld.append(rpr)
        t = fld.makeelement(qn("a:t"), {})
        t.text = str(idx)
        fld.append(t)
        p._p.append(fld)

    for idx, sl in enumerate(spec.get("slides", []), start=1):
        layout = sl.get("layout", "bullets")
        tsize = sl.get("title_size", 28)
        bsize = sl.get("body_size", 18) or 18
        tentry = _pick_template_layout(catalog, layout) if catalog else None
        slide = prs.slides.add_slide(tentry["layout"] if tentry else blank)
        used_phs = []
        inherit = "standalone"
        title_ph = body_ph = None
        if tentry is not None:
            phs = list(slide.placeholders)
            title_ph = _ph_by_type(phs, "title", "ctrTitle")
            body_ph = _ph_by_type(phs, "body", "subTitle", "objText")
            inherit = "real" if (title_ph is not None or body_ph is not None) else "standalone"
            if title_ph is not None:
                used_phs.append(title_ph.placeholder_format.idx)
            if body_ph is not None:
                used_phs.append(body_ph.placeholder_format.idx)
        if log is not None:
            entry = next((e for e in (log.get("slides") or []) if e.get("no") == idx), None)
            if entry is None:
                entry = {"no": idx}
                log.setdefault("slides", []).append(entry)
            entry.update({"template_layout": tentry["name"] if tentry else None,
                          "placeholders_used": used_phs, "inheritance": inherit})

        # 页码：标题页不加，其余页统一补；模板有 sldNum 几何时按模板位置
        if layout not in ("title",) or idx > 1:
            try:
                if sldnum_geom is not None:
                    add_slide_number(slide, idx, sldnum_geom)
                elif inherit == "standalone":
                    pnbox, tf = add_text(slide, 12.4, 7.05, 0.7, 0.35, wrap_text=False)
                    pnbox.name = "pageno"
                    para(tf, str(idx), 10, color=META, align=PP_ALIGN.RIGHT, first=True,
                         latin=latin, ea=ea)
            except Exception as exc:
                if log is not None:
                    log["warnings"].append({"slide": idx, "issue": "slide_number_failed",
                                            "detail": "%s: %s" % (type(exc).__name__, exc)})

        # 版式与内容冲突的兜底：figure 版式只有一块图区，若还要放要点就自动改为
        # 左右分栏（图右、文左），而不是把要点叠在图上；table 版式把表压到上部、
        # 要点放到下部。两者都写入日志，不静默改变计划。
        effective_layout = layout
        if layout == "figure" and sl.get("bullets"):
            effective_layout = "bullets+figure"
            if log is not None:
                log["warnings"].append({"slide": idx, "issue": "layout_promoted",
                                        "detail": "figure+bullets -> bullets+figure (prevents text over image)"})
        elif layout == "table" and sl.get("bullets"):
            effective_layout = "table+bullets"
            if log is not None:
                log["warnings"].append({"slide": idx, "issue": "layout_split",
                                        "detail": "table+bullets -> table on top, bullets below"})

        if layout in ("title", "closing"):
            if title_ph is not None:
                _fill_placeholder(title_ph, sl.get("title", ""), size=tsize + 8, bold=True,
                                  color=DARK, latin=latin, ea=ea)
            else:
                _, tf = add_text(slide, 1.0, 2.7, 11.33, 1.3)
                para(tf, sl.get("title", ""), tsize + 8, bold=True, color=DARK,
                     align=PP_ALIGN.CENTER, first=True, latin=latin, ea=ea)
            sub = sl.get("subtitle")
            if sub:
                lines = sub if isinstance(sub, list) else [sub]
                if body_ph is not None:
                    _fill_placeholder(body_ph, lines, size=16, color=GREY, latin=latin, ea=ea)
                else:
                    _, tf = add_text(slide, 1.0, 4.0, 11.33, 1.4)
                    for i, line in enumerate(lines):
                        para(tf, line, 16, color=GREY, align=PP_ALIGN.CENTER,
                             first=(i == 0), latin=latin, ea=ea)
        elif layout == "section":
            if title_ph is not None:
                _fill_placeholder(title_ph, sl.get("title", ""), size=34, bold=True,
                                  color=BLUE, latin=latin, ea=ea)
            else:
                _, tf = add_text(slide, 1.0, 3.0, 11.33, 1.5)
                para(tf, sl.get("title", ""), 34, bold=True, color=BLUE,
                     align=PP_ALIGN.CENTER, first=True, latin=latin, ea=ea)
        else:
            if title_ph is not None:
                _fill_placeholder(title_ph, sl.get("title", ""), size=tsize, bold=True,
                                  color=DARK, latin=latin, ea=ea)
            else:
                _, tf = add_text(slide, 0.6, 0.35, 12.13, 0.9)
                para(tf, sl.get("title", ""), tsize, bold=True, color=DARK, first=True, latin=latin, ea=ea)

            fig = sl.get("figure")
            body_w = 12.13
            fig_path = None
            if fig and fig.get("path"):
                # 图片路径按「plan 文件所在目录 → cwd」解析；找不到就直接抛错。
                # 以前这里是静默跳过，结果 deck 少一张图却仍然"构建成功"，
                # 只能等到成稿复验才发现——把错误延后到最贵的环节。
                fig_path = resolve_asset(fig["path"], spec.get("_plan_dir"))
            if fig_path:
                if effective_layout == "figure":
                    bx, by, bw, bh = 1.2, 1.35, 10.9, 5.0
                else:
                    bx, by, bw, bh = 8.35, 1.45, 4.35, 4.6
                    body_w = 7.5
                try:
                    # contain-fit: compute via PIL if available else fix width
                    from PIL import Image
                    with Image.open(fig_path) as im:
                        iw, ih = im.size
                    # 可选裁剪：figure.crop=[l,t,r,b]（0~1 比例），用于只放多面板图中的
                    # 关键面板。整张 9 面板图缩到 4.35in 宽时面板标签读不出，这是
                    # 学术汇报里最常见的"图有了但看不清"问题。
                    crop = fig.get("crop") or [0, 0, 0, 0]
                    crop = [max(0.0, min(0.45, float(c))) for c in (list(crop) + [0, 0, 0, 0])[:4]]
                    cl, ct, cr, cb = crop
                    vis_w = max(0.05, 1.0 - cl - cr)
                    vis_h = max(0.05, 1.0 - ct - cb)
                    scale = min(bw / (iw * vis_w / 96.0), bh / (ih * vis_h / 96.0))
                    w_in, h_in = iw * vis_w / 96.0 * scale, ih * vis_h / 96.0 * scale
                    pic = slide.shapes.add_picture(fig_path, Inches(bx + (bw - w_in) / 2),
                                                   Inches(by + (bh - h_in) / 2),
                                                   Inches(w_in), Inches(h_in))
                    if any(crop):
                        pic.crop_left, pic.crop_top = cl, ct
                        pic.crop_right, pic.crop_bottom = cr, cb
                        if log is not None:
                            log.setdefault("figure_crops", []).append(
                                {"slide": idx, "crop": crop, "panel_size_in": [round(w_in, 2), round(h_in, 2)]})
                    if fig.get("caption"):
                        # 图注紧跟图片实际下沿，而不是固定贴到图区底部：
                        # 裁剪或宽高比偏窄时，固定位置会留下大片空白。
                        img_bottom = by + (bh - h_in) / 2 + h_in
                        cy = min(img_bottom + 0.08, 6.95)
                        capbox, ctf = add_text(slide, bx, cy, bw, 0.5)
                        capbox.name = "caption"
                        para(ctf, fig["caption"], 10, italic=True, color=GREY,
                             align=PP_ALIGN.CENTER if effective_layout == "figure" else None,
                             first=True, latin=latin, ea=ea)
                except Exception as e:
                    if log is not None:
                        log.setdefault("warnings", []).append(
                            {"slide": idx, "issue": "figure_embed_failed", "detail": str(e)})

            if layout in ("table", "table+bullets"):
                rows = sl.get("table", {}).get("rows") or sl.get("rows") or []
                if rows:
                    nrows, ncols = len(rows), max(len(r) for r in rows)
                    th = min(0.55 * nrows, 3.9) if effective_layout == "table+bullets" else min(0.5 * nrows, 5.2)
                    gt = slide.shapes.add_table(nrows, ncols, Inches(0.7), Inches(1.5),
                                                Inches(11.9), Inches(th)).table
                    # 表头对比度：表格样式默认把首行填成主题色，若正文色再被强制成
                    # 深灰，就是深底深字——投影时完全读不出。这里显式给表头白字+主题色底。
                    hdr = accent or BLUE
                    for ri, row in enumerate(rows):
                        for ci in range(ncols):
                            cell = gt.cell(ri, ci)
                            cell.text = str(row[ci]) if ci < len(row) else ""
                            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                            try:
                                cell.fill.solid()
                                cell.fill.fore_color.rgb = hdr if ri == 0 else (
                                    RGBColor(0xF2, 0xF2, 0xF2) if ri % 2 == 0 else RGBColor(0xFF, 0xFF, 0xFF))
                            except Exception:
                                pass
                            for p in cell.text_frame.paragraphs:
                                for r in p.runs:
                                    set_font(r, sl.get("body_size", 14), bold=(ri == 0),
                                             color=(RGBColor(0xFF, 0xFF, 0xFF) if ri == 0 else BODY))
                if effective_layout == "table+bullets" and sl.get("bullets"):
                    _, btf = add_text(slide, 0.7, 5.55, 11.9, 1.5)
                    for i, b in enumerate(sl.get("bullets") or []):
                        t = b.get("text", "") if isinstance(b, dict) else str(b)
                        para(btf, "• " + t, sl.get("body_size", 14), first=(i == 0),
                             latin=latin, ea=ea)
            elif layout == "two-col":
                cols = sl.get("columns", [[], []])[:2]
                colw = 5.85
                for ci, col in enumerate(cols):
                    _, ctf = add_text(slide, 0.6 + ci * (colw + 0.35), 1.45, colw, 5.3)
                    for i, b in enumerate(col):
                        t = b.get("text", "") if isinstance(b, dict) else str(b)
                        para(ctf, "• " + t if not t.startswith("• ") else t,
                             bsize, first=(i == 0), latin=latin, ea=ea)
            else:
                anchor = MSO_ANCHOR.MIDDLE if sl.get("_anchor") == "ctr" else MSO_ANCHOR.TOP
                if body_ph is not None and effective_layout != "bullets+figure":
                    # Real placeholder: let the template's list style render the
                    # bullet glyph. Prepending a manual "• " produces double bullets
                    # when the layout/master already supplies buChar.
                    _fill_placeholder(body_ph, [(b.get("text", "") if isinstance(b, dict) else str(b))
                                                for b in sl.get("bullets", [])],
                                      size=bsize, latin=latin, ea=ea, anchor=anchor)
                else:
                    box_h = 5.3
                    box_y = 1.45
                    if sl.get("_anchor") == "ctr":
                        # 内容少时垂直居中，避免整页下半部留白
                        est = LB.fill_ratio(sl, body_w, 5.3, bsize) * 5.3
                        box_h = max(1.4, min(5.3, est + 0.6))
                        box_y = 1.45 + (5.3 - box_h) / 2.0
                    _, btf = add_text(slide, 0.6, box_y, body_w, box_h)
                    btf.vertical_anchor = anchor
                    bullets = sl.get("bullets", [])
                    for i, b in enumerate(bullets):
                        if isinstance(b, dict):
                            para(btf, "• " + b.get("text", ""), b.get("size", bsize),
                                 bold=b.get("bold", False), color=b.get("color", BODY),
                                 first=(i == 0), latin=latin, ea=ea)
                        else:
                            para(btf, "• " + b, bsize, first=(i == 0), latin=latin, ea=ea)
        if sl.get("notes"):
            slide.notes_slide.notes_text_frame.text = sl["notes"]

    # Layout coordinates are authored against a 16:9 canvas. Scale shape geometry
    # to the real template dimensions before saving (e.g. 4:3 or custom templates).
    # Placeholders are skipped: their geometry is inherited from the template's own
    # layout and already lives in the template coordinate system. Writing a scaled
    # override onto a placeholder collapses inherited ext/off values and breaks the
    # layout (observed as zero-height title/body boxes and overlapping text).
    if template_path:
        sx = float(prs.slide_width) / float(Inches(13.333))
        sy = float(prs.slide_height) / float(Inches(7.5))
        if abs(sx - 1.0) > 0.005 or abs(sy - 1.0) > 0.005:
            for slide in prs.slides:
                for shape in slide.shapes:
                    if getattr(shape, "is_placeholder", False):
                        continue
                    try:
                        shape.left = int(shape.left * sx)
                        shape.width = int(shape.width * sx)
                        shape.top = int(shape.top * sy)
                        shape.height = int(shape.height * sy)
                        # 表格的列宽/行高独立于 graphicFrame 的 ext：只改 ext 会让
                        # 表框变窄而列仍按原宽排，非 16:9 下表格冲出右边界。
                        if getattr(shape, "has_table", False) and shape.has_table:
                            for col in shape.table.columns:
                                col.width = int(col.width * sx)
                            for row in shape.table.rows:
                                row.height = int(row.height * sy)
                    except Exception:
                        if log is not None:
                            log["warnings"].append({"issue": "shape_geometry_scale_skipped",
                                                    "detail": "shape %s" % getattr(shape, "name", "unknown")})
            if log is not None:
                log["template_geometry_scale"] = {"x": round(sx, 4), "y": round(sy, 4)}
    prs.save(out_path)
    return out_path


def build_fallback(spec, out_path, template_path=None, report=None):
    import pptx_minimal
    return pptx_minimal.build(spec, out_path, template_path=template_path,
                              template_report=report)


def _run_minimal_builder(log, spec, args, template, report):
    """Stdlib OOXML builder with template-preserving merge; honest fallback."""
    if template:
        meta = spec.setdefault("deck_meta", {})
        fonts = (report or {}).get("theme_fonts") or {}
        major = fonts.get("majorFont") or {}
        minor = fonts.get("minorFont") or {}
        if major.get("latin") or minor.get("latin"):
            meta.setdefault("font_latin", major.get("latin") or minor.get("latin"))
        if major.get("ea") or minor.get("ea") or major.get("latin") or minor.get("latin"):
            meta.setdefault("font_ea", major.get("ea") or minor.get("ea") or
                            major.get("latin") or minor.get("latin"))
        colors = (report or {}).get("theme_colors") or []
        if colors and colors[0]:
            meta.setdefault("title_color", str(colors[0]).replace("#", ""))
        try:
            built = build_fallback(spec, args.out, template, report)
            log["builder"] = "pptx_minimal(template-preserving-OOXML)"
            log["template_applied"] = bool(built.get("template_applied")) if isinstance(built, dict) else True
            log["inheritance"] = (built.get("inheritance") if isinstance(built, dict)
                                  else "template_master_theme_preserved; fallback_geometry")
            if isinstance(built, dict):
                log["template_merge"] = built.get("template_merge")
                for i, layout_row in enumerate((built.get("template_merge") or {}).get("layout_parts", [])):
                    if i < len(log.get("slides", [])):
                        log["slides"][i]["template_layout"] = layout_row.get("template_layout")
                        log["slides"][i]["template_layout_part"] = layout_row.get("template_layout_part")
                if not (built.get("template_merge") or {}).get("notes_embedded"):
                    log["warnings"].append({"issue": "notes_master_unavailable",
                                            "detail": "template has no notes master; notes remain in result.json but are not embedded in PPTX"})
            for e in log.get("slides", []):
                e["inheritance"] = log["inheritance"]
        except Exception as exc:
            log["warnings"].append({"issue": "template_merge_failed",
                                    "detail": "%s: %s" % (type(exc).__name__, str(exc)[:240]),
                                    "fallback": "standalone_minimal"})
            build_fallback(spec, args.out)
            log["builder"] = "pptx_minimal(standalone-fallback)"
            log["template_applied"] = False
            log["inheritance"] = "standalone_minimal_fallback"
    else:
        build_fallback(spec, args.out)
        log["builder"] = "pptx_minimal(standalone-fallback)"
        log["inheritance"] = "standalone_minimal_fallback"
    if template and not log["template_applied"]:
        log["warnings"].append({"issue": "template_not_applied",
                                "detail": "the output is editable but does not inherit the supplied template"})


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("deck")
    ap.add_argument("out")
    ap.add_argument("template", nargs="?", default=None)
    ap.add_argument("--log", default=None)
    ap.add_argument("--report", default=None, help="template_report.json（用于继承主题强调色）")
    args = ap.parse_args()

    with open(args.deck, "r", encoding="utf-8") as f:
        spec = json.load(f)
    spec["_plan_dir"] = os.path.dirname(os.path.abspath(args.deck))
    report = None
    if args.report and os.path.exists(args.report):
        try:
            with open(args.report, "r", encoding="utf-8") as f:
                report = json.load(f)
        except Exception:
            report = None
    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    log = {"builder": None, "template": args.template, "template_applied": False,
           "inheritance": "not_checked", "slides": [], "warnings": []}

    # pre-flight layout budget on body area
    for i, sl in enumerate(spec.get("slides", []), 1):
        layout = sl.get("layout", "bullets")
        box = (11.5, 5.1)
        if layout in ("title", "closing", "section"):
            b = {"font_pt": sl.get("title_size", 28), "action": "ok"}
        elif layout == "two-col":
            box = (5.7, 5.1)
            b = LB.budget_slide(sl, *box)
        elif layout == "figure":
            b = {"font_pt": sl.get("body_size", 18), "action": "ok"}
        elif layout == "bullets+figure":
            box = (7.4, 5.1)
            b = LB.budget_slide(sl, *box)
        else:
            b = LB.budget_slide(sl, *box)
        sl.setdefault("body_size", b["font_pt"])
        if b.get("action") == "shrunk":
            sl["body_size"] = b["font_pt"]
        if b.get("action") == "trim" and sl.get("bullets"):
            sl["body_size"] = max(b["font_pt"], LB.MIN_FLOOR)
            log["warnings"].append({"slide": i, "issue": "content_exceeds_page",
                                    "detail": "even %dpt overflows; trim content" % b["font_pt"]})
        # 内容稀薄时上调正文字号，避免整页 50% 以上留白（版面密度直接影响可读性与观感）
        if layout not in ("title", "closing", "section") and sl.get("bullets"):
            grown, ratio = LB.grow_to_fill(sl, box[0], box[1], sl["body_size"])
            if grown > sl["body_size"]:
                log["warnings"].append({"slide": i, "issue": "body_font_grown",
                                        "detail": "%dpt -> %dpt (fill %.2f)" %
                                                  (sl["body_size"], grown, ratio)})
                sl["body_size"] = grown
            sl["_anchor"] = "ctr" if ratio < 0.62 else "t"
            sl["_fill_ratio"] = ratio
        tb = LB.budget_title(sl, 11.33, sl.get("title_size", 28) +
                             (8 if layout in ("title", "closing") else 0))
        if not tb["fits"]:
            old_render = sl.get("title_size", 28) + (8 if layout in ("title", "closing") else 0)
            sl["title_size"] = 24
            tb2 = LB.budget_title(sl, 11.33, 24 + (8 if layout in ("title", "closing") else 0))
            log["warnings"].append({"slide": i, "issue": "title_too_long",
                                    "detail": "%d lines at %dpt; title reduced to %dpt" %
                                              (tb["lines"], old_render,
                                               24 + (8 if layout in ("title", "closing") else 0))})
            if not tb2["fits"]:
                log["warnings"].append({"slide": i, "issue": "title_still_long",
                                        "detail": "%d lines at %dpt; consider shortening the title" %
                                                  (tb2["lines"], 24 + (8 if layout in ("title", "closing") else 0))})
        nb = LB.check_notes(sl, " ".join(
            (x.get("text", "") if isinstance(x, dict) else str(x)) for x in sl.get("bullets", []) or []))
        log["slides"].append({"no": i, "layout": layout, "body_font_pt": sl.get("body_size"),
                              "title_font_pt": sl.get("title_size"), "notes": nb,
                              "fill_ratio": sl.get("_fill_ratio"),
                              "vertical_anchor": sl.get("_anchor"),
                              "budget": {k: b[k] for k in ("font_pt", "action") if k in b}})

    template = args.template if args.template and os.path.exists(args.template) else None
    if template is None and args.template:
        log["warnings"].append({"issue": "template_not_found", "detail": args.template})

    if HAVE_PPTX:
        log["builder"] = "python-pptx"
        try:
            build_with_pythonpptx(spec, args.out, template, log, report)
        except Exception as exc:
            # A failure mid-build must not discard the deliverable: fall back to
            # the stdlib template-preserving builder and record the real reason.
            log["warnings"].append({"issue": "python_pptx_build_failed",
                                    "detail": "%s: %s" % (type(exc).__name__, str(exc)[:240]),
                                    "fallback": "pptx_minimal"})
            _run_minimal_builder(log, spec, args, template, report)
        else:
            log["template_applied"] = bool(template) and not any(
                w.get("issue") == "template_unusable" for w in log["warnings"])
            log["inheritance"] = "template_placeholders_and_theme" if log["template_applied"] else "standalone"
    else:
        _run_minimal_builder(log, spec, args, template, report)

    log_path = args.log or (os.path.splitext(args.out)[0] + ".layout_log.json")
    with open(log_path, "w", encoding="utf-8") as f:
        json.dump(log, f, ensure_ascii=False, indent=1)
    print("pptx:", args.out)
    print("log :", log_path)
    print("builder:", log["builder"], "| warnings:", len(log["warnings"]))
    for w in log["warnings"]:
        print("  warn:", json.dumps(w, ensure_ascii=False))


if __name__ == "__main__":
    main()
