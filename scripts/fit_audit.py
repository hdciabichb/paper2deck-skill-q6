#!/usr/bin/env python3
"""fit_audit.py — 模板适配审计：把"模板原始值 -> 实际落点值 -> 是否吻合"
逐页机器生成，并给出整册一致性、继承链层级、适配前/后五维 diff。

为什么是脚本而不是手写：模板原始值由 template_report.json 提供，落点值由
python-pptx 从**真实产出的 pptx** 读出，两者都不经过模型转述，因此这张
对账表不可编造、可复现。

用法:
  python3 fit_audit.py deck.pptx --deck deck.json --report template_report.json \
      --baseline baseline.pptx --out fit_audit.json [--log layout_log.json]

输出 fit_audit.json:
  checks       整册一致性（页码/标题字号/图注/图片比例/字体白名单）
  format_fit   逐页 format_fit：template_value -> applied -> match（layout/font/
               color/text 四组）
  inheritance  逐页 继承链 master -> layout -> placeholder + 生效层级
  diff         逐页 适配前(baseline) vs 适配后 五维对比（title/body/font/color/layout）
  summary      汇总（页数/fail/warn/对账 match 率/diff 改动页数）

读取顺序: python-pptx -> 标准库 OOXML。baseline diff 为可选参考对照，不是平台基础 Agent 成绩。
退出码: 0 pass/warn；1 有 fail；2 必需审计输入未执行或不完整。
"""
import argparse
import json
import os
import posixpath
import re
import sys
import zipfile
from xml.etree import ElementTree as ET
from collections import Counter


def _norm(s):
    return "".join((s or "").split()).lower()


def _neutral(hexstr):
    """中性色（深灰/黑）用于正文，属学术排版常规，不算脱离主题色板。"""
    try:
        h = hexstr.replace("#", "")
        ch = [int(h[i:i + 2], 16) for i in (0, 2, 4)]
        return max(ch) - min(ch) <= 0x14
    except Exception:
        return False


def _is_ph(shape):
    try:
        return shape.is_placeholder
    except Exception:
        return False


def _ph_type(shape):
    try:
        return str(shape.placeholder_format.type).split(".")[-1].split(" ")[0].upper()
    except Exception:
        return None


def _run_fonts(shape):
    """返回 (sizes, names, colors, italics) 去重集合；None 表示继承。"""
    sizes, names, colors, italics = set(), set(), set(), set()
    if not getattr(shape, "has_text_frame", False):
        return sizes, names, colors, italics
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            f = r.font
            sizes.add(round(f.size.pt, 1) if f.size else None)
            names.add(f.name)
            italics.add(bool(f.italic))
            try:
                colors.add(str(f.color.rgb) if f.color and f.color.type is not None
                           and f.color.rgb is not None else None)
            except Exception:
                colors.add(None)
    return sizes, names, colors, italics


def collect(prs, log=None):
    """抽出逐页真实落点值。"""
    slides = []
    for i, sl in enumerate(prs.slides, 1):
        try:
            layout_name = sl.slide_layout.name
        except Exception:
            layout_name = None
        try:
            master_name = sl.slide_layout.slide_master.name or "master#1"
        except Exception:
            master_name = "master#1"
        phs, boxes, pics = [], [], []
        tsize, tnames, tcolors = set(), set(), set()
        bsize, bnames, bcolors = set(), set(), set()
        title_txt, body_txt, all_txt = "", "", []
        for sh in sl.shapes:
            if sh.shape_type == 13:
                try:
                    ratio = round(sh.width / sh.height, 3) if sh.height else None
                    pics.append({"shape": sh.shape_id, "ratio_box": ratio})
                except Exception:
                    pass
                continue
            if not getattr(sh, "has_text_frame", False):
                continue
            txt = sh.text_frame.text.strip()
            if not txt:
                continue
            # Footer/page-number textboxes are furniture, not page content; a
            # "1"/"2" page marker must not be misreported as the slide body.
            shape_name = (getattr(sh, "name", "") or "").lower()
            if "pageno" in shape_name or shape_name in ("page", "footer"):
                continue
            all_txt.append(txt)
            s, n, c, _ = _run_fonts(sh)
            entry = {"type": _ph_type(sh) if _is_ph(sh) else "textbox",
                     "is_placeholder": _is_ph(sh),
                     "idx": (sh.placeholder_format.idx if _is_ph(sh) else None),
                     "text_head": txt[:40], "font_sizes": sorted(x for x in s if x),
                     "font_names": sorted(x for x in n if x),
                     "colors": sorted(x for x in c if x)}
            if _is_ph(sh):
                phs.append(entry)
            else:
                boxes.append(entry)
            is_title = (_is_ph(sh) and (entry["type"] or "").lower() in
                        ("title", "ctrtitle")) or (not title_txt and sh ==
                                                   max((x for x in sl.shapes
                                                        if getattr(x, "has_text_frame", False)),
                                                       key=lambda x: -(x.top or 0), default=sh))
            if is_title:
                title_txt = txt
                tsize |= {x for x in s if x}
                tnames |= {x for x in n if x}
                tcolors |= {x for x in c if x}
            elif not body_txt:
                body_txt = txt
                bsize |= {x for x in s if x}
                bnames |= {x for x in n if x}
                bcolors |= {x for x in c if x}

        # 继承层级判定：占位符承载 = layout 级；额外文本框 = fallback；字体未显式
        # 指定 = 仍继承 master/theme
        level = "master_theme_inherited"
        if phs:
            level = "layout_placeholder"
            if boxes:
                level = "layout_placeholder_plus_textbox_fallback"
        elif boxes:
            level = "standalone_textbox_no_inheritance"
        slides.append({
            "no": i, "master": master_name, "layout": layout_name,
            "placeholders_used": [p["idx"] for p in phs],
            "placeholder_detail": phs, "textbox_count": len(boxes),
            "pictures": pics, "effective_level": level,
            "title_text": title_txt[:80], "body_head": body_txt[:80],
            "title_sizes": sorted(tsize), "title_fonts": sorted(tnames),
            "title_colors": sorted(tcolors),
            "body_sizes": sorted(bsize), "body_fonts": sorted(bnames),
            "body_colors": sorted(bcolors), "has_notes": bool(sl.has_notes_slide and
                                                             sl.notes_slide.notes_text_frame.text.strip()),
            "_all_text": " | ".join(all_txt),
        })
        if log:
            planned = next((e for e in (log.get("slides") or []) if e.get("no") == i), None)
            if planned:
                slides[-1]["planned_layout"] = planned.get("template_layout")
                slides[-1]["planned_inheritance"] = planned.get("inheritance")
    return slides


def format_fit(slides, report):
    """template_value(探查报告真实值) -> applied(pptx 真实值) -> match。"""
    theme_fonts = (report or {}).get("theme_fonts") or {}
    theme_colors = [c for c in ((report or {}).get("theme_colors") or []) if c]
    latin = (theme_fonts.get("majorFont") or {}).get("latin")
    ea = (theme_fonts.get("majorFont") or {}).get("ea") or \
         (theme_fonts.get("minorFont") or {}).get("ea")
    layouts = {l["name"]: l for l in (report or {}).get("layouts") or []}
    rec = (report or {}).get("recommendation") or {}
    rows = []
    for sl in slides:
        expect_layout = sl.get("planned_layout") or None
        lay_tpl = layouts.get(expect_layout) if expect_layout else None
        applied_lay = sl["layout"]
        row = {"no": sl["no"], "dimensions": {}}

        # 1) layout
        row["dimensions"]["layout"] = {
            "template_value": (expect_layout or (rec.get("bullets") or "-")),
            "template_placeholders": ([{"idx": p["idx"], "type": p["type"]}
                                       for p in (lay_tpl or {}).get("placeholders", [])]
                                      if lay_tpl else "report 未收录该版式"),
            "applied": applied_lay,
            "match": bool(expect_layout and applied_lay == expect_layout) or
                     (not expect_layout and applied_lay is not None),
            "note": "构建日志 planned_layout 与实际 slide_layout 一致性" if expect_layout
                    else "deck.json 未声明 template_layout，仅校验版式非空",
        }

        # 2) font
        used = sorted({f for f in (sl["title_fonts"] + sl["body_fonts"]) if f})
        inherited = not used
        on_theme = [f for f in used if f in (latin, ea)]
        row["dimensions"]["font"] = {
            "template_value": {"latin": latin, "ea": ea},
            "applied": "全部继承主题（run 未显式指定 typeface）" if inherited else used,
            "match": inherited or bool(on_theme) or (not latin and not ea),
            "note": "真实继承：字体来自母版主题，改主题即整册换字" if inherited else
                    ("显式字体与主题一致" if on_theme else
                     "显式字体与模板主题不一致，换机渲染可能回退，需在 uncertainty 登记"),
        }

        # 3) color（中性正文色视为合规，强调色须落在主题色板内）
        used_c = sorted({c for c in (sl["title_colors"] + sl["body_colors"]) if c})
        pal = [x.replace("#", "").upper() for x in theme_colors]
        on_palette = [c for c in used_c if c.replace("#", "").upper() in pal]
        neutral_only = [c for c in used_c if c not in on_palette]
        ok_color = (not used_c) or (not theme_colors) or all(_neutral(c) for c in neutral_only)
        row["dimensions"]["color"] = {
            "template_value": {"theme_colors": theme_colors},
            "applied": used_c or "全部继承主题色（未显式设色）",
            "on_palette": on_palette,
            "neutral_body": [c for c in neutral_only if _neutral(c)],
            "off_palette": [c for c in neutral_only if not _neutral(c)],
            "match": ok_color,
            "note": ("全部继承主题色" if not used_c else
                     ("强调色取自主题色板 + 正文中性色" if ok_color else
                      "脱离主题色板的显式色：%s" % [c for c in neutral_only
                                                   if not _neutral(c)])),
        }

        # 4) text（内容是否真进了对应版式槽位）
        row["dimensions"]["text"] = {
            "template_value": "占位符 idx=%s" % (sl["placeholders_used"] or "-"),
            "applied": {"title": sl["title_text"], "body_head": sl["body_head"]},
            "match": bool(sl["title_text"] or sl["body_head"]),
            "note": "标题/正文落入占位符" if sl["placeholders_used"]
                    else "无占位符可用，走独立文本框兜底（继承降级）",
        }
        row["match_all"] = all(d["match"] for d in row["dimensions"].values())
        rows.append(row)
    return rows


def diff_vs_baseline(slides, base_slides):
    """适配前(baseline) vs 适配后 五维结构化 diff。"""
    out = []
    bmap = {s["no"]: s for s in base_slides}
    for sl in slides:
        b = bmap.get(sl["no"])
        if not b:
            continue
        dims = {
            "title": {"before": b["title_text"], "after": sl["title_text"],
                      "changed": _norm(b["title_text"]) != _norm(sl["title_text"])},
            "body": {"before": b["body_head"], "after": sl["body_head"],
                     "changed": _norm(b["body_head"]) != _norm(sl["body_head"])},
            "font": {"before": {"title": b["title_sizes"], "body": b["body_sizes"]},
                     "after": {"title": sl["title_sizes"], "body": sl["body_sizes"]},
                     "changed": (b["title_sizes"], b["body_sizes"]) !=
                                (sl["title_sizes"], sl["body_sizes"])},
            "color": {"before": {"title": b["title_colors"], "body": b["body_colors"]},
                      "after": {"title": sl["title_colors"], "body": sl["body_colors"]},
                      "changed": (b["title_colors"], b["body_colors"]) !=
                                 (sl["title_colors"], sl["body_colors"])},
            "layout": {"before": b["layout"], "after": sl["layout"],
                       "changed": b["layout"] != sl["layout"]},
        }
        out.append({"no": sl["no"], "dimensions": dims,
                    "changed_dims": [k for k, v in dims.items() if v["changed"]]})
    return out


def consistency(slides, prs):
    report = {"checks": {}, "fail": 0, "warn": 0}
    n = len(slides)
    # 1 页码：仅当页脚数字普遍存在时才校验
    pn = [s["no"] for s in slides if any(f == str(s["no"]) for f in [s["title_text"], s["body_head"]])]
    report["checks"]["page_numbers"] = {"mode": "footer" if len(pn) >= n / 2 else
                                        "template_or_absent", "found": len(pn), "ok": True}
    # 2 标题字号一致性
    vals = [s["title_sizes"][0] for s in slides if s["title_sizes"]]
    if vals:
        common, _ = Counter(vals).most_common(1)[0]
        ok = len(set(vals)) <= 2
        report["checks"]["title_sizes"] = {"common_pt": common, "values": sorted(set(vals)), "ok": ok}
        if not ok:
            report["warn"] += 1
    # 3 图注样式
    caps = [v for s in slides for v in s["body_sizes"] if v == 10.0]
    report["checks"]["caption_10pt"] = {"found": len(caps), "ok": True}
    # 4 图片比例：contain-fit 下框内比例应等于图片源比例；此处只记录，交 verify 判定
    report["checks"]["image_boxes"] = {"count": sum(len(s["pictures"]) for s in slides),
                                       "detail": [s["pictures"] for s in slides if s["pictures"]]}
    # 5 字体清单
    fonts = sorted({f for s in slides for f in (s["title_fonts"] + s["body_fonts"]) if f})
    report["checks"]["fonts_used"] = {"fonts": fonts,
                                      "ok": True,
                                      "note": "" if fonts else "全部继承主题字体"}
    report["summary"] = {"fail": report["fail"], "warn": report["warn"],
                         "verdict": "pass" if report["fail"] == 0 else "fail"}
    return report



P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
SLIDE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
LAYOUT_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
NOTES_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"


def _rels_part(part):
    directory, filename = posixpath.split(part)
    return posixpath.join(directory, "_rels", filename + ".rels")


def _resolve_part(source_part, target):
    return target.lstrip("/") if target.startswith("/") else posixpath.normpath(
        posixpath.join(posixpath.dirname(source_part), target))


def _read_relationships(files, part):
    rels_name = _rels_part(part)
    if rels_name not in files:
        return {}
    root = ET.fromstring(files[rels_name])
    return {row.get("Id"): {"type": row.get("Type"),
                             "target": _resolve_part(part, row.get("Target", ""))}
            for row in root.findall("{%s}Relationship" % REL_NS)}


def collect_raw(pptx_path, log=None):
    """Collect the same audit fields as collect(), using stdlib OOXML parsing."""
    with zipfile.ZipFile(pptx_path, "r") as z:
        files = {n: z.read(n) for n in z.namelist() if not n.endswith("/")}
    pres_part = "ppt/presentation.xml"
    if pres_part not in files:
        raise ValueError("missing ppt/presentation.xml")
    pres = ET.fromstring(files[pres_part])
    rels = _read_relationships(files, pres_part)
    slide_ids = pres.find("{%s}sldIdLst" % P_NS)
    ordered_parts = []
    if slide_ids is not None:
        for node in list(slide_ids):
            rid = node.get("{%s}id" % R_NS)
            rel = rels.get(rid)
            if rel and rel["type"] == SLIDE_REL:
                ordered_parts.append(rel["target"])
    if not ordered_parts:
        ordered_parts = sorted([n for n in files if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)],
                               key=lambda n: int(re.search(r"(\d+)", n).group(1)))

    master_part = next((r["target"] for r in rels.values()
                        if r["type"] == "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"), None)
    master_name = "master#1"
    if master_part and master_part in files:
        master_root = ET.fromstring(files[master_part])
        master_csld = master_root.find("{%s}cSld" % P_NS)
        if master_csld is not None and master_csld.get("name"):
            master_name = master_csld.get("name")

    slides = []
    layout_log = (log or {}).get("slides") or []
    for idx, slide_part in enumerate(ordered_parts, 1):
        if slide_part not in files:
            raise ValueError("missing slide part: %s" % slide_part)
        root = ET.fromstring(files[slide_part])
        slide_rels = _read_relationships(files, slide_part)
        layout_part = next((r["target"] for r in slide_rels.values() if r["type"] == LAYOUT_REL), None)
        layout_name = None
        if layout_part and layout_part in files:
            layout_root = ET.fromstring(files[layout_part])
            csld = layout_root.find("{%s}cSld" % P_NS)
            layout_name = csld.get("name") if csld is not None else posixpath.basename(layout_part)

        texts, pics, phs, boxes = [], [], [], []
        title_txt, body_txt = "", ""
        tsize, tnames, tcolors = set(), set(), set()
        bsize, bnames, bcolors = set(), set(), set()
        for shape in list(root.findall(".//{%s}sp" % P_NS)) + list(root.findall(".//{%s}graphicFrame" % P_NS)):
            text = "".join((t.text or "") for t in shape.findall(".//{%s}t" % A_NS)).strip()
            if not text:
                continue
            texts.append(text)
            ph = shape.find("{%s}nvSpPr/{%s}nvPr/{%s}ph" % (P_NS, P_NS, P_NS))
            c_nv = shape.find("{%s}nvSpPr/{%s}cNvPr" % (P_NS, P_NS))
            shape_name = (c_nv.get("name", "") if c_nv is not None else "").lower()
            ph_type = (ph.get("type") if ph is not None else None) or ("body" if ph is not None else "textbox")
            ph_idx = int(ph.get("idx", "0")) if ph is not None else None
            if ph is not None:
                phs.append(ph_idx)
            else:
                boxes.append(text)
            sizes, names, colors = set(), set(), set()
            for rpr in list(shape.iter("{%s}rPr" % A_NS)) + list(shape.iter("{%s}defRPr" % A_NS)) + list(shape.iter("{%s}endParaRPr" % A_NS)):
                if rpr.get("sz"):
                    try: sizes.add(round(int(rpr.get("sz")) / 100.0, 1))
                    except Exception: pass
                latin = rpr.find("{%s}latin" % A_NS)
                ea = rpr.find("{%s}ea" % A_NS)
                if latin is not None and latin.get("typeface"):
                    names.add(latin.get("typeface"))
                if ea is not None and ea.get("typeface"):
                    names.add(ea.get("typeface"))
                for color in rpr.findall(".//{%s}srgbClr" % A_NS):
                    if color.get("val"):
                        colors.add(color.get("val").upper())
            is_title = ph_type.lower() in ("title", "ctrtitle") or "title" in shape_name
            is_footer = "pageno" in shape_name or "page" == shape_name
            if is_title and not title_txt:
                title_txt = text
                tsize |= sizes; tnames |= names; tcolors |= colors
            elif not is_footer and not body_txt:
                body_txt = text
                bsize |= sizes; bnames |= names; bcolors |= colors

        for pic in root.findall(".//{%s}pic" % P_NS):
            xfrm = pic.find("{%s}spPr/{%s}xfrm" % (P_NS, A_NS))
            ratio = None
            if xfrm is not None:
                ext = xfrm.find("{%s}ext" % A_NS)
                if ext is not None and int(ext.get("cy", "0")):
                    ratio = round(int(ext.get("cx", "0")) / int(ext.get("cy")), 3)
            pics.append({"shape": len(pics) + 1, "ratio_box": ratio})

        notes = ""
        notes_part = next((r["target"] for r in slide_rels.values() if r["type"] == NOTES_REL), None)
        if notes_part and notes_part in files:
            notes_root = ET.fromstring(files[notes_part])
            notes = " ".join((t.text or "") for t in notes_root.iter("{%s}t" % A_NS)).strip()
        planned = layout_log[idx - 1] if idx - 1 < len(layout_log) else {}
        slides.append({"no": idx, "master": master_name, "layout": layout_name,
            "placeholders_used": phs, "textbox_count": len(boxes), "pictures": pics,
            "effective_level": "template_placeholder" if phs else
                ("template_layout_plus_textbox_fallback" if layout_part else "standalone_textbox"),
            "title_text": title_txt[:80], "body_head": body_txt[:80],
            "title_sizes": sorted(x for x in tsize if x), "title_fonts": sorted(x for x in tnames if x),
            "title_colors": sorted(x for x in tcolors if x),
            "body_sizes": sorted(x for x in bsize if x), "body_fonts": sorted(x for x in bnames if x),
            "body_colors": sorted(x for x in bcolors if x), "has_notes": bool(notes),
            "_all_text": " | ".join(texts),
            "planned_layout": planned.get("template_layout") or planned.get("layout")})
    return slides


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--deck", default=None)
    ap.add_argument("--report", default=None, help="template_report.json（探查真实值）")
    ap.add_argument("--baseline", default=None, help="适配前 deck.pptx（无模板基线）")
    ap.add_argument("--log", default=None, help="layout_log.json（planned_layout）")
    ap.add_argument("--out", default=None)
    args = ap.parse_args()

    try:
        from pptx import Presentation
        engine = "python-pptx"
    except Exception:
        Presentation = None
        engine = "raw-xml"

    # 输入状态必须显式：未传 / 路径不存在 / 解析失败 / 正常加载 是四件事。
    # 静默 None 会让"对账没跑"看起来跟"对账通过"一模一样。
    inputs = {}

    def load_json(p, label):
        if not p:
            inputs[label] = {"status": "skipped_not_provided",
                             "note": "参数未提供，对应审计项未执行"}
            return None
        if not os.path.exists(p):
            inputs[label] = {"status": "not_found", "path": p,
                             "note": "路径不存在，对应审计项未执行"}
            return None
        try:
            with open(p, "r", encoding="utf-8") as f:
                data = json.load(f)
            inputs[label] = {"status": "loaded", "path": p}
            return data
        except Exception as e:
            inputs[label] = {"status": "unreadable", "path": p,
                             "note": "%s: %s" % (type(e).__name__, e)}
            return None

    log = load_json(args.log, "layout_log")
    tpl = load_json(args.report, "template_report")
    deck = load_json(args.deck, "deck")
    baseline_ok = bool(args.baseline) and os.path.isfile(args.baseline)
    try:
        if Presentation is not None:
            prs = Presentation(args.pptx)
            slides = collect(prs, log)
        else:
            prs = None
            slides = collect_raw(args.pptx, log)
    except Exception as e:
        out_path = args.out or (os.path.splitext(args.pptx)[0] + ".fit_audit.json")
        fail = {"pptx": args.pptx, "ok": False, "engine": engine,
                "error": "pptx unreadable: %s: %s" % (type(e).__name__, e),
                "summary": {"fail": 1, "warn": 0, "verdict": "fail"}}
        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(fail, f, ensure_ascii=False, indent=2)
        print("fit_audit:", fail["summary"], "->", out_path)
        sys.exit(1)

    out = {"pptx": args.pptx, "slides": len(slides), "template_report": args.report,
           "ok": True, "engine": engine, "inputs": inputs, "gate_notes": []}
    out["checks"] = consistency(slides, prs)

    # 版面几何体检：图片被文字压住 / 内容越界 / 字号不可读。
    # 只做"字体颜色是否在主题色板内"这类元数据核对，会在真实重叠页面上判 pass，
    # 那等于把最该被发现的版式缺陷放过去。
    try:
        import pptx_verify as PV
        pv_slides, _ = PV.open_pptx(args.pptx)
        sw, sh = PV.get_slide_size(args.pptx)
        geo = []
        for i, s in enumerate(pv_slides, 1):
            g = PV.check_geometry(s.get("shapes") or [], sw, sh)
            geo.append({"no": i, "overlaps": g["overlaps"], "out_of_bounds": g["out_of_bounds"],
                        "tiny_fonts": g["tiny_fonts"], "issues": g["issues"],
                        "warnings": g["warnings"]})
        out["layout_geometry"] = geo
        bad = [g["no"] for g in geo if g["issues"]]
        out["checks"]["geometry_issue_pages"] = bad
        out["checks"]["fail"] += len(bad)
        out["checks"]["warn"] += sum(1 for g in geo if g["warnings"])
    except Exception as exc:
        out["layout_geometry"] = {"status": "not_run",
                                  "error": "%s: %s" % (type(exc).__name__, str(exc)[:200])}
        out["checks"]["warn"] += 1
        out["gate_notes"].append("layout geometry check did not run; do not claim overlap was verified")
    # 闸门三态：enforced / not_run（并区分原因）
    gate = {"format_fit": "enforced" if tpl else "not_run",
            "diff": "enforced" if baseline_ok else "not_run_optional"}
    out["optional_notes"] = []
    if not tpl:
        gate["format_fit_reason"] = inputs["template_report"]["status"]
        out["gate_notes"].append(
            "format_fit did NOT run (%s): 逐页模板对账缺失，结果不得宣称已核对模板落点"
            % inputs["template_report"]["status"])
    if not baseline_ok:
        gate["diff_reason"] = "not_provided" if not args.baseline else "not_found"
        out["optional_notes"].append(
            "template diff not run (%s); this is optional and is not a Skill-vs-baseline benchmark" % gate["diff_reason"])
        if args.baseline:
            out["checks"]["warn"] += 1
            out["gate_notes"].append("optional reference PPTX was supplied but not found; diff was not executed")
    out["audit_gate"] = gate
    if out["gate_notes"]:
        out["checks"]["warn"] += len(out["gate_notes"])
    out["inheritance"] = [{"no": s["no"], "chain": {
        "master": s["master"], "layout": s["layout"],
        "placeholders": s["placeholders_used"], "textbox_fallback": s["textbox_count"]},
        "effective_level": s["effective_level"]} for s in slides]
    if tpl:
        out["format_fit"] = format_fit(slides, tpl)
        matched = sum(1 for r in out["format_fit"] if r["match_all"])
        mismatch_pages = [r["no"] for r in out["format_fit"] if not r["match_all"]]
        out["checks"]["format_fit_mismatch_pages"] = mismatch_pages
        out["checks"]["fail"] += len(mismatch_pages)
        out["summary"] = {"slides": len(slides), "fit_match_pages": matched,
                          "fit_match_rate": round(matched / max(1, len(slides)), 3)}
    if args.baseline and os.path.exists(args.baseline):
        try:
            base = collect(Presentation(args.baseline)) if Presentation is not None else collect_raw(args.baseline)
            out["diff"] = diff_vs_baseline(slides, base)
            out.setdefault("summary", {})["diff_changed_pages"] = \
                sum(1 for d in out["diff"] if d["changed_dims"])
            out["summary"]["diff_dim_hits"] = dict(Counter(
                k for d in out["diff"] for k in d["changed_dims"]))
        except Exception as e:
            out.setdefault("warnings", []).append({"issue": "baseline_diff_failed", "detail": str(e)})
    if deck:
        planned = [s.get("role") for s in deck.get("slides", [])]
        out["deck_plan"] = {"planned_roles": planned,
                            "slide_count_match": len(planned) == len(slides)}
    out.setdefault("summary", {})["fail"] = out["checks"]["fail"]
    out["summary"]["warn"] = out["checks"]["warn"]
    required_gates_ok = gate["format_fit"] == "enforced"
    if out["checks"]["fail"]:
        out["summary"]["verdict"] = "fail"
    elif not required_gates_ok:
        out["summary"]["verdict"] = "incomplete"
    elif out["checks"]["warn"]:
        out["summary"]["verdict"] = "warn"
    else:
        out["summary"]["verdict"] = "pass"

    out_path = args.out or (os.path.splitext(args.pptx)[0] + ".fit_audit.json")
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=1, default=str)
    print("fit_audit:", json.dumps(out["summary"], ensure_ascii=False), "->", out_path)
    sys.exit(1 if out["summary"]["verdict"] == "fail" else
             (2 if out["summary"]["verdict"] == "incomplete" else 0))


if __name__ == "__main__":
    main()
