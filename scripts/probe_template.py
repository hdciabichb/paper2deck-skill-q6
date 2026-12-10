#!/usr/bin/env python3
"""probe_template.py — dump a template .pptx's real structure so the agent can
fill the right slots instead of blind-copying into the default layout.

Output template_report.json:
  slide_size, masters(count), layouts[{name, placeholders[{idx,type,name,geom}]}],
  theme_fonts(major/minor latin+ea), theme_colors(accent list), notes_master(bool),
  recommendation: which layout to use for each deck.json layout.

Usage: python3 probe_template.py template.pptx --out template_report.json
"""
import argparse
import json
import posixpath
import re
import sys
import zipfile
from xml.etree import ElementTree as ET


P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
SLIDE_MASTER_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
SLIDE_LAYOUT_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
THEME_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
EMU_PER_INCH = 914400


def _rel_part(part):
    directory, filename = posixpath.split(part)
    return posixpath.join(directory, "_rels", filename + ".rels")


def _resolve(source, target):
    return target.lstrip("/") if target.startswith("/") else posixpath.normpath(
        posixpath.join(posixpath.dirname(source), target))


def _find_rel(files, source, rel_type):
    rels = _rel_part(source)
    if rels not in files:
        return None
    root = ET.fromstring(files[rels])
    for row in root.findall("{%s}Relationship" % REL_NS):
        if row.get("Type") == rel_type:
            return _resolve(source, row.get("Target", ""))
    return None


def _theme_values(theme_xml):
    root = ET.fromstring(theme_xml)
    fonts = {}
    for tag in ("majorFont", "minorFont"):
        node = root.find(".//{%s}%s" % (A_NS, tag))
        if node is not None:
            latin = node.find("{%s}latin" % A_NS)
            ea = node.find("{%s}ea" % A_NS)
            fonts[tag] = {"latin": latin.get("typeface") if latin is not None else None,
                          "ea": ea.get("typeface") if ea is not None else None}
    colors = []
    for i in range(1, 7):
        node = root.find(".//{%s}accent%d" % (A_NS, i))
        if node is not None:
            color = node.find("{%s}srgbClr" % A_NS)
            if color is None:
                color = node.find("{%s}sysClr" % A_NS)
            colors.append(color.get("lastClr") or color.get("val") if color is not None else None)
    return fonts, colors


def probe_raw_xml(template_path):
    """Read PPTX structure using only zipfile + ElementTree."""
    with zipfile.ZipFile(template_path, "r") as z:
        files = {n: z.read(n) for n in z.namelist() if not n.endswith("/")}
    pres_part = "ppt/presentation.xml"
    if pres_part not in files:
        raise ValueError("missing ppt/presentation.xml")
    pres = ET.fromstring(files[pres_part])
    size = pres.find("{%s}sldSz" % P_NS)
    slide_size = {"w_in": round(int(size.get("cx")) / EMU_PER_INCH, 3),
                  "h_in": round(int(size.get("cy")) / EMU_PER_INCH, 3)} if size is not None else None
    master_part = _find_rel(files, pres_part, SLIDE_MASTER_REL)
    if not master_part or master_part not in files:
        raise ValueError("missing readable slide master")
    master_rels = _rel_part(master_part)
    if master_rels not in files:
        raise ValueError("missing slide master relationships")
    relroot = ET.fromstring(files[master_rels])
    layouts = []
    theme_part = None
    for rel in relroot.findall("{%s}Relationship" % REL_NS):
        if rel.get("Type") == SLIDE_LAYOUT_REL:
            layout_part = _resolve(master_part, rel.get("Target", ""))
            if layout_part not in files:
                continue
            root = ET.fromstring(files[layout_part])
            csld = root.find("{%s}cSld" % P_NS)
            name = csld.get("name") if csld is not None else posixpath.basename(layout_part)
            entry = {"name": name or posixpath.basename(layout_part), "part": layout_part,
                     "placeholders": []}
            for shape in root.findall(".//{%s}sp" % P_NS):
                ph = shape.find("{%s}nvSpPr/{%s}nvPr/{%s}ph" % (P_NS, P_NS, P_NS))
                if ph is None:
                    continue
                xfrm = shape.find("{%s}spPr/{%s}xfrm" % (P_NS, A_NS))
                geom = None
                if xfrm is not None:
                    off = xfrm.find("{%s}off" % A_NS)
                    ext = xfrm.find("{%s}ext" % A_NS)
                    if off is not None and ext is not None:
                        geom = {"x": round(int(off.get("x", 0)) / EMU_PER_INCH, 2),
                                "y": round(int(off.get("y", 0)) / EMU_PER_INCH, 2),
                                "w": round(int(ext.get("cx", 0)) / EMU_PER_INCH, 2),
                                "h": round(int(ext.get("cy", 0)) / EMU_PER_INCH, 2)}
                c_nv = shape.find("{%s}nvSpPr/{%s}cNvPr" % (P_NS, P_NS))
                entry["placeholders"].append({"idx": int(ph.get("idx", "0")),
                    "type": ph.get("type") or "body", "name": c_nv.get("name") if c_nv is not None else None,
                    "geom": geom})
            layouts.append(entry)
        elif rel.get("Type") == THEME_REL:
            theme_part = _resolve(master_part, rel.get("Target", ""))
    if not theme_part:
        theme_part = next((n for n in sorted(files) if n.startswith("ppt/theme/") and n.endswith(".xml")), None)
    if theme_part and theme_part in files:
        fonts, colors = _theme_values(files[theme_part])
    else:
        fonts, colors = {}, []
    def pick(keys):
        names = [l["name"].lower() for l in layouts]
        for key in keys:
            kl = key.lower()
            for i, n in enumerate(names):
                if n == kl:
                    return layouts[i]["name"]
            for i, n in enumerate(names):
                if n.startswith(kl):
                    return layouts[i]["name"]
        for key in keys:
            kl = key.lower()
            for i, n in enumerate(names):
                if kl in n:
                    return layouts[i]["name"]
        return None
    return {"template": template_path, "ok": True, "engine": "raw-xml",
            "slide_size": slide_size, "masters": 1, "layouts": layouts,
            "theme_fonts": fonts, "theme_colors": colors,
            "recommendation": {"title": pick(["title slide", "标题幻灯片", "cover", "封面"]),
                "section": pick(["section header", "节标题", "section", "节"]),
                "bullets": pick(["title and content", "标题和内容", "title only", "仅标题"]),
                "bullets+figure": pick(["two content", "两栏", "title and content"]),
                "two-col": pick(["two content", "两栏", "comparison"]),
                "table": pick(["title only", "仅标题"]),
                "figure": pick(["picture", "图片", "title only"]),
                "blank": pick(["blank", "空白"])}, "warnings": []}



def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("template")
    ap.add_argument("--out", default=None)
    ap.add_argument("--raw-xml", action="store_true", help="force stdlib OOXML probe")
    args = ap.parse_args()

    if args.raw_xml:
        try:
            report = probe_raw_xml(args.template)
            out = args.out or "template_report.json"
            with open(out, "w", encoding="utf-8") as f:
                json.dump(report, f, ensure_ascii=False, indent=1)
            print(json.dumps({"ok": True, "engine": "raw-xml", "layouts": len(report["layouts"]), "out": out}, ensure_ascii=False))
            return
        except Exception as e:
            fail = {"template": args.template, "ok": False, "engine": "raw-xml",
                    "error": "%s: %s" % (type(e).__name__, e), "fallback": "academic_default_layouts"}
            out = args.out or "template_report.json"
            with open(out, "w", encoding="utf-8") as f:
                json.dump(fail, f, ensure_ascii=False, indent=1)
            print(json.dumps(fail, ensure_ascii=False))
            sys.exit(5)

    try:
        from pptx import Presentation
        from pptx.util import Emu
        from pptx.oxml.ns import qn
    except Exception:
        try:
            report = probe_raw_xml(args.template)
            out = args.out or "template_report.json"
            with open(out, "w", encoding="utf-8") as f:
                json.dump(report, f, ensure_ascii=False, indent=1)
            print(json.dumps({"ok": True, "engine": "raw-xml", "layouts": len(report["layouts"]), "out": out}, ensure_ascii=False))
            return
        except Exception as e:
            fail = {"template": args.template, "ok": False, "engine": "raw-xml",
                    "error": "%s: %s" % (type(e).__name__, e), "fallback": "academic_default_layouts"}
            out = args.out or "template_report.json"
            with open(out, "w", encoding="utf-8") as f:
                json.dump(fail, f, ensure_ascii=False, indent=1)
            print(json.dumps(fail, ensure_ascii=False))
            sys.exit(5)

    try:
        prs = Presentation(args.template)
    except Exception as e:
        # If python-pptx cannot parse a package that is still valid OOXML, try
        # the stdlib reader before declaring the template unusable.
        try:
            report = probe_raw_xml(args.template)
            report.setdefault("warnings", []).append("python_pptx_parse_failed_raw_xml_used")
            out = args.out or "template_report.json"
            with open(out, "w", encoding="utf-8") as f:
                json.dump(report, f, ensure_ascii=False, indent=1)
            print(json.dumps({"ok": True, "engine": "raw-xml", "fallback_from": str(e)[:160],
                              "layouts": len(report["layouts"]), "out": out}, ensure_ascii=False))
            return
        except Exception as raw_exc:
            fail = {"template": args.template, "ok": False,
                    "error": "%s: %s" % (type(raw_exc).__name__, raw_exc),
                    "python_pptx_error": "%s: %s" % (type(e).__name__, e),
                    "fallback": "academic_default_layouts",
                    "warnings": ["template_unusable"]}
            out = args.out or "template_report.json"
            with open(out, "w", encoding="utf-8") as f:
                json.dump(fail, f, ensure_ascii=False, indent=1)
            print(json.dumps({"ok": False, "error": fail["error"],
                              "fallback": fail["fallback"], "out": out}, ensure_ascii=False))
            sys.exit(5)
    report = {"template": args.template, "ok": True,
              "slide_size": {"w_in": round(Emu(prs.slide_width).inches, 3),
                             "h_in": round(Emu(prs.slide_height).inches, 3)},
              "masters": len(prs.slide_masters), "layouts": []}

    for lay in prs.slide_layouts:
        entry = {"name": lay.name, "part": str(lay.part.partname), "placeholders": []}
        for ph in lay.placeholders:
            el = ph._element
            pe = el.find(qn("p:nvSpPr") + "/" + qn("p:nvPr") + "/" + qn("p:ph"))
            ptype = (pe.get("type") if pe is not None else None) or "body"
            geom = None
            try:
                geom = {"x": round(Emu(ph.left).inches, 2), "y": round(Emu(ph.top).inches, 2),
                        "w": round(Emu(ph.width).inches, 2), "h": round(Emu(ph.height).inches, 2)}
            except Exception:
                pass
            entry["placeholders"].append({"idx": ph.placeholder_format.idx, "type": ptype,
                                          "name": ph.name, "geom": geom})
        report["layouts"].append(entry)

    # theme fonts/colors from master's theme part
    try:
        theme = prs.slide_masters[0].element.getroottree()
        import zipfile
        z = zipfile.ZipFile(args.template)
        theme_xml = None
        for n in z.namelist():
            if "theme" in n and n.endswith(".xml"):
                theme_xml = z.read(n).decode("utf-8", errors="replace")
                break
        if theme_xml:
            from xml.etree import ElementTree as ET
            root = ET.fromstring(theme_xml)
            ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
            fonts = {}
            for tag in ("majorFont", "minorFont"):
                el = root.find(".//a:%s" % tag, ns)
                if el is not None:
                    lat = el.find("a:latin", ns)
                    ea = el.find("a:ea", ns)
                    fonts[tag] = {"latin": lat.get("typeface") if lat is not None else None,
                                  "ea": ea.get("typeface") if ea is not None else None}
            report["theme_fonts"] = fonts
            colors = []
            for i in range(1, 7):
                el = root.find(".//a:accent%d" % i, ns)
                if el is not None:
                    srgb = el.find("a:srgbClr", ns)
                    colors.append(srgb.get("val") if srgb is not None else None)
            report["theme_colors"] = colors
    except Exception as e:
        report["theme_note"] = "theme parse failed: %s" % e

    # recommendation: map deck layouts to this template's layouts (exact -> startswith -> substring)
    def pick(keys):
        lowered = [(l["name"].lower(), l) for l in report["layouts"]]
        for key in keys:
            kl = key.lower()
            for name, entry in lowered:
                if name == kl:
                    return entry["name"]
            for name, entry in lowered:
                if name.startswith(kl):
                    return entry["name"]
        for key in keys:
            kl = key.lower()
            for name, entry in lowered:
                if kl in name:
                    return entry["name"]
        return None

    report["recommendation"] = {
        "title": pick(["title slide", "标题幻灯片", "cover", "封面"]),
        "section": pick(["section header", "节标题", "section", "节"]),
        "bullets": pick(["title and content", "标题和内容", "title only", "仅标题"]),
        "bullets+figure": pick(["two content", "两栏", "title and content"]),
        "two-col": pick(["two content", "两栏", "comparison"]),
        "table": pick(["title only", "仅标题"]),
        "figure": pick(["picture", "图片", "title only"]),
        "blank": pick(["blank", "空白"]),
    }
    report["warnings"] = []
    if not report["layouts"]:
        report["warnings"].append("no layouts found; template may be corrupt")
    if all(not l["placeholders"] for l in report["layouts"]):
        report["warnings"].append("no placeholders in any layout; slot filling impossible, use standalone boxes over cloned template")

    out = args.out or "template_report.json"
    with open(out, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=1)
    print("template probe:", len(report["layouts"]), "layouts, fonts:",
          json.dumps(report.get("theme_fonts", {}), ensure_ascii=False), "->", out)


if __name__ == "__main__":
    main()
