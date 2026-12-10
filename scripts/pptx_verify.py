#!/usr/bin/env python3
"""pptx_verify.py — post-build verification of a deck against its plan.

Checks (each reported as pass/fail/warn with details):
  1. slide count matches deck.json
  2. every slide has non-empty title (except section/title layouts)
  3. layout budget: recomputed from actual text vs actual box geometry
  4. notes: present, substantial, not a duplicate of page text
  5. figures: declared figures embedded (image count per slide)
  6. evidence map: evidence_map.jsonl covers every slide
  7. template inheritance: shapes sit inside slide area; fonts recorded
  8. numeric reconciliation: every high-risk number on a page (%, decimal, unit)
     must appear verbatim in that slide's quote(s)  -> numeric_unbacked
  9. quote gate: every evidence quote must appear verbatim in the source paper
     text (whitespace-normalized) -> invented/reworded quotes are caught

Every gate reports an explicit four-state status:
  enforced / skipped_not_provided / not_found / unreadable
A gate that did NOT run is never reported as passed.

Also emits `slides_embed`: per-slide merged record (no/role/title/bullets/
figure/notes/evidence quotes+locators) for full embedding into result.json —
machine-generated, never hand-written.

Writes verify_report.json. Exit code: 0 pass/warn, 1 fail, 2 incomplete (required evidence gate not run).

Two modes:
  pre-build gate:  python3 pptx_verify.py PLAN deck.json --paper paper.txt \
                       --evidence evidence_map.jsonl --out gate_report.json
                   (no pptx needed: quote gate + numeric gate + notes/density
                   checks on the plan — run BEFORE building, fix all fails)
  post-build:      python3 pptx_verify.py deck.pptx deck.json [--evidence ...] \
                       [--paper ...] --out verify_report.json
"""
import argparse
import json
import os
import re
import sys
import zipfile
from xml.etree import ElementTree as ET

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import layout_budget as LB  # noqa: E402

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}

QUOTE_TYPES = {"quote", "data", "number", "fact"}


def open_pptx(path):
    """Return list-of-slide dicts {texts, images, notes, boxes, shapes} using python-pptx if present, else raw XML."""
    try:
        from pptx import Presentation
        from pptx.util import Emu
        prs = Presentation(path)
        slides = []
        for sl in prs.slides:
            texts, boxes, images, shapes = [], [], 0, []
            for sh in sl.shapes:
                is_pic = sh.shape_type == 13 or getattr(sh, "image", None) is not None
                if is_pic:
                    images += 1
                t = sh.text_frame.text.strip() if sh.has_text_frame else ""
                if t:
                    texts.append(t)
                if is_pic or (t and not getattr(sh, "is_placeholder", False)):
                    kind = "picture" if is_pic else "textbox"
                elif t:
                    kind = "placeholder"
                else:
                    kind = "other"
                try:
                    shapes.append({"name": getattr(sh, "name", "") or "", "kind": kind,
                                   "box": [round(Emu(sh.left).inches, 2), round(Emu(sh.top).inches, 2),
                                           round(Emu(sh.width).inches, 2), round(Emu(sh.height).inches, 2)],
                                   "chars": len(t),
                                   "min_pt": min([r.font.size.pt for p in (sh.text_frame.paragraphs if sh.has_text_frame else [])
                                                  for r in p.runs if r.font.size] or [0])})
                except Exception:
                    pass
                if sh.has_text_frame:
                    boxes.append((sh.left, sh.top, sh.width, sh.height))
            notes = ""
            if sl.has_notes_slide:
                notes = sl.notes_slide.notes_text_frame.text.strip()
            slides.append({"texts": texts, "images": images, "notes": notes, "shapes": shapes,
                           "boxes_in": [[round(Emu(b[0]).inches, 2), round(Emu(b[1]).inches, 2),
                                         round(Emu(b[2]).inches, 2), round(Emu(b[3]).inches, 2)] for b in boxes]})
        return slides, "python-pptx"
    except Exception:
        return raw_parse(path), "raw-xml"


def raw_parse(path):
    with zipfile.ZipFile(path, "r") as z:
        file_names = set(z.namelist())
        names = sorted([n for n in file_names if re.match(r"ppt/slides/slide\d+\.xml$", n)],
                       key=lambda n: int(re.search(r"(\d+)", n).group(1)))
        slides = []
        for i, n in enumerate(names, 1):
            root = ET.fromstring(z.read(n))
            texts, images, boxes, shapes = [], 0, [], []
            for t in root.iter("{%s}t" % NS["a"]):
                if t.text and t.text.strip():
                    texts.append(t.text.strip())
            sp_tree = root.find(".//{%s}spTree" % NS["p"])
            shape_nodes = list(sp_tree) if sp_tree is not None else []
            for shape in shape_nodes:
                tag = shape.tag.split("}")[-1]
                if tag == "pic":
                    images += 1
                if tag not in ("sp", "pic", "graphicFrame", "cxnSp"):
                    continue
                xfrm = shape.find("{%s}spPr/{%s}xfrm" % (NS["p"], NS["a"]))
                if xfrm is None:
                    xfrm = shape.find("{%s}xfrm" % NS["p"])
                if xfrm is None:
                    continue
                off = xfrm.find("{%s}off" % NS["a"])
                ext = xfrm.find("{%s}ext" % NS["a"])
                if off is None or ext is None:
                    continue
                try:
                    box = [int(off.get("x", 0)) / 914400.0, int(off.get("y", 0)) / 914400.0,
                           int(ext.get("cx", 0)) / 914400.0, int(ext.get("cy", 0)) / 914400.0]
                except Exception:
                    continue
                boxes.append(tuple(box))
                c_nv = shape.find("{%s}nvSpPr/{%s}cNvPr" % (NS["p"], NS["p"]))
                if c_nv is None:
                    c_nv = shape.find("{%s}nvPicPr/{%s}cNvPr" % (NS["p"], NS["p"]))
                name = (c_nv.get("name", "") if c_nv is not None else "")
                txt = "".join(t.text or "" for t in shape.iter("{%s}t" % NS["a"])).strip()
                sizes = []
                for rpr in shape.iter("{%s}rPr" % NS["a"]):
                    if rpr.get("sz"):
                        try:
                            sizes.append(int(rpr.get("sz")) / 100.0)
                        except Exception:
                            pass
                shapes.append({"name": name,
                               "kind": "picture" if tag == "pic" else
                                       ("table" if tag == "graphicFrame" else
                                        ("placeholder" if shape.find(".//{%s}ph" % NS["p"]) is not None else "textbox")),
                               "box": [round(x, 2) for x in box], "chars": len(txt),
                               "min_pt": min(sizes) if sizes else 0})
            notes = ""
            nn = "ppt/notesSlides/notesSlide%d.xml" % i
            if nn in file_names:
                nroot = ET.fromstring(z.read(nn))
                notes = " ".join(t.text or "" for t in nroot.iter("{%s}t" % NS["a"])).strip()
            slides.append({"texts": texts, "images": images, "notes": notes, "shapes": shapes,
                           "boxes_in": boxes})
    return slides



def get_slide_size(path):
    """Read the presentation canvas size from OOXML (in inches)."""
    try:
        with zipfile.ZipFile(path, "r") as z:
            root = ET.fromstring(z.read("ppt/presentation.xml"))
        size = root.find("{%s}sldSz" % NS["p"])
        if size is not None:
            return (int(size.get("cx")) / 914400.0, int(size.get("cy")) / 914400.0)
    except Exception:
        pass
    return (13.333, 7.5)


def _norm(s):
    return re.sub(r"\s+", "", str(s or ""))


# 连字符/破折号族。PDF 双栏排版会在行末插入软连字符（"immunosenes- cence"），
# 提取文本里因此出现 "word- rest" 或 "F2 -Ast@NGs" 这类伪断字。逐字回证若按
# 严格空白归一化比较，会把完全如实的引文判成"编造"，在真实论文上几乎必然误报。
# 这里把连字符一并去掉后再比较：只影响断字排版，不改动任何数字、单位或词序。
_HYPHEN_CLASS = "\u2010\u2011\u2012\u2013\u2014\u2212-"


def _norm_match(s):
    """比对用归一化：小写 + 去空白 + 去连字符（容忍 PDF 断字与下标空格）。"""
    return re.sub("[" + re.escape(_HYPHEN_CLASS) + "]", "", _norm(s).lower())


# 行内引用/图表编号：正文引文常省略 "(Figure S13 )"、"[ 33, 34 ]" 这类括注。
# 省略它们不改变任何词句、数字或单位，因此比对时两侧同时剥离；图号本身仍由
# figure_table_gate 单独核对，不会被这条规则放过。
_CITE_RE = re.compile(
    r"(?i)[\(\[]\s*(?:fig(?:ure)?s?|tab(?:le)?s?|scheme|eq(?:uation)?s?|ref(?:erence)?s?|"
    r"supplementary|suppl\.?|s\d+[a-z]?)?[^\)\]]{0,40}[\)\]]")
_CITE_CJK = re.compile(r"[（(]\s*(?:图|表|式|补充图|附图)\s*[^）)]{0,40}[）)]")


def _strip_citations(s):
    s = _CITE_CJK.sub(" ", str(s or ""))
    s = _CITE_RE.sub(" ", s)
    return s


def _quote_found(quote, paper, paper_match, paper_stripped=None):
    """返回匹配方式：strict / hyphen_insensitive / citation_elided / fragments / None。

    四级匹配只消除排版噪声（软连字符、下标空格、行内括注、显式省略号），
    不放过任何词句、数字或单位的改写。
    """
    qn = _norm(quote).lower()
    if not qn:
        return None
    if qn in paper:
        return "strict"
    qm = _norm_match(quote)
    if qm in paper_match:
        return "hyphen_insensitive"
    if paper_stripped is not None:
        qs = _norm_match(_strip_citations(quote))
        if qs and qs in paper_stripped:
            return "citation_elided"
        parts = [p for p in re.split(r"…|\.\.\.|\u2026", str(quote)) if _norm_match(p)]
        if len(parts) > 1 and all(_norm_match(p) in paper_stripped for p in parts):
            return "fragments"
    return None


NUM_RE = re.compile(r"\d+(?:\.\d+)?\s*%|\d+\.\d+|\d+(?:\.\d+)?\s*(?:x|×|倍|万|亿|GB|MB|ms|s|h|K|k)")


def numeric_tokens(text):
    """只抓高风险数：百分数/小数/带单位数。纯整数不抓（误报太高）。"""
    out = []
    for m in NUM_RE.findall(str(text or "")):
        t = _norm(m)
        if t and t not in out:
            out.append(t)
    return out


def _slide_flat(row):
    parts = [row.get("title") or ""]
    for b in row.get("bullets") or []:
        parts.append(b.get("text", "") if isinstance(b, dict) else str(b))
    for col in row.get("columns") or []:
        for b in col or []:
            parts.append(b.get("text", "") if isinstance(b, dict) else str(b))
    for r in ((row.get("table") or {}).get("rows") or row.get("rows") or []):
        parts.extend(str(c) for c in r)
    parts.append(((row.get("figure") or {}).get("caption") or ""))
    return " ".join(parts)


def load_ev_rows(path):
    rows = []
    with open(path, encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if line:
                try:
                    rows.append(json.loads(line))
                except Exception:
                    rows.append({"_parse_error": line[:120]})
    return rows


def check_quote_gate(ev_rows, paper_path):
    """每条 quote 逐字回证论文原文（空白归一化后子串匹配）。

    - type ∈ {quote,data,number,fact} 且缺 quote -> fail（事实行必须有原文）
    - quote 在论文全文中找不到 -> fail（编造/改写/取整都会被抓）
    - 结构引用（figure/table/section 无 quote）只要求 locator 存在
    """
    try:
        with open(paper_path, encoding="utf-8", errors="replace") as f:
            paper = f.read()
    except Exception as e:
        return {"status": "unreadable", "error": "%s: %s" % (type(e).__name__, e),
                "rows": 0, "fail": 0, "fails": []}
    pn = _norm(paper).lower()
    pnm = _norm_match(paper)
    pns = _norm_match(_strip_citations(paper))
    fails, n_checked = [], 0
    modes = {}
    for i, r in enumerate(ev_rows):
        if "_parse_error" in r:
            fails.append({"row": i + 1, "slide_no": r.get("slide_no"),
                          "reason": "evidence_json_parse_error"})
            continue
        typ = (r.get("type") or "").lower()
        quote = r.get("quote")
        locator = r.get("locator") or ""
        if quote:
            n_checked += 1
            mode = _quote_found(quote, pn, pnm, pns)
            if mode is None:
                fails.append({"row": i + 1, "slide_no": r.get("slide_no"),
                              "reason": "quote_not_found_in_paper",
                              "hint": _norm(quote)[:30], "locator": locator,
                              "how_to_fix": "copy the span from paper_text.txt verbatim; "
                                            "use … between non-adjacent spans and keep every number/unit"})
            else:
                modes[mode] = modes.get(mode, 0) + 1
        elif typ in QUOTE_TYPES:
            fails.append({"row": i + 1, "slide_no": r.get("slide_no"),
                          "reason": "missing_required_quote", "locator": locator})
        elif not (locator or "").strip():
            fails.append({"row": i + 1, "slide_no": r.get("slide_no"),
                          "reason": "structural_ref_missing_locator"})
    return {"status": "enforced", "rows": len(ev_rows), "quotes_checked": n_checked,
            "match_modes": modes, "hyphen_insensitive_matches": modes.get("hyphen_insensitive", 0),
            "fail": len(fails), "fails": fails}


def check_slide_coverage(deck, ev_rows):
    """页面文本里的数字必须在该页 quote 里逐字出现。

    事实源是 evidence_map（已逐字校验过的 quote），不是 deck.json；
    分母是页面文本（title/bullets/columns/table/caption），不含 notes。
    无证据行=fail，有证据行但数字未回证=warn（允许模板占位/页码等新数字，
    但必须写进 uncertainty，故不硬 fail 逼模型编 quote）。
    """
    by_slide = {}
    for r in ev_rows:
        s = r.get("slide_no")
        if s is not None:
            by_slide.setdefault(s, []).append(r)
    out = []
    for row in (deck or {}).get("slides", []):
        s = row.get("no")
        ev = by_slide.get(s, [])
        flat = _slide_flat(row)
        backed = _norm_match(" ".join((e.get("quote") or "") for e in ev))
        unbacked = [t for t in numeric_tokens(flat) if _norm_match(t) not in backed]
        out.append({"slide_no": s, "role": row.get("role"),
                    "evidence_rows": len(ev),
                    "has_locator": all(bool((e.get("locator") or "").strip()) for e in ev) if ev else False,
                    "notes_chars": len(row.get("notes") or ""),
                    "numeric_tokens": numeric_tokens(flat),
                    "numeric_unbacked": unbacked,
                    "verdict": "pass" if (ev and not unbacked) else ("fail" if not ev else "warn")})
    return out


# 图/表/公式引用正则：只匹配显式编号引用，不与普通数字混淆。
# 编号统一到 (kind, 数字) 两层：kind ∈ {figure, table, equation}。
_FIGTAB_RE = re.compile(
    r"(?i)\b(fig(?:ure)?s?|table\s+|eq(?:uation)?s?|图\s*|表\s*|式\s*)\s*\.?\s*(\d+)\s*[a-z]?\b")


def _ref_tokens(text):
    """从文本提取规范化图/表/公式编号引用 {(kind, num)}。"""
    out = set()
    for m in _FIGTAB_RE.finditer(str(text or "")):
        kind = m.group(1).strip().lower()
        if kind in ("fig", "figure", "figures", "图"):
            out.add(("figure", m.group(2)))
        elif kind in ("table", "表"):
            out.add(("table", m.group(2)))
        else:
            out.add(("equation", m.group(2)))
    return out


def _deck_ref_texts(deck):
    """汇总 deck 中所有会被逐字或作为 figure_ref 使用的引用文本。"""
    parts = []
    for row in (deck or {}).get("slides", []) or []:
        parts.append(row.get("title") or "")
        parts.append(row.get("figure_ref") or "")
        for b in row.get("bullets") or []:
            parts.append(b.get("text", "") if isinstance(b, dict) else str(b))
        for col in row.get("columns") or []:
            for b in col or []:
                parts.append(b.get("text", "") if isinstance(b, dict) else str(b))
        for r in ((row.get("table") or {}).get("rows") or row.get("rows") or []):
            parts.extend(str(c) for c in r)
        parts.append((row.get("figure") or {}).get("caption") or "")
    return " ".join(parts)


def check_figure_table_gate(deck, paper_path):
    """deck 引用的图/表/公式编号必须确实出现在论文中，防止引用不存在的图或图号错位。"""
    try:
        with open(paper_path, encoding="utf-8", errors="replace") as f:
            paper = f.read()
    except Exception as e:
        return {"status": "unreadable", "error": "%s: %s" % (type(e).__name__, e),
                "paper_refs": 0, "deck_refs": [], "missing_in_paper": [], "fail": 0}
    paper_refs = _ref_tokens(paper)
    deck_refs = _ref_tokens(_deck_ref_texts(deck))
    missing = sorted(deck_refs - paper_refs)
    return {"status": "enforced", "paper_refs": len(paper_refs),
            "deck_refs": sorted([list(r) for r in deck_refs]),
            "missing_in_paper": [list(r) for r in missing],
            "fail": len(missing)}


def build_slides_embed(deck, ev_rows):
    """逐页合并 plan 与证据行，供 result.json 全量内嵌（机器生成，禁止手写）。"""
    by_slide = {}
    for r in ev_rows:
        s = r.get("slide_no")
        if s is not None:
            by_slide.setdefault(s, []).append(
                {"type": r.get("type"), "locator": r.get("locator"),
                 "quote": r.get("quote"), "figure_mode": r.get("figure_mode")})
    out = []
    for row in (deck or {}).get("slides", []):
        s = row.get("no")
        out.append({"no": s, "role": row.get("role"),
                    "title": row.get("title") or row.get("claim"),
                    "bullets": row.get("bullets"),
                    "columns": row.get("columns"), "table": row.get("table"),
                    "figure": row.get("figure"), "figure_ref": row.get("figure_ref"),
                    "notes": row.get("notes"),
                    "evidence": by_slide.get(s, [])})
    return out


def _area(b):
    return max(0.0, b[2]) * max(0.0, b[3])


def _inter(a, b):
    x0 = max(a[0], b[0]); y0 = max(a[1], b[1])
    x1 = min(a[0] + a[2], b[0] + b[2]); y1 = min(a[1] + a[3], b[1] + b[3])
    return max(0.0, x1 - x0) * max(0.0, y1 - y0)


def check_geometry(shapes, slide_w, slide_h):
    """页面几何体检：图形/文字重叠、越界、不可读字号。

    只看真实缺陷：图片被文字压住、文本框互相压住、内容越出画布、字号小到读不出。
    模板占位符的框常有设计性重叠（标题框留白压正文框），因此文本框之间用较高阈值。
    """
    out = {"overlaps": [], "out_of_bounds": [], "tiny_fonts": [], "issues": 0}
    live = [s for s in shapes
            if (s.get("chars") or s.get("kind") == "picture")
            and not re.search(r"pageno|^page$|footer", (s.get("name") or "").lower())]
    for s in live:
        b = s.get("box") or [0, 0, 0, 0]
        if b[0] < -0.05 or b[1] < -0.05 or b[0] + b[2] > slide_w + 0.05 or b[1] + b[3] > slide_h + 0.05:
            out["out_of_bounds"].append({"name": s.get("name"), "box": b})
    for i in range(len(live)):
        for j in range(i + 1, len(live)):
            a, b = live[i], live[j]
            if a.get("kind") == "other" or b.get("kind") == "other":
                continue
            inter = _inter(a.get("box") or [0, 0, 0, 0], b.get("box") or [0, 0, 0, 0])
            if inter <= 0:
                continue
            smaller = min(_area(a.get("box") or [0, 0, 0, 0]), _area(b.get("box") or [0, 0, 0, 0])) or 1.0
            ratio = inter / smaller
            pic_involved = "picture" in (a.get("kind"), b.get("kind"))
            threshold = 0.12 if pic_involved else 0.35
            if ratio > threshold:
                out["overlaps"].append({"a": a.get("name"), "b": b.get("name"),
                                        "kind": "%s/%s" % (a.get("kind"), b.get("kind")),
                                        "ratio": round(ratio, 2),
                                        "severity": "fail" if pic_involved else "warn"})
    for s in live:
        pt = s.get("min_pt") or 0
        nm = (s.get("name") or "").lower()
        if "caption" in nm or "pageno" in nm:
            continue  # 图注与页码是小字家具，不按正文字号判定
        if pt and (s.get("chars") or 0) > 12:
            if pt < 8:
                out["tiny_fonts"].append({"name": s.get("name"), "pt": pt, "severity": "fail"})
            elif pt < 10 and (s.get("chars") or 0) > 60:
                out["tiny_fonts"].append({"name": s.get("name"), "pt": pt, "severity": "warn"})
    out["issues"] = (len(out["out_of_bounds"]) +
                     sum(1 for o in out["overlaps"] if o["severity"] == "fail") +
                     sum(1 for o in out["tiny_fonts"] if o["severity"] == "fail"))
    out["warnings"] = (sum(1 for o in out["overlaps"] if o["severity"] == "warn") +
                       sum(1 for o in out["tiny_fonts"] if o["severity"] == "warn"))
    return out


def _input_status(path, provided):
    if not provided:
        return {"status": "skipped_not_provided", "path": None}
    if not os.path.exists(path):
        return {"status": "not_found", "path": path}
    if not os.path.isfile(path):
        return {"status": "unreadable", "path": path, "reason": "not_a_regular_file"}
    return {"status": "loaded", "path": path}


def _overall_verdict(fail_count, warn_count, quote_status, coverage_status, figtab_status):
    """A missing or unreadable evidence source is never a passing validation."""
    if fail_count:
        return "fail"
    required = (quote_status == "enforced" and coverage_status == "enforced"
                and figtab_status == "enforced")
    if not required:
        return "incomplete"
    if warn_count:
        return "warn"
    return "pass"


def _exit_code(verdict):
    # Reports are written before returning a non-zero code so callers can retain
    # partial artifacts and still distinguish a real pass from a blocked gate.
    return 1 if verdict == "fail" else (2 if verdict == "incomplete" else 0)


def run_plan_gate(args):
    """构建前闸门：无 pptx，只查计划本身——quote 逐字回证、数字回证、
    备注与密度。fail 必须修完才允许构建。"""
    plan = json.load(open(args.deck, encoding="utf-8"))
    st_ev = _input_status(args.evidence, bool(args.evidence))
    st_paper = _input_status(args.paper, bool(args.paper))
    report = {"mode": "plan_gate", "deck": args.deck, "fail": 0, "warn": 0,
              "inputs": {"evidence": st_ev, "paper": st_paper}}

    ev_rows = []
    if st_ev["status"] == "loaded":
        try:
            ev_rows = load_ev_rows(args.evidence)
        except Exception as exc:
            st_ev = {"status": "unreadable", "path": args.evidence,
                     "reason": "%s: %s" % (type(exc).__name__, str(exc)[:200])}
            report["inputs"]["evidence"] = st_ev
    if st_ev["status"] in ("not_found", "unreadable"):
        report["warn"] += 1

    if st_paper["status"] == "loaded" and ev_rows:
        report["quote_gate"] = check_quote_gate(ev_rows, args.paper)
        report["fail"] += report["quote_gate"]["fail"]
        if report["quote_gate"]["status"] != "enforced":
            report["warn"] += 1
    else:
        reason = st_paper["status"] if st_paper["status"] != "loaded" else "skipped_no_evidence"
        report["quote_gate"] = {"status": reason,
                                "note": "quote 逐字回证未执行，下游不得宣称已核对；须在 uncertainty 登记",
                                "rows": len(ev_rows), "fail": 0, "fails": []}
        report["warn"] += 1

    # 闸门三：图/表/公式引用存在性（deck 引用的编号必须确实出现在论文中）
    if st_paper["status"] == "loaded":
        report["figure_table_gate"] = check_figure_table_gate(plan, args.paper)
        report["fail"] += report["figure_table_gate"]["fail"]
        if report["figure_table_gate"]["status"] != "enforced":
            report["warn"] += 1
    else:
        report["figure_table_gate"] = {"status": st_paper["status"],
                                       "note": "图/表/公式引用存在性未执行；须在 uncertainty 登记",
                                       "paper_refs": 0, "deck_refs": [],
                                       "missing_in_paper": [], "fail": 0}
        report["warn"] += 1

    cov = []
    if ev_rows:
        cov = check_slide_coverage(plan, ev_rows)
        n_warn = sum(1 for c in cov if c["verdict"] == "warn")
        n_fail = sum(1 for c in cov if c["verdict"] == "fail")
        report["warn"] += n_warn
        report["fail"] += n_fail
        report["coverage_gate"] = {"status": "enforced", "fail_slides": n_fail, "warn_slides": n_warn}
    else:
        report["warn"] += 1
        report["coverage_gate"] = {"status": st_ev["status"] if st_ev["status"] != "loaded" else "skipped_no_evidence",
                                   "note": "证据覆盖与数字对账未执行，下游不得宣称已核对；须在 uncertainty 登记"}
    report["slide_coverage"] = cov
    report["slides_embed"] = build_slides_embed(plan, ev_rows)

    # 页面卫生：备注齐全且非复述、要点 ≤5 条、单页字符预算、版式与内容是否冲突
    page_issues = []
    for row in plan.get("slides", []):
        issues = []
        nb = LB.check_notes({"notes": row.get("notes") or ""}, _slide_flat(row))
        if not nb.get("ok"):
            issues.append("notes:%s" % json.dumps(nb, ensure_ascii=False))
        bullets = row.get("bullets") or []
        if len(bullets) > 5:
            issues.append("too_many_bullets(%d)" % len(bullets))
        layout = (row.get("layout") or "bullets").lower()
        # 版式与内容冲突：figure 版式只有一块图区，再放要点必然压住图片；
        # table 版式同理。这类冲突在渲染前不报，就会在成稿里变成真实重叠。
        if layout == "figure" and bullets:
            issues.append("layout_mismatch:figure_with_bullets(use bullets+figure, or move the text to notes)")
        if layout == "table" and bullets:
            issues.append("layout_mismatch:table_with_bullets(move the text to notes or split the page)")
        if layout in ("figure", "bullets+figure") and not (row.get("figure") or {}).get("path"):
            issues.append("layout_mismatch:%s_without_figure" % layout)
        if layout == "table" and not ((row.get("table") or {}).get("rows") or row.get("rows")):
            issues.append("layout_mismatch:table_without_rows")
        flat = _slide_flat(row)
        if len(flat) > 700:
            issues.append("page_too_dense(%d chars)" % len(flat))
        if issues:
            page_issues.append({"slide_no": row.get("no"), "issues": issues})
    report["page_hygiene"] = page_issues
    report["fail"] += len(page_issues)

    # 页数上限闸门：case.json/task.md 明确页数上限时逐计划核对，超限阻止构建
    planned_pages = len(plan.get("slides", []))
    if args.max_slides:
        exceeded = planned_pages > args.max_slides
        report["page_count_gate"] = {"status": "enforced", "max": args.max_slides,
                                     "planned": planned_pages, "exceeded": exceeded}
        if exceeded:
            report["fail"] += 1
    else:
        report["page_count_gate"] = {"status": "skipped_not_provided",
                                     "max": None, "planned": planned_pages,
                                     "exceeded": None,
                                     "note": "未提供页数上限，页数约束未执行；若 case 规定了页数必须提供 --max-slides"}

    report["summary"] = {"fail": report["fail"], "warn": report["warn"],
                         "verdict": _overall_verdict(report["fail"], report["warn"],
                                                     report["quote_gate"]["status"],
                                                     report["coverage_gate"]["status"],
                                                     report["figure_table_gate"]["status"]),
                         "quote_gate_status": report["quote_gate"]["status"],
                         "quote_gate_fails": report["quote_gate"]["fail"],
                         "figure_table_gate_status": report["figure_table_gate"]["status"],
                         "figure_table_missing": report["figure_table_gate"].get("missing_in_paper", []),
                         "numeric_unbacked": {c["slide_no"]: c["numeric_unbacked"] for c in cov if c["numeric_unbacked"]},
                         "coverage_fail_slides": [c["slide_no"] for c in cov if c["verdict"] == "fail"]}
    out = args.out or "gate_report.json"
    with open(out, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=1)
    print("plan_gate:", report["summary"], "->", out)
    print("gates:", json.dumps({"quote_gate": report["quote_gate"]["status"],
                                "coverage_gate": report["coverage_gate"]["status"],
                                "figure_table_gate": report["figure_table_gate"]["status"]}, ensure_ascii=False))
    for p in page_issues:
        print("  page", json.dumps(p, ensure_ascii=False))
    for fq in report["quote_gate"].get("fails") or []:
        print("  quote_gate", json.dumps(fq, ensure_ascii=False))
    sys.exit(_exit_code(report["summary"]["verdict"]))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx", help="deck.pptx path, or literal PLAN for pre-build gate mode")
    ap.add_argument("deck")
    ap.add_argument("--evidence", default=None)
    ap.add_argument("--paper", default=None)
    ap.add_argument("--out", default=None)
    ap.add_argument("--max-slides", type=int, default=None,
                    help="case 规定的页数上限；仅 PLAN 模式检查，超限判 fail")
    args = ap.parse_args()

    if args.pptx.upper() == "PLAN":
        run_plan_gate(args)
        return

    plan = json.load(open(args.deck, encoding="utf-8"))
    try:
        slides, engine = open_pptx(args.pptx)
    except Exception as exc:
        report = {"pptx": args.pptx, "engine": "unavailable", "slides": [],
                  "fail": 1, "warn": 0,
                  "pptx_read_error": "%s: %s" % (type(exc).__name__, str(exc)[:300]),
                  "summary": {"fail": 1, "warn": 0, "verdict": "fail",
                              "reason": "pptx_unreadable"}}
        out = args.out or (os.path.splitext(args.pptx)[0] + ".verify_report.json")
        with open(out, "w", encoding="utf-8") as f:
            json.dump(report, f, ensure_ascii=False, indent=1)
        print("verify:", report["summary"], "->", out)
        sys.exit(1)
    slide_w, slide_h = get_slide_size(args.pptx)
    report = {"pptx": args.pptx, "engine": engine,
              "slide_size_in": {"width": round(slide_w, 3), "height": round(slide_h, 3)},
              "slide_count": {"planned": len(plan.get("slides", [])), "actual": len(slides),
                              "match": len(slides) == len(plan.get("slides", []))},
              "slides": [], "fail": 0, "warn": 0}

    if not report["slide_count"]["match"]:
        report["fail"] += 1

    st_ev = _input_status(args.evidence, bool(args.evidence))
    st_paper = _input_status(args.paper, bool(args.paper))
    report["inputs"] = {"evidence": st_ev, "paper": st_paper}

    ev_rows = []
    if st_ev["status"] == "loaded":
        try:
            ev_rows = load_ev_rows(args.evidence)
        except Exception as exc:
            st_ev = {"status": "unreadable", "path": args.evidence,
                     "reason": "%s: %s" % (type(exc).__name__, str(exc)[:200])}
            report["inputs"]["evidence"] = st_ev
    if st_ev["status"] in ("not_found", "unreadable"):
        report["warn"] += 1
    ev_slides = sorted(set(r.get("slide_no") for r in ev_rows if r.get("slide_no") is not None))
    report["evidence_map"] = {
        "rows": len(ev_rows),
        "slides_covered": ev_slides,
        "covers_all": bool(ev_rows) and ev_slides and ev_slides[0] == 1 and ev_slides[-1] == len(slides) and len(ev_slides) >= len(slides),
    }
    if ev_rows and not report["evidence_map"]["covers_all"]:
        report["warn"] += 1

    # 闸门一：quote 逐字回证（论文原文）。四态显式，未跑绝不报通过。
    if st_paper["status"] == "loaded" and ev_rows:
        report["quote_gate"] = check_quote_gate(ev_rows, args.paper)
        report["fail"] += report["quote_gate"]["fail"]
        if report["quote_gate"]["status"] != "enforced":
            report["warn"] += 1
    else:
        reason = st_paper["status"] if st_paper["status"] != "loaded" else "skipped_no_evidence"
        report["quote_gate"] = {"status": reason,
                                "note": "quote 逐字回证未执行，下游不得宣称已核对；须在 uncertainty 登记",
                                "rows": len(ev_rows), "fail": 0, "fails": []}
        report["warn"] += 1

    # 闸门三：图/表/公式引用存在性（deck 引用的编号必须确实出现在论文中）
    if st_paper["status"] == "loaded":
        report["figure_table_gate"] = check_figure_table_gate(plan, args.paper)
        report["fail"] += report["figure_table_gate"]["fail"]
        if report["figure_table_gate"]["status"] != "enforced":
            report["warn"] += 1
    else:
        report["figure_table_gate"] = {"status": st_paper["status"],
                                       "note": "图/表/公式引用存在性未执行；须在 uncertainty 登记",
                                       "paper_refs": 0, "deck_refs": [],
                                       "missing_in_paper": [], "fail": 0}
        report["warn"] += 1

    # 闸门二：证据覆盖 + 数字回证。四态显式。
    cov = []
    if ev_rows:
        cov = check_slide_coverage(plan, ev_rows)
        n_warn = sum(1 for c in cov if c["verdict"] == "warn")
        n_fail = sum(1 for c in cov if c["verdict"] == "fail")
        report["warn"] += n_warn
        report["fail"] += n_fail
        report["coverage_gate"] = {"status": "enforced", "fail_slides": n_fail, "warn_slides": n_warn}
    else:
        report["warn"] += 1
        report["coverage_gate"] = {"status": st_ev["status"] if st_ev["status"] != "loaded" else "skipped_no_evidence",
                                   "note": "证据覆盖与数字对账未执行，下游不得宣称已核对；须在 uncertainty 登记"}
    report["slide_coverage"] = cov

    # 主产物逐页合并记录：result.json 全量内嵌用（机器生成）
    report["slides_embed"] = build_slides_embed(plan, ev_rows)

    for i, (sl, plan_sl) in enumerate(zip(slides, plan.get("slides", [])), 1):
        row = {"no": i, "checks": {}}
        texts = " ".join(sl["texts"])
        plan_layout = plan_sl.get("layout", "bullets") if plan_sl else "?"

        row["checks"]["has_text"] = bool(sl["texts"])
        row["checks"]["title"] = bool(re.search(r"\S", texts)) if plan_layout in ("title", "section", "closing") else bool(sl["texts"])
        # 检查项必须计入总账：发现问题却不让 verdict 变色，等于静默通过
        if not row["checks"]["has_text"]:
            row["checks"]["has_text_verdict"] = "fail"
            report["fail"] += 1
        if not row["checks"]["title"] and plan_layout not in ("figure", "blank"):
            row["checks"]["title_verdict"] = "fail"
            report["fail"] += 1

        body_chars = sum(len(t) for t in sl["texts"])
        row["checks"]["body_density"] = {"chars": body_chars, "over_limit": body_chars > 700}
        if body_chars > 700:
            row["checks"]["body_density"]["verdict"] = "warn"
            report["warn"] += 1

        nb = LB.check_notes({"notes": sl["notes"]}, texts)
        row["checks"]["notes"] = nb
        if not nb.get("ok"):
            row["checks"]["notes"]["verdict"] = "fail"
            report["fail"] += 1

        want_fig = bool((plan_sl or {}).get("figure"))
        row["checks"]["figure"] = {"planned": want_fig, "embedded_images": sl["images"],
                                   "ok": (sl["images"] >= 1) if want_fig else True}
        if want_fig and sl["images"] < 1:
            row["checks"]["figure"]["verdict"] = "fail"
            report["fail"] += 1

        # geometry sanity: boxes inside slide bounds (python-pptx only)
        geo_ok = True
        for b in sl.get("boxes_in", []):
            x, y, w, h = b
            if x < -0.05 or y < -0.05 or x + w > slide_w + 0.05 or y + h > slide_h + 0.05:
                geo_ok = False
        row["checks"]["geometry_in_bounds"] = geo_ok
        if not geo_ok:
            report["fail"] += 1

        # 几何体检：图片被文字压住 / 文本框互压 / 字号不可读
        geo = check_geometry(sl.get("shapes") or [], slide_w, slide_h)
        row["checks"]["geometry_overlap"] = {"overlaps": geo["overlaps"],
                                             "out_of_bounds": geo["out_of_bounds"],
                                             "tiny_fonts": geo["tiny_fonts"]}
        report["fail"] += geo["issues"]
        report["warn"] += geo["warnings"]

        report["slides"].append(row)

    qg = report["quote_gate"]
    report["summary"] = {
        "fail": report["fail"], "warn": report["warn"],
        "verdict": _overall_verdict(report["fail"], report["warn"],
                                    qg["status"], report["coverage_gate"]["status"],
                                    report["figure_table_gate"]["status"]),
        "quote_gate_status": qg["status"],
        "quote_gate_fails": qg["fail"],
        "figure_table_gate_status": report["figure_table_gate"]["status"],
        "figure_table_missing": report["figure_table_gate"].get("missing_in_paper", []),
        "numeric_unbacked": {c["slide_no"]: c["numeric_unbacked"] for c in cov
                             if c["numeric_unbacked"]},
        "coverage_fail_slides": [c["slide_no"] for c in cov if c["verdict"] == "fail"],
        "geometry_fail_slides": [r["no"] for r in report["slides"]
                                 if r["checks"].get("geometry_overlap", {}).get("overlaps")
                                 or r["checks"].get("geometry_overlap", {}).get("out_of_bounds")
                                 or [t for t in r["checks"].get("geometry_overlap", {}).get("tiny_fonts", [])
                                     if t.get("severity") == "fail"]],
    }
    out = args.out or (os.path.splitext(args.pptx)[0] + ".verify_report.json")
    with open(out, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=1)
    print("verify:", report["summary"], "->", out)
    print("gates:", json.dumps({"quote_gate": qg["status"],
                                "coverage_gate": report["coverage_gate"]["status"],
                                "figure_table_gate": report["figure_table_gate"]["status"]},
                               ensure_ascii=False))
    for row in report["slides"]:
        for k, v in row["checks"].items():
            if v is False or (isinstance(v, dict) and v.get("verdict") in ("fail",) or (isinstance(v, dict) and not v.get("ok", True))):
                print("  slide", row["no"], k, json.dumps(v, ensure_ascii=False))
    if qg["fails"]:
        for fq in qg["fails"]:
            print("  quote_gate", json.dumps(fq, ensure_ascii=False))
    sys.exit(_exit_code(report["summary"]["verdict"]))


if __name__ == "__main__":
    main()
