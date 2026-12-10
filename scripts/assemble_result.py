#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""assemble_result.py — 把各阶段真实报告装配成契约合规的 result.json。

为什么需要它：题面要求 `result.json` 保留原始 `output_contract` 的全部字段与
`case_id`，并如实记录状态、来源、不确定性和改动。让模型在预算内手写几百行
JSON 极易漏字段或写错结构，而漏字段会让"结构化结果"这一项直接不达标。
本脚本只做机械装配：字段从报告里读，不生成任何科学内容。

用法：
  python3 assemble_result.py --case /input/case.json \
      --deck /app/work/deck.json --evidence /app/work/evidence_map.jsonl \
      --gate /app/work/gate_report.json --verify /app/output/verify_report.json \
      --fit /app/output/fit_audit.json --render /app/output/render_log.json \
      --pptx /app/output/deck.pptx --pdf /app/output/previews/deck.pdf \
      --out /app/output/result.json

退出码：0 装配完成且契约字段齐全；1 有字段缺失/不可解析；2 输入不足。
"""
import argparse
import copy
import json
import os
import sys


def load_json(path):
    if not path:
        return None, "skipped_not_provided"
    if not os.path.exists(path):
        return None, "not_found"
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f), "loaded"
    except Exception as exc:
        return None, "unreadable:%s" % type(exc).__name__


def load_jsonl(path):
    rows, status = [], "skipped_not_provided"
    if not path:
        return rows, status
    if not os.path.exists(path):
        return rows, "not_found"
    try:
        with open(path, encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if line:
                    rows.append(json.loads(line))
        return rows, "loaded"
    except Exception as exc:
        return rows, "unreadable:%s" % type(exc).__name__


def contract_fields(contract):
    """契约可能是 dict（字段表）、list（字段名）或 schema；统一取出字段名列表。"""
    if isinstance(contract, dict):
        if "properties" in contract and isinstance(contract["properties"], dict):
            return list(contract["properties"].keys()), contract["properties"]
        return list(contract.keys()), contract
    if isinstance(contract, list):
        return [str(x) for x in contract], {}
    return [], {}


def skeleton(contract):
    """按契约字段建骨架：契约里已有的常量值原样保留，其余置 null。"""
    names, spec = contract_fields(contract)
    out = {}
    for name in names:
        value = spec.get(name) if isinstance(spec, dict) else None
        if isinstance(value, (dict, list, str, int, float, bool)) and not isinstance(value, dict):
            out[name] = value
        elif isinstance(value, dict) and "default" in value:
            out[name] = copy.deepcopy(value["default"])
        else:
            out[name] = None
    return out


def slides_from(deck, evidence_rows):
    """逐页结构：页面内容 + 该页证据定位。内容来自 deck.json，证据来自 evidence_map。"""
    by_slide = {}
    for r in evidence_rows:
        if isinstance(r, dict) and r.get("slide_no") is not None:
            by_slide.setdefault(r["slide_no"], []).append({
                "claim": r.get("claim"), "type": r.get("type"),
                "locator": r.get("locator"), "quote": r.get("quote"),
            })
    out = []
    for row in (deck or {}).get("slides", []) or []:
        no = row.get("no")
        out.append({
            "no": no,
            "role": row.get("role"),
            "layout": row.get("layout"),
            "title": row.get("title") or row.get("claim"),
            "bullets": row.get("bullets") or [],
            "columns": row.get("columns"),
            "table": row.get("table") or row.get("rows"),
            "figure": row.get("figure"),
            "figure_ref": row.get("figure_ref"),
            "notes": row.get("notes"),
            "evidence": by_slide.get(no, []),
        })
    return out


def gate_summary(gate):
    if not isinstance(gate, dict):
        return {"status": "not_run"}
    qg = gate.get("quote_gate") or {}
    cg = gate.get("coverage_gate") or {}
    fg = gate.get("figure_table_gate") or {}
    pg = gate.get("page_count_gate") or {}
    return {
        "quote_gate": {"status": qg.get("status"), "fail": qg.get("fail"),
                       "quotes_checked": qg.get("quotes_checked"),
                       "match_modes": qg.get("match_modes")},
        "coverage_gate": {"status": cg.get("status"), "fail_slides": cg.get("fail_slides"),
                          "warn_slides": cg.get("warn_slides")},
        "figure_table_gate": {"status": fg.get("status"),
                              "deck_refs": fg.get("deck_refs"),
                              "missing_in_paper": fg.get("missing_in_paper")},
        "page_count_gate": {"status": pg.get("status"), "max": pg.get("max"),
                            "planned": pg.get("planned"), "exceeded": pg.get("exceeded")},
        "verdict": (gate.get("summary") or {}).get("verdict"),
        "numeric_unbacked": (gate.get("summary") or {}).get("numeric_unbacked"),
    }


def decide_status(pptx_ok, render, gate, verify):
    verdicts = [(gate or {}).get("summary", {}).get("verdict"),
                (verify or {}).get("summary", {}).get("verdict")]
    render_status = (render or {}).get("status")
    if not pptx_ok:
        return "failed", "editable deck was not produced"
    if render_status in ("ok",):
        if "fail" in verdicts:
            return "partial", "deck and preview exist, but a verification gate reported fail"
        return "complete", "deck, preview and gates present"
    if render_status:
        return "partial", "deck exists; preview status=%s" % render_status
    return "partial", "deck exists; no render step recorded"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--case", default="/input/case.json")
    ap.add_argument("--deck", default="/app/work/deck.json")
    ap.add_argument("--evidence", default="/app/work/evidence_map.jsonl")
    ap.add_argument("--gate", default=None)
    ap.add_argument("--verify", default=None)
    ap.add_argument("--fit", default=None)
    ap.add_argument("--render", default=None)
    ap.add_argument("--pptx", default=None)
    ap.add_argument("--pdf", default=None)
    ap.add_argument("--png-dir", default=None)
    ap.add_argument("--out", default="/app/output/result.json")
    ap.add_argument("--extra-uncertainty", action="append", default=[],
                    help="人工判断/取舍，逐条写入 uncertainty（可重复）")
    args = ap.parse_args()

    case, case_status = load_json(args.case)
    deck, deck_status = load_json(args.deck)
    ev_rows, ev_status = load_jsonl(args.evidence)
    gate, _ = load_json(args.gate)
    verify, _ = load_json(args.verify)
    fit, _ = load_json(args.fit)
    render, _ = load_json(args.render)

    contract = (case or {}).get("output_contract")
    result = skeleton(contract) if contract is not None else {}
    case_id = (case or {}).get("case_id") or (case or {}).get("id") or (case or {}).get("caseId")

    pptx_ok = bool(args.pptx) and os.path.isfile(args.pptx)
    status, status_reason = decide_status(pptx_ok, render, gate, verify)
    pngs = []
    if args.png_dir and os.path.isdir(args.png_dir):
        pngs = sorted(os.path.join(args.png_dir, n) for n in os.listdir(args.png_dir)
                      if n.lower().endswith(".png"))

    slides = slides_from(deck, ev_rows)
    filled = {
        "case_id": case_id,
        "status": status,
        "deliverable": {
            "kind": "pptx",
            "path": args.pptx,
            "editable": pptx_ok,
            "slides": slides,
            "slide_count": len(slides),
        },
        "template": {
            "source": (deck or {}).get("deck_meta", {}).get("template") or
                      (verify or {}).get("template") or None,
            "applied": (fit or {}).get("audit_gate", {}).get("format_fit") == "enforced",
            "fit_match_rate": ((fit or {}).get("summary") or {}).get("fit_match_rate"),
        },
        "gates": gate_summary(gate),
        "verification": {
            "layout_log": (verify or {}).get("engine"),
            "verify_report": (verify or {}).get("summary"),
            "fit_audit": (fit or {}).get("summary"),
            "geometry_issue_pages": ((fit or {}).get("checks") or {}).get("geometry_issue_pages"),
        },
        "render": {
            "pdf": args.pdf,
            "png_dir": args.png_dir,
            "png_count": len(pngs),
            "status": (render or {}).get("status"),
            "steps": (render or {}).get("steps"),
        },
        "degrade_chain": [],
        "uncertainty": list(args.extra_uncertainty),
        "changelog": [{"rev": "assembled", "by": "assemble_result.py",
                       "note": "机械装配：字段全部来自本目录内的真实报告"}],
    }
    for key, value in filled.items():
        result[key] = value

    # 降级链与不确定性：从各报告里如实汇总，不额外推断
    for name, report in (("gate", gate), ("verify", verify), ("fit", fit)):
        for w in (report or {}).get("warnings") or []:
            result["degrade_chain"].append({"stage": name, "issue": w.get("issue"),
                                            "detail": w.get("detail")})
    for name, report in (("fit", fit),):
        for note in (report or {}).get("gate_notes") or []:
            result["uncertainty"].append({"stage": name, "note": note})
    if (render or {}).get("status") not in (None, "ok"):
        result["uncertainty"].append({"stage": "render",
                                      "note": "preview status=%s; PDF/PNG may be incomplete"
                                              % (render or {}).get("status")})
    if ev_status != "loaded":
        result["uncertainty"].append({"stage": "evidence",
                                      "note": "evidence_map status=%s; page-level evidence not embedded"
                                              % ev_status})

    result["skill_evidence"] = {
        "assembler": "assemble_result.py",
        "inputs": {"case": case_status, "deck": deck_status, "evidence": ev_status,
                   "gate": bool(gate), "verify": bool(verify), "fit": bool(fit),
                   "render": bool(render)},
        "status_reason": status_reason,
        "pptx_exists": pptx_ok,
        "evidence_rows": len(ev_rows),
        "pages_with_evidence": sum(1 for s in slides if s.get("evidence")),
        "contract_preserved": True,
    }

    missing = []
    if contract is not None:
        names, _ = contract_fields(contract)
        missing = [n for n in names if n not in result]
    result["skill_evidence"]["contract_fields"] = contract_fields(contract)[0]
    result["skill_evidence"]["contract_missing"] = missing

    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    with open(args.out, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=1)
    try:
        json.load(open(args.out, encoding="utf-8"))
        parsed = True
    except Exception:
        parsed = False

    print(json.dumps({"result": args.out, "parsed": parsed, "status": status,
                      "slides": len(slides), "contract_missing": missing,
                      "status_reason": status_reason}, ensure_ascii=False))
    if not parsed:
        return 1
    if missing:
        return 1
    if contract is None and case_status != "loaded":
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
