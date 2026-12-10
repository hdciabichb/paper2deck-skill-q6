#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Measure evidence coverage and verification workload proxies for paper-to-deck.

Important: this script does NOT infer human time saved. It reports counts of
unresolved evidence/numeric checks. A baseline comparison is emitted only when
an actual baseline result file is supplied; no per-slide multiplier is invented.
"""
import argparse
import json
import os
import re
import sys

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, SCRIPT_DIR)
import pptx_verify as VERIFY  # noqa: E402


def load_json(path):
    if not path or not os.path.isfile(path):
        return None
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None


def read_text(path):
    if not path or not os.path.exists(path):
        return None
    try:
        if os.path.isdir(path):
            parts = []
            for root, _, names in os.walk(path):
                for name in sorted(names):
                    if name.lower().endswith((".txt", ".md", ".csv")):
                        with open(os.path.join(root, name), encoding="utf-8", errors="replace") as f:
                            parts.append(f.read())
            return "\n".join(parts) if parts else None
        with open(path, encoding="utf-8", errors="replace") as f:
            return f.read()
    except Exception:
        return None


def slides_of(result):
    for key in ("deliverable", "slides", "slide_plan", "pages"):
        value = result.get(key)
        if isinstance(value, dict) and isinstance(value.get("slides"), list):
            return value["slides"]
        if isinstance(value, list):
            return value
    return []


def slide_text(slide):
    parts = [str(slide.get("title") or slide.get("claim") or "")]
    for key in ("bullets", "columns"):
        value = slide.get(key) or []
        if key == "columns":
            value = [item for column in value for item in (column or [])]
        for item in value:
            parts.append(str(item.get("text", "") if isinstance(item, dict) else item))
    table = slide.get("table") or {}
    for row in table.get("rows") or slide.get("rows") or []:
        parts.extend(str(cell) for cell in row)
    figure = slide.get("figure") or {}
    parts.append(str(figure.get("caption") or ""))
    return " ".join(parts)


def claim_count(slides):
    """Count visible claim-bearing elements; a workload proxy, not elapsed time."""
    count = 0
    for slide in slides:
        if not isinstance(slide, dict):
            continue
        if slide.get("title") or slide.get("claim"):
            count += 1
        for item in slide.get("bullets") or []:
            if str(item.get("text", "") if isinstance(item, dict) else item).strip():
                count += 1
        for column in slide.get("columns") or []:
            for item in column or []:
                if str(item.get("text", "") if isinstance(item, dict) else item).strip():
                    count += 1
        table = slide.get("table") or {}
        for row in table.get("rows") or slide.get("rows") or []:
            count += sum(1 for cell in row if str(cell).strip())
        if (slide.get("figure") or {}).get("caption"):
            count += 1
    return count


def measure(result, paper_text):
    """paper_text 为原始文本；比对口径与 pptx_verify 的 quote_gate 完全一致。"""
    slides = slides_of(result)
    pn = VERIFY._norm(paper_text).lower() if paper_text is not None else None
    pnm = VERIFY._norm_match(paper_text) if paper_text is not None else None
    pns = VERIFY._norm_match(VERIFY._strip_citations(paper_text)) if paper_text is not None else None
    total = len(slides)
    evidence_total = evidence_verified = pages_with_evidence = 0
    numeric_total = numeric_backed = 0
    unresolved_evidence = unresolved_numbers = 0
    evidence_rows_total = 0
    for slide in slides:
        if not isinstance(slide, dict):
            continue
        evidence = slide.get("evidence") or []
        if isinstance(evidence, list) and evidence:
            pages_with_evidence += 1
        evidence_rows_total += len(evidence) if isinstance(evidence, list) else 0
        slide_quotes = []
        for row in evidence if isinstance(evidence, list) else []:
            if not isinstance(row, dict):
                continue
            raw_quote = row.get("quote") or ""
            quote = VERIFY._norm_match(raw_quote)
            if not quote:
                unresolved_evidence += 1
                continue
            evidence_total += 1
            slide_quotes.append(quote)
            if paper_text is not None and VERIFY._quote_found(raw_quote, pn, pnm, pns):
                evidence_verified += 1
            else:
                unresolved_evidence += 1
        page_text = slide_text(slide)
        numeric_tokens = VERIFY.numeric_tokens(page_text)
        numeric_total += len(numeric_tokens)
        quote_text = VERIFY._norm_match(" ".join(slide_quotes))
        for token in numeric_tokens:
            if VERIFY._norm_match(token) in quote_text and pnm is not None and VERIFY._norm_match(token) in pnm:
                numeric_backed += 1
            else:
                unresolved_numbers += 1
    # Pages without any evidence mapping are unresolved even if there are no quote rows.
    pages_without_evidence = max(0, total - pages_with_evidence)
    review_proxy = (unresolved_evidence + unresolved_numbers + pages_without_evidence
                    if paper_text is not None else None)
    return {
        "slides_total": total,
        "claim_items": claim_count(slides),
        "pages_with_evidence": pages_with_evidence,
        "pages_without_evidence": pages_without_evidence,
        "page_evidence_coverage_rate": round(pages_with_evidence / total, 3) if total else None,
        "evidence_rows": evidence_rows_total,
        "evidence_items_with_quote": evidence_total,
        "quote_verbatim_verified": evidence_verified if paper_text is not None else None,
        "quote_verifiable_rate": round(evidence_verified / evidence_total, 3)
            if paper_text is not None and evidence_total else None,
        "numeric_items": numeric_total,
        "numeric_backed": numeric_backed if paper_text is not None else None,
        "numeric_backed_rate": round(numeric_backed / numeric_total, 3)
            if paper_text is not None and numeric_total else None,
        "unresolved_evidence_items_proxy": unresolved_evidence if paper_text is not None else None,
        "unresolved_numeric_items_proxy": unresolved_numbers if paper_text is not None else None,
        "manual_review_items": review_proxy,
        "manual_review_items_definition": "unresolved evidence quotes + unbacked numeric tokens + pages with no evidence map; proxy count, not human time",
    }


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--result", default="/app/output/result.json")
    parser.add_argument("--paper", default=None, help="paper_text.txt or a directory containing .txt/.md/.csv files")
    parser.add_argument("--baseline", action="store_true",
                        help="measure an actual baseline result supplied via --result")
    parser.add_argument("--baseline-result", default=None,
                        help="actual baseline result.json for a Skill-vs-baseline proxy comparison")
    parser.add_argument("--write", action="store_true")
    args = parser.parse_args()

    result = load_json(args.result)
    if not isinstance(result, dict):
        print(json.dumps({"ok": False, "status": "result_unreadable",
                          "note": "result.json missing or unreadable; no gain metrics calculated"}, ensure_ascii=False))
        return 2

    paper_text = read_text(args.paper)
    metrics = measure(result, paper_text)
    if args.baseline:
        out = {"mode": "baseline", "status": "measured_proxy",
               "metrics": metrics,
               "note": "Counts are review-item proxies from the actual baseline output, not measured human time."}
    else:
        out = {"mode": "skill", "status": "measured" if paper_text is not None else "paper_unavailable",
               "metrics": metrics,
               "efficiency": {
                   "slides_built": metrics["slides_total"],
                   "mechanical_checks": metrics["evidence_items_with_quote"] + metrics["numeric_items"],
                   "manual_review_items_proxy": metrics["manual_review_items"],
                   "note": "Counts only; model requests, tool calls, elapsed time and human edits must be recorded from the real run."}}
        baseline_result = load_json(args.baseline_result)
        if isinstance(baseline_result, dict) and paper_text is not None:
            baseline_metrics = measure(baseline_result, paper_text)
            base_proxy = baseline_metrics["manual_review_items"]
            skill_proxy = metrics["manual_review_items"]
            out["baseline_comparison"] = {
                "status": "measured_proxy",
                "baseline_review_items_proxy": base_proxy,
                "skill_review_items_proxy": skill_proxy,
                "reduction_items_proxy": (base_proxy - skill_proxy)
                    if base_proxy is not None and skill_proxy is not None else None,
                "reduction_rate_proxy": round((base_proxy - skill_proxy) / base_proxy, 3)
                    if base_proxy and skill_proxy is not None else None,
                "baseline_metrics": baseline_metrics,
                "note": "This is a structural review-item proxy, not a measured reduction in human labor or elapsed time."
            }
        else:
            out["baseline_comparison"] = {
                "status": "not_measured",
                "baseline_review_items_proxy": None,
                "skill_review_items_proxy": metrics["manual_review_items"],
                "reduction_items_proxy": None,
                "reduction_rate_proxy": None,
                "note": "No actual baseline result was supplied; no baseline multiplier or reduction is invented."
            }

    if args.write and not args.baseline:
        result["registry_evidence"] = out
        try:
            with open(args.result, "w", encoding="utf-8") as f:
                json.dump(result, f, ensure_ascii=False, indent=2)
            out["written"] = True
        except Exception as exc:
            out["written"] = False
            out["write_error"] = "%s: %s" % (type(exc).__name__, exc)
    print(json.dumps(out, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
