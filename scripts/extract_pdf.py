#!/usr/bin/env python3
"""Extract searchable text and reusable figure assets from a research PDF.

Outputs under --outdir:
  paper_text.txt          page-anchored text (always written on successful extraction)
  figures/                embedded raster figures and optional page renders
  manifest.json           extraction status, page metadata and figure provenance

Order: PyMuPDF -> pdftotext. If neither works, fail explicitly; never reuse stale
outputs from a previous run.
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys

MIN_SIZE_DEFAULT = 180
FIGURE_MENTION = re.compile(r"(Fig(?:ure)?\.?\s*\d|图\s*\d|Table\s*\d|表\s*\d)", re.I)


def _write_text(path, text):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8", newline="\n") as f:
        f.write(text)
    os.replace(tmp, path)


def _clean_outputs(outdir):
    for name in ("paper_text.txt", "manifest.json"):
        path = os.path.join(outdir, name)
        if os.path.isfile(path):
            os.remove(path)
    figures = os.path.join(outdir, "figures")
    if os.path.isdir(figures):
        shutil.rmtree(figures)
    os.makedirs(figures, exist_ok=True)


def extract_with_fitz(pdf, outdir, min_size=MIN_SIZE_DEFAULT, page_render=False, dpi=150):
    import fitz

    doc = fitz.open(pdf)
    text_parts = []
    manifest_pages = []
    figures_dir = os.path.join(outdir, "figures")
    os.makedirs(figures_dir, exist_ok=True)
    fig_count = 0

    for pno, page in enumerate(doc, start=1):
        page_text = page.get_text("text") or ""
        text_parts.extend(["===== PAGE %d =====" % pno, page_text])
        imgs = []
        for i, info in enumerate(page.get_images(full=True), start=1):
            xref = info[0]
            try:
                pix = fitz.Pixmap(doc, xref)
                if pix.width < min_size or pix.height < min_size:
                    continue
                if pix.n - pix.alpha > 3:
                    pix = fitz.Pixmap(fitz.csRGB, pix)
                fname = "fig_p%d_%d.png" % (pno, i)
                pix.save(os.path.join(figures_dir, fname))
                fig_count += 1
                imgs.append({"file": "figures/" + fname, "w": pix.width,
                             "h": pix.height, "page": pno, "figure_mode": "embedded"})
            except Exception as exc:
                # One malformed image must not discard page text or other figures.
                imgs.append({"page": pno, "source_xref": xref,
                             "figure_mode": "embedded_unavailable",
                             "warning": "%s: %s" % (type(exc).__name__, str(exc)[:160])})

        # Vector-only/cropped figures and scanned pages need a page image because
        # get_images() cannot expose their visual content as a standalone raster.
        should_render = page_render and not any(x.get("figure_mode") == "embedded" for x in imgs)
        if should_render and (FIGURE_MENTION.search(page_text) or len(page_text.strip()) < 40):
            try:
                pix = page.get_pixmap(dpi=dpi, alpha=False)
                fname = "page_p%d.png" % pno
                pix.save(os.path.join(figures_dir, fname))
                fig_count += 1
                imgs.append({"file": "figures/" + fname, "w": pix.width,
                             "h": pix.height, "page": pno, "figure_mode": "page_render"})
            except Exception as exc:
                imgs.append({"page": pno, "figure_mode": "page_render_failed",
                             "warning": "%s: %s" % (type(exc).__name__, str(exc)[:160])})

        imgs.sort(key=lambda d: -(d.get("w", 0) * d.get("h", 0)))
        manifest_pages.append({"page": pno, "chars": len(page_text), "images": imgs})

    text_path = os.path.join(outdir, "paper_text.txt")
    _write_text(text_path, "\n".join(text_parts))
    scanned = bool(doc.page_count) and all(p["chars"] < 40 for p in manifest_pages)
    return {"tool": "pymupdf", "pages": doc.page_count, "text_file": "paper_text.txt",
            "text_chars": sum(p["chars"] for p in manifest_pages),
            "pages_meta": manifest_pages, "figures_total": fig_count,
            "scanned": scanned, "page_render_enabled": bool(page_render)}



def _render_pages_with_cli(pdf, figures_dir, page_meta, page_texts, dpi):
    targets = [i + 1 for i, text in enumerate(page_texts)
               if FIGURE_MENTION.search(text or "") or len((text or "").strip()) < 40]
    if not targets:
        return {"rendered": 0, "note": "no figure-mentioned or low-text pages selected"}
    tool = shutil.which("pdftoppm") or shutil.which("mutool") or shutil.which("gs")
    if not tool:
        return {"rendered": 0, "note": "no pdftoppm/mutool/gs page renderer available"}
    tmpdir = os.path.join(figures_dir, "_page_render_tmp")
    if os.path.isdir(tmpdir):
        shutil.rmtree(tmpdir)
    os.makedirs(tmpdir, exist_ok=True)
    prefix = os.path.join(tmpdir, "render")
    name = os.path.basename(tool)
    try:
        if name == "pdftoppm":
            proc = subprocess.run([tool, "-png", "-r", str(dpi), pdf, prefix],
                                  capture_output=True, timeout=300)
        elif name == "mutool":
            proc = subprocess.run([tool, "draw", "-o", prefix + "-%d.png", "-r", str(dpi), pdf],
                                  capture_output=True, timeout=300)
        else:
            proc = subprocess.run([tool, "-sDEVICE=png16m", "-r%d" % dpi, "-o",
                                   prefix + "-%03d.png", pdf],
                                  capture_output=True, timeout=300)
        if proc.returncode != 0:
            return {"rendered": 0, "note": "%s failed rc=%s: %s" %
                    (name, proc.returncode, (proc.stderr or b"").decode("utf-8", "replace")[:200])}
        rendered = 0
        for path in sorted(os.path.join(tmpdir, n) for n in os.listdir(tmpdir) if n.lower().endswith(".png")):
            match = re.search(r"-(\d+)\.png$", path)
            if not match:
                continue
            page_no = int(match.group(1))
            if page_no not in targets:
                continue
            with open(path, "rb") as f:
                if f.read(8) != b"\x89PNG\r\n\x1a\n":
                    continue
            dest_name = "page_p%d.png" % page_no
            dest_path = os.path.join(figures_dir, dest_name)
            shutil.copy2(path, dest_path)
            meta = page_meta[page_no - 1]
            meta.setdefault("images", []).append({"file": "figures/" + dest_name,
                "page": page_no, "figure_mode": "page_render_cli", "renderer": name})
            rendered += 1
        return {"rendered": rendered, "renderer": name,
                "note": None if rendered else "renderer produced no selected page PNGs"}
    except Exception as exc:
        return {"rendered": 0, "note": "%s: %s" % (type(exc).__name__, str(exc)[:200])}
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


def extract_with_pdftotext(pdf, outdir, page_render=False, dpi=150):
    executable = shutil.which("pdftotext")
    if not executable:
        return None
    raw_path = os.path.join(outdir, "paper_text.raw.tmp")
    try:
        proc = subprocess.run([executable, "-layout", pdf, raw_path],
                              capture_output=True, timeout=120)
        if proc.returncode != 0 or not os.path.isfile(raw_path):
            stderr = (proc.stderr or b"").decode("utf-8", "replace")
            raise RuntimeError("pdftotext rc=%s%s" % (
                proc.returncode, (": " + stderr[:200]) if stderr else ""))
        with open(raw_path, "r", encoding="utf-8", errors="replace") as f:
            raw = f.read()
    finally:
        if os.path.exists(raw_path):
            os.remove(raw_path)

    pages = raw.split("\f")
    # pdftotext commonly appends one terminal form-feed; it is not a real page.
    if pages and not pages[-1].strip():
        pages.pop()
    anchored = []
    page_meta = []
    for page_no, page_text in enumerate(pages, start=1):
        anchored.extend(["===== PAGE %d =====" % page_no, page_text])
        page_meta.append({"page": page_no, "chars": len(page_text), "images": []})
    _write_text(os.path.join(outdir, "paper_text.txt"), "\n".join(anchored))
    text_chars = sum(p["chars"] for p in page_meta)
    render_meta = {"rendered": 0, "note": "page rendering not requested"}
    if page_render:
        render_meta = _render_pages_with_cli(pdf, os.path.join(outdir, "figures"),
                                            page_meta, pages, dpi)
    figures_total = sum(1 for row in page_meta for image in row.get("images", [])
                        if image.get("figure_mode") == "page_render_cli")
    return {"tool": "pdftotext", "pages": len(page_meta), "text_file": "paper_text.txt",
            "text_chars": text_chars, "pages_meta": page_meta, "figures_total": figures_total,
            "scanned": bool(page_meta) and all(p["chars"] < 40 for p in page_meta),
            "page_render_enabled": bool(page_render),
            "page_render": render_meta,
            "note": "pdftotext extracts text only; page images are generated only when a CLI page renderer is available."}


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("pdf")
    parser.add_argument("--outdir", default="extracted")
    parser.add_argument("--min-size", type=int, default=MIN_SIZE_DEFAULT)
    parser.add_argument("--page-render", action="store_true",
                        help="render figure-mentioned/vector-only or scanned pages as PNGs")
    parser.add_argument("--dpi", type=int, default=150)
    args = parser.parse_args()

    if not os.path.isfile(args.pdf):
        print(json.dumps({"ok": False, "error": "input_pdf_not_found", "path": args.pdf}, ensure_ascii=False))
        return 4
    if args.min_size < 1 or args.dpi < 36 or args.dpi > 600:
        print(json.dumps({"ok": False, "error": "invalid_min_size_or_dpi"}, ensure_ascii=False))
        return 2

    os.makedirs(args.outdir, exist_ok=True)
    _clean_outputs(args.outdir)
    meta, errors = None, []
    try:
        meta = extract_with_fitz(args.pdf, args.outdir, args.min_size, args.page_render, args.dpi)
    except Exception as exc:
        errors.append("pymupdf: %s: %s" % (type(exc).__name__, exc))
    if meta is None:
        try:
            meta = extract_with_pdftotext(args.pdf, args.outdir, args.page_render, args.dpi)
        except Exception as exc:
            errors.append("pdftotext: %s: %s" % (type(exc).__name__, exc))
    if meta is None:
        err_text = " ".join(errors or []).lower()
        if "password" in err_text or "encrypted" in err_text:
            payload = {"ok": False, "error": "encrypted_or_password_protected_pdf",
                       "note": "无法提取文本；若论文 PDF 已加密，请提供密码或已解锁版本，"
                               "不得跳过文本提取或宣称已完成核对",
                       "errors": errors or ["no_extractor_available"]}
        else:
            payload = {"ok": False, "errors": errors or ["no_extractor_available"]}
        with open(os.path.join(args.outdir, "manifest.json"), "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
        print(json.dumps(payload, ensure_ascii=False))
        return 4

    payload = {"ok": True, **meta, "fallback_errors": errors}
    with open(os.path.join(args.outdir, "manifest.json"), "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    if not os.path.isfile(os.path.join(args.outdir, "paper_text.txt")):
        print(json.dumps({"ok": False, "error": "text_output_missing_after_extraction"}, ensure_ascii=False))
        return 5
    print(json.dumps({"ok": True, "tool": meta["tool"], "pages": meta["pages"],
                      "text_chars": meta["text_chars"], "figures": meta["figures_total"],
                      "scanned": meta["scanned"], "outdir": args.outdir}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
