#!/usr/bin/env python3
"""Render an editable PPTX to PDF and per-slide PNGs with honest fallbacks.

Order: office-renderer CLI (when installed) -> LibreOffice -> PowerPoint COM.
PNG order: pdftoppm -> mutool -> Ghostscript -> PyMuPDF.
Existing outputs are removed before each run so stale previews cannot pass.
"""
import argparse
import glob
import json
import os
import shutil
import subprocess
import sys


def which_any(names):
    for name in names:
        found = shutil.which(name)
        if found:
            return found
    return None


def _remove_if_exists(path):
    try:
        if os.path.isfile(path):
            os.remove(path)
    except OSError:
        pass


def _is_nonempty_file(path):
    return os.path.isfile(path) and os.path.getsize(path) > 0


def platform_renderer_pdf(pptx, outdir):
    tool = which_any(["office-renderer", "office_renderer", "office2pdf"])
    if not tool:
        return None, "no office-renderer CLI detected"
    stem = os.path.splitext(os.path.basename(pptx))[0]
    target = os.path.join(outdir, stem + ".pdf")
    _remove_if_exists(target)
    attempts = [
        [tool, os.path.abspath(pptx), "--out", target],
        [tool, os.path.abspath(pptx), "--outdir", outdir],
    ]
    notes = []
    for cmd in attempts:
        try:
            proc = subprocess.run(cmd, capture_output=True, timeout=180, text=True)
            candidate = target
            if not _is_nonempty_file(candidate):
                # Some implementations emit <input-stem>.pdf in the requested outdir.
                candidate = os.path.join(outdir, stem + ".pdf")
            if _is_nonempty_file(candidate):
                return candidate, "%s produced PDF (rc=%s)" % (os.path.basename(tool), proc.returncode)
            notes.append("rc=%s stderr=%s" % (proc.returncode, (proc.stderr or "")[:160]))
        except Exception as exc:
            notes.append("%s: %s" % (type(exc).__name__, str(exc)[:160]))
    return None, "; ".join(notes) or "office-renderer produced no PDF"


def soffice_pdf(pptx, outdir):
    tool = which_any(["soffice", "libreoffice", "loffice"])
    if not tool:
        for candidate in (r"C:\\Program Files\\LibreOffice\\program\\soffice.exe",
                          r"C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe",
                          "/usr/bin/soffice", "/usr/local/bin/soffice", "/opt/libreoffice/program/soffice"):
            if os.path.isfile(candidate):
                tool = candidate
                break
    if not tool:
        return None, "no LibreOffice binary"
    pdf = os.path.join(outdir, os.path.splitext(os.path.basename(pptx))[0] + ".pdf")
    _remove_if_exists(pdf)
    try:
        proc = subprocess.run([tool, "--headless", "--norestore", "--convert-to", "pdf",
                               "--outdir", outdir, os.path.abspath(pptx)],
                              capture_output=True, timeout=180, text=True)
        if _is_nonempty_file(pdf):
            return pdf, "LibreOffice produced PDF (rc=%s)" % proc.returncode
        return None, "LibreOffice rc=%s stderr=%s" % (proc.returncode, (proc.stderr or "")[:300])
    except Exception as exc:
        return None, "LibreOffice failed: %s: %s" % (type(exc).__name__, exc)


def _valid_png(path):
    try:
        with open(path, "rb") as f:
            return f.read(8) == b"\x89PNG\r\n\x1a\n" and os.path.getsize(path) > 24
    except OSError:
        return False


def pngs_from_pdf(pdf, outdir, stem, dpi=120):
    base = os.path.join(outdir, stem)
    for old in glob.glob(base + "*.png"):
        _remove_if_exists(old)

    tool = which_any(["pdftoppm", "mutool", "gs"])
    if tool:
        name = os.path.basename(tool)
        try:
            if name == "pdftoppm":
                proc = subprocess.run([tool, "-png", "-r", str(dpi), pdf, base],
                                      capture_output=True, timeout=180)
            elif name == "mutool":
                proc = subprocess.run([tool, "draw", "-o", base + "-page%d.png", "-r", str(dpi), pdf],
                                      capture_output=True, timeout=180)
            else:
                proc = subprocess.run([tool, "-sDEVICE=png16m", "-r%d" % dpi, "-o",
                                       base + "-page-%03d.png", pdf],
                                      capture_output=True, timeout=180)
            pngs = sorted(p for p in glob.glob(base + "*.png") if _valid_png(p))
            if proc.returncode == 0 and pngs:
                return pngs, name, "rc=0"
            tool_note = "rc=%s stderr=%s" % (proc.returncode, (proc.stderr or b"").decode("utf-8", "replace")[:200])
        except Exception as exc:
            tool_note = "%s: %s" % (type(exc).__name__, str(exc)[:200])
    else:
        tool_note = "no pdftoppm/mutool/gs binary"

    try:
        import fitz
        doc = fitz.open(pdf)
        pngs = []
        for i, page in enumerate(doc, 1):
            path = os.path.join(outdir, "%s-%02d.png" % (stem, i))
            page.get_pixmap(dpi=dpi, alpha=False).save(path)
            if _valid_png(path):
                pngs.append(path)
        if pngs:
            return pngs, "pymupdf", tool_note
    except Exception as exc:
        tool_note += "; pymupdf: %s: %s" % (type(exc).__name__, str(exc)[:160])
    return [], None, tool_note


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("pptx")
    parser.add_argument("--outdir", default=None)
    parser.add_argument("--log", default=None)
    parser.add_argument("--dpi", type=int, default=120)
    args = parser.parse_args()
    if not os.path.isfile(args.pptx):
        print(json.dumps({"status": "input_not_found", "pptx": args.pptx}, ensure_ascii=False))
        return 4
    if args.dpi < 36 or args.dpi > 600:
        print(json.dumps({"status": "invalid_dpi", "dpi": args.dpi}, ensure_ascii=False))
        return 2

    outdir = args.outdir or (os.path.splitext(args.pptx)[0] + "_previews")
    os.makedirs(outdir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(args.pptx))[0]
    log = {"pptx": os.path.abspath(args.pptx), "outdir": os.path.abspath(outdir),
           "dpi": args.dpi, "steps": [], "status": None}

    pdf, note = platform_renderer_pdf(args.pptx, outdir)
    log["steps"].append({"step": "pdf", "tool": "office-renderer", "ok": bool(pdf), "note": note})
    if not pdf:
        pdf, note = soffice_pdf(args.pptx, outdir)
        log["steps"].append({"step": "pdf", "tool": "libreoffice", "ok": bool(pdf), "note": note})
    if not pdf:
        try:
            import win32com.client  # type: ignore
            # PowerPoint 的 SaveAs 不接受相对路径（会抛 com_error 0x800A03EC 族），
            # 因此输出与输入都必须转成绝对路径，否则 --outdir 用相对路径时预览必然失败。
            out_pdf = os.path.abspath(os.path.join(outdir, stem + ".pdf"))
            _remove_if_exists(out_pdf)
            app = win32com.client.Dispatch("PowerPoint.Application")
            try:
                app.DisplayAlerts = 0
            except Exception:
                pass
            presentation = app.Presentations.Open(os.path.abspath(args.pptx), ReadOnly=1, WithWindow=0)
            try:
                presentation.SaveAs(out_pdf, 32)
            finally:
                presentation.Close()
            pdf = out_pdf if _is_nonempty_file(out_pdf) else None
            log["steps"].append({"step": "pdf", "tool": "powerpoint-com", "ok": bool(pdf),
                                 "note": "Saved %s" % out_pdf if pdf else "SaveAs produced no file"})
        except Exception as exc:
            log["steps"].append({"step": "pdf", "tool": "powerpoint-com", "ok": False,
                                 "note": "%s: %s" % (type(exc).__name__, str(exc)[:200])})

    pngs, png_tool, png_note = [], None, "PDF not available"
    if pdf:
        pngs, png_tool, png_note = pngs_from_pdf(pdf, outdir, stem, args.dpi)
        log["steps"].append({"step": "png", "tool": png_tool or "none", "ok": bool(pngs),
                             "count": len(pngs), "note": png_note})

    if pdf and pngs:
        status, code = "ok", 0
    elif pdf:
        status, code = "pdf_only_no_png", 2
    else:
        status, code = "no_renderer", 3
    result = {"pdf": pdf, "pngs": pngs, "png_tool": png_tool,
              "pdf_bytes": os.path.getsize(pdf) if pdf and os.path.isfile(pdf) else 0,
              "png_count": len(pngs)}
    log["status"], log["result"] = status, result
    log_path = args.log or os.path.join(outdir, "render_log.json")
    with open(log_path, "w", encoding="utf-8") as f:
        json.dump(log, f, ensure_ascii=False, indent=2)
    print(json.dumps({"status": status, "pdf": pdf, "pngs": len(pngs), "log": log_path}, ensure_ascii=False))
    return code


if __name__ == "__main__":
    sys.exit(main())
