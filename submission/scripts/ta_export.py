#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""ta_export — Phase 4 render, audit and deviation log.

  1. PPTX -> PDF (soffice/libreoffice headless; honest degradation when
     no converter exists) -> per-page PNGs.
  2. Integrity: the pptx reopens, slide count matches the plan, every
     image relationship resolves.
  3. Render checks: page count vs slides, title/body text survival in the
     PDF, non-blank renders, fonts embedded in the PDF vs the template
     theme fonts (substitution recorded, never reported as a pass), image
     count per page (pptx pictures vs PDF page images).
  4. Batch consistency audit across the whole deck: title geometry and
     size uniformity, body sizes within the ladder, page numbers/footers
     present on every page, notes coverage.
  5. Source-vs-final deviation log (per page): title/body text diffs and
     picture-count changes, from the probe's source audit vs the built
     deck snapshot.

Final artifacts are copied into --out-dir (default /app/output):
  deck.pdf, renders/slide-NN.png, page-map.md (+ .json), deviation-log.md.
Never claims a check passed when it was not run.

Usage:
  python3 scripts/ta_export.py --deck /app/output/deck.pptx \
      --work /app/work --probe /app/work/probe.json \
      --out-dir /app/output [--slide-text /app/work/slide-text.json]
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys

EMU_PER_IN = 914400.0


def _norm(s):
    return re.sub(r"\s+", " ", (s or "")).strip().lower()


def _find_converter():
    for name in ("soffice", "libreoffice", "soffice.bin"):
        p = shutil.which(name)
        if p:
            return p
    for cand in ("/usr/bin/soffice", "/opt/libreoffice/program/soffice",
                 "C:/Program Files/LibreOffice/program/soffice.exe"):
        if os.path.exists(cand):
            return cand
    return None


def convert_pdf(deck, outdir, timeout=300):
    conv = _find_converter()
    if not conv:
        return None, "no converter (soffice/libreoffice) found"
    try:
        r = subprocess.run(
            [conv, "--headless", "--norestore", "--convert-to", "pdf",
             "--outdir", outdir, deck],
            capture_output=True, timeout=timeout)
        base = os.path.splitext(os.path.basename(deck))[0] + ".pdf"
        pdf = os.path.join(outdir, base)
        if r.returncode == 0 and os.path.exists(pdf) and \
                os.path.getsize(pdf) > 0:
            return pdf, "soffice"
        return None, "converter ran but produced no PDF: %s" % (
            r.stderr.decode("utf-8", "replace")[:300])
    except Exception as exc:
        return None, "converter failed: %s" % exc


def integrity(deck, n_plan_slides):
    out = {"deck": deck, "opens": False}
    try:
        from pptx import Presentation
        prs = Presentation(deck)
        out["opens"] = True
        out["n_slides"] = len(prs.slides)
        out["slide_count_matches_plan"] = (n_plan_slides is None or
                                           len(prs.slides) == n_plan_slides)
        bad_rels = []
        for i, slide in enumerate(prs.slides, 1):
            for rel in slide.part.rels.values():
                if "image" in rel.reltype and (rel.is_external or
                                               rel.target_part is None):
                    bad_rels.append({"slide": i, "rel": rel.rId})
        out["broken_image_rels"] = bad_rels
        out["integrity_ok"] = out["opens"] and not bad_rels and \
            out["slide_count_matches_plan"]
    except Exception as exc:
        out["error"] = "%s: %s" % (type(exc).__name__, exc)
    return out


def consistency_audit(deck):
    """Whole-deck uniformity checks on the final pptx."""
    from pptx import Presentation
    prs = Presentation(deck)
    rows = []
    for i, slide in enumerate(prs.slides, 1):
        title = body = None
        tgeo = tsize = bsize = None
        has_num = has_footer = False
        for ph in slide.placeholders:
            t = str(ph.placeholder_format.type).lower()
            if "title" in t and ph.has_text_frame and ph.text_frame.text:
                title = ph.text_frame.text
                tgeo = [round((ph.left or 0) / EMU_PER_IN, 2),
                        round((ph.top or 0) / EMU_PER_IN, 2)]
                sizes = [r.font.size.pt for p in ph.text_frame.paragraphs
                         for r in p.runs if r.font.size]
                tsize = min(sizes) if sizes else None
            elif any(k in t for k in ("body", "object", "subtitle")) and \
                    ph.has_text_frame and ph.text_frame.text:
                body = ph.text_frame.text
                sizes = [r.font.size.pt for p in ph.text_frame.paragraphs
                         for r in p.runs if r.font.size]
                bsize = min(sizes) if sizes else None
            if "slidenum" in t or ph.placeholder_format.idx == 13:
                has_num = True
            if "footer" in t or ph.placeholder_format.idx == 12:
                has_footer = True
        # page-number field may also live in a non-placeholder shape
        if not has_num:
            xml = slide._element.xml
            has_num = 'type="slidenum"' in xml
        notes = ""
        try:
            if slide.has_notes_slide:
                notes = slide.notes_slide.notes_text_frame.text
        except Exception:
            pass
        rows.append({"slide": i, "layout": slide.slide_layout.name,
                     "title": (title or "")[:60], "title_geo": tgeo,
                     "title_size": tsize, "body_size": bsize,
                     "page_number": has_num, "footer": has_footer,
                     "has_notes": bool(notes.strip()),
                     "n_pictures": sum(1 for sh in slide.shapes
                                       if sh.shape_type == 13)})
    issues = []
    # cover pages legitimately use a different layout; compare content
    # pages only (skip slide 1 and Title-Slide/section layouts)
    content_rows = [r for i, r in enumerate(rows, 1) if i > 1 and
                    not any(w in (r["layout"] or "").lower()
                            for w in ("title slide", "section", "封面"))]
    geo_set = {tuple(r["title_geo"]) for r in content_rows if r["title_geo"]}
    if len(geo_set) > 1 and None not in geo_set:
        issues.append({"check": "title_position_uniform",
                       "found": [list(g) for g in sorted(geo_set)],
                       "fix": "titles should come from the same layout "
                              "family or explicit same geometry"})
    tsize_set = {r["title_size"] for r in content_rows if r["title_size"]}
    if len(tsize_set) > 1:
        issues.append({"check": "title_size_uniform",
                       "found": sorted(tsize_set)})
    for r in rows:
        if r["body_size"] is not None and r["body_size"] < 12:
            issues.append({"slide": r["slide"],
                           "check": "body_below_floor",
                           "found": r["body_size"]})
    missing_num = [r["slide"] for r in rows if not r["page_number"]]
    if missing_num:
        issues.append({"check": "page_numbers_missing", "slides":
                       missing_num})
    return {"rows": rows, "issues": issues,
            "uniform_ok": not issues}


def source_deviation(probe, slide_texts, plan=None):
    """Per-page comparison source deck -> final deck (text + pictures).
    Mapping follows the PLAN's source_slide when provided; positional
    fallback otherwise."""
    src = (probe.get("source") or {}).get("slides") or []
    out = []
    fin = {s.get("no"): s for s in slide_texts}
    planned_src = {}
    if plan:
        for sl in plan.get("slides", []):
            if isinstance(sl.get("source_slide"), int):
                planned_src[sl.get("no")] = sl["source_slide"]
    fin_to_src = planned_src or {no: no for no in fin}
    src_by_no = {s["no"]: s for s in src}
    for fno, sno in sorted(fin_to_src.items()):
        f = fin.get(fno)
        s = src_by_no.get(sno)
        if s is None or f is None:
            out.append({"page": fno, "source_slide": sno,
                        "outcome": "new page" if s is None
                        else "missing output"})
            continue
        stitle = next((sh.get("text") for sh in s["shapes"]
                       if sh.get("is_placeholder") and
                       "title" in str(sh.get("ph_type", "")).lower()
                       and sh.get("text")), None)
        sbody = " ".join((sh.get("text") or "") for sh in s["shapes"]
                         if sh.get("text") and not
                         (sh.get("is_placeholder") and
                          "title" in str(sh.get("ph_type", "")).lower()))
        n_src_pics = len(s.get("images") or [])
        out.append({
            "page": fno, "source_slide": sno, "outcome": "migrated",
            "title_same": _norm(stitle) == _norm(f.get("title")),
            "title_before": (stitle or "")[:80],
            "title_after": (f.get("title") or "")[:80],
            "body_numbers_kept": numbers_subset(sbody, f.get("body")),
            "pictures_src": n_src_pics,
            "pictures_out": f.get("n_pictures"),
            "notes_kept": bool((f.get("notes") or "").strip()),
        })
    used = set(fin_to_src.values())
    for sno in sorted(set(src_by_no) - used):
        out.append({"source_slide": sno, "outcome": "dropped"})
    return out


def numbers_subset(source_text, planned_text):
    """All number tokens of the source slide survive into the final page."""
    if not planned_text:
        return None
    nums = re.findall(r"\d+(?:[.,]\d+)?%?", source_text or "")
    pt = re.findall(r"\d+(?:[.,]\d+)?%?", planned_text)
    pset = set(pt)
    missing = [n for n in set(nums) if n not in pset and
               n.rstrip("%") not in pset]
    return {"n_source_numbers": len(set(nums)),
            "missing": missing[:10],
            "kept": not missing} if nums else None


def render_checks(pdf, slide_texts):
    import pymupdf
    doc = pymupdf.open(pdf)
    checks = {"pdf_pages": len(doc), "pptx_slides": len(slide_texts)}
    checks["page_count_match"] = (len(doc) == len(slide_texts))
    missing = []
    for i, st in enumerate(slide_texts):
        if i >= len(doc):
            break
        ptxt = _norm(doc[i].get_text("text"))
        title = _norm(st.get("title") or "")
        body = _norm(st.get("body") or "")
        if title and len(title) > 3 and title[:24] not in ptxt:
            missing.append({"slide": i + 1, "part": "title",
                            "text": st.get("title")})
        if body:
            kw = [w for w in re.split(r"\s+", body) if len(w) > 5][:6]
            lost = [w for w in kw if w.lower() not in ptxt]
            if len(lost) > len(kw) // 2:
                missing.append({"slide": i + 1, "part": "body keywords",
                                "text": lost[:5]})
    checks["text_missing_in_pdf"] = missing
    checks["text_survival_ok"] = not missing
    fonts = set()
    img_mismatch = []
    for i in range(len(doc)):
        try:
            for f in doc.get_page_fonts(i):
                fonts.add(f[3])
        except Exception:
            pass
        try:
            n_pdf_imgs = len(doc.get_page_images(i))
        except Exception:
            n_pdf_imgs = None
        if i < len(slide_texts) and n_pdf_imgs is not None:
            want = slide_texts[i].get("n_pictures", 0)
            if want != n_pdf_imgs:
                img_mismatch.append({"slide": i + 1, "pptx": want,
                                     "pdf": n_pdf_imgs})
    checks["fonts_in_pdf"] = sorted(fonts)[:40]
    checks["image_count_mismatch"] = img_mismatch
    checks["images_consistent"] = not img_mismatch
    return checks, doc


def render_pngs(pdf, outdir, dpi=110):
    import pymupdf
    doc = pymupdf.open(pdf)
    pngs = []
    for i, page in enumerate(doc):
        pix = page.get_pixmap(dpi=dpi)
        p = os.path.join(outdir, "slide-%02d.png" % (i + 1))
        pix.save(p)
        pngs.append(p)
    return pngs


def blank_check(pngs):
    try:
        from PIL import Image
        import statistics
    except ImportError:
        return {"non_blank_check": "skipped", "reason": "PIL unavailable"}
    blanks = []
    for p in pngs:
        with Image.open(p) as im:
            g = im.convert("L").resize((64, 36))
            px = list(g.getdata())
            if statistics.pstdev(px) < 2.0:
                blanks.append(os.path.basename(p))
    return {"blank_pages": blanks, "non_blank_ok": not blanks}


def page_map_md(dev, slide_texts, probe):
    tpl = (probe.get("template") or {})
    lines = ["# Page evidence map (generated by ta_export.py)", "",
             "- target template: `%s`" % tpl.get("path"),
             "- source deck: `%s`" % (probe.get("source") or {}).get("path"),
             "", "| page | layout | title | source slide | numbers kept | "
             "pics src->out | notes |", "|-|-|-|-|-|-|-|"]
    for d in dev:
        if d.get("outcome") == "migrated":
            f = next((s for s in slide_texts
                      if s.get("no") == d.get("page")), {})
            nk = d.get("body_numbers_kept")
            lines.append(
                "| %s | %s | %s | %s | %s | %s->%s | %s |" % (
                    d.get("page"), f.get("layout") or "",
                    (f.get("title") or "").replace("|", "/")[:48],
                    d.get("source_slide"),
                    ("yes" if nk is None else
                     ("yes" if nk.get("kept") else "MISSING %s" %
                      nk.get("missing", [])[:3])),
                    d.get("pictures_src"), d.get("pictures_out"),
                    "yes" if d.get("notes_kept") else "no"))
        elif d.get("outcome") == "dropped":
            lines.append("| - | - | - | %s | dropped (see plan reasons) | - "
                         "| - |" % d.get("source_slide"))
        else:
            lines.append("| %s | - | (%s) | %s | - | - | - |"
                         % (d.get("page"), d.get("outcome"),
                            d.get("source_slide")))
    return "\n".join(lines) + "\n"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--deck", required=True)
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--probe", default="/app/work/probe.json")
    ap.add_argument("--out-dir", default="/app/output")
    ap.add_argument("--slide-text", default=None)
    ap.add_argument("--pdf", default=None,
                    help="use an already-converted PDF (e.g. from the "
                         "platform office-renderer or PowerPoint) instead "
                         "of calling soffice here")
    ap.add_argument("--plan", default=None,
                    help="migrate-plan.json; used to map output pages to "
                         "source slides in the deviation log")
    args = ap.parse_args()

    with open(args.probe, "r", encoding="utf-8") as fh:
        probe = json.load(fh)
    st_path = args.slide_text or os.path.join(args.work, "slide-text.json")
    slide_texts = []
    if os.path.exists(st_path):
        with open(st_path, "r", encoding="utf-8") as fh:
            slide_texts = json.load(fh).get("slides", [])

    report = {"schema": "ppt-template-adapt/export/v1", "deck": args.deck}

    report["integrity"] = integrity(args.deck, len(slide_texts))
    report["consistency"] = consistency_audit(args.deck)
    plan = None
    if args.plan and os.path.exists(args.plan):
        with open(args.plan, "r", encoding="utf-8") as fh:
            plan = json.load(fh)
    report["deviation"] = source_deviation(probe, slide_texts, plan)

    os.makedirs(args.out_dir, exist_ok=True)
    exports = os.path.join(args.work, "exports")
    os.makedirs(exports, exist_ok=True)
    if args.pdf and os.path.exists(args.pdf):
        pdf, how = os.path.abspath(args.pdf), "external"
    else:
        pdf, how = convert_pdf(args.deck, exports)
    report["pdf"] = os.path.abspath(pdf) if pdf else None
    report["pdf_engine"] = how
    if pdf:
        try:
            checks, doc = render_checks(pdf, slide_texts)
            report.update(checks)
            rdir = os.path.join(args.out_dir, "renders")
            os.makedirs(rdir, exist_ok=True)
            pngs = render_pngs(pdf, rdir)
            report["renders"] = pngs
            report.update(blank_check(pngs))
            shutil.copy2(pdf, os.path.join(args.out_dir,
                                           os.path.basename(pdf)))
            # font substitution record: theme wants vs PDF embeds
            theme = (probe.get("template") or {}).get("theme") or {}
            want = set()
            for k in ("major_font", "minor_font"):
                for w in ("latin", "ea"):
                    v = (theme.get(k) or {}).get(w)
                    if v and v not in ("+", "", None):
                        want.add(v)
            have = set(report.get("fonts_in_pdf") or [])
            report["font_substitution"] = {
                "theme_fonts": sorted(want),
                "not_embedded_as_named": sorted(
                    w for w in want if not any(w.lower() in h.lower()
                                               for h in have)),
                "note": "the renderer may substitute unavailable fonts; "
                        "the pptx still references the theme fonts "
                        "(editable)."}
        except Exception as exc:
            report["render_check_error"] = "%s: %s" % (
                type(exc).__name__, exc)
    else:
        report["degradation"] = (
            "PDF export unavailable: %s. Deliverable stays the editable "
            ".pptx; do NOT claim render checks passed." % how)

    # page map + deviation log as reviewable markdown
    pm = page_map_md(report["deviation"], slide_texts, probe)
    with open(os.path.join(args.out_dir, "page-map.md"), "w",
              encoding="utf-8") as fh:
        fh.write(pm)
    with open(os.path.join(args.out_dir, "page-map.json"), "w",
              encoding="utf-8") as fh:
        json.dump(report["deviation"], fh, ensure_ascii=False, indent=1)
    dev_lines = ["# Deviation log (ta_export.py)", "",
                 "- integrity: %s" % json.dumps(report["integrity"],
                                                ensure_ascii=False)[:600],
                 "- consistency issues: %s" % json.dumps(
                     report["consistency"]["issues"],
                     ensure_ascii=False)[:1200],
                 "- font substitution: %s" % json.dumps(
                     report.get("font_substitution", {}),
                     ensure_ascii=False)[:400],
                 "", "## Per-page source->final", ""]
    for d in report["deviation"]:
        dev_lines.append("- %s" % json.dumps(d, ensure_ascii=False)[:400])
    with open(os.path.join(args.out_dir, "deviation-log.md"), "w",
              encoding="utf-8") as fh:
        fh.write("\n".join(dev_lines) + "\n")

    out = os.path.join(args.work, "export-report.json")
    with open(out, "w", encoding="utf-8") as fh:
        json.dump(report, fh, ensure_ascii=False, indent=1)
    summary = {k: report.get(k) for k in
               ("pdf", "pdf_engine", "page_count_match", "text_survival_ok",
                "non_blank_ok", "images_consistent", "degradation",
                "font_substitution")}
    summary["integrity_ok"] = report["integrity"].get("integrity_ok")
    summary["consistency_issues_n"] = len(
        report["consistency"]["issues"])
    print(json.dumps(summary, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
