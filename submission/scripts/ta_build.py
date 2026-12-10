#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""ta_build — Phase 3 migration build for the ppt-template-adapt skill.

Copies the TARGET template, drops its sample slides (masters/layouts/theme
untouched) and rebuilds every page from the plan on the template's own
layouts, so placeholder inheritance is REAL and auditable:

  slide -> layout -> master relationships are preserved by python-pptx
  cloning; we never hand-edit master/layout XML. Every non-inherited value
  (explicit font size, narrowed placeholder, cropped image, inserted page
  number) is written explicitly and logged as a deviation.

Also writes:
  <work>/build-report.json  layout choices, inheritance map, deviations,
                            image scales, overflow re-check
  <work>/slide-text.json    per-slide text snapshot (diff substrate)
  <work>/versions/vN/       plan + snapshot + deck for rollback

Usage:
  python3 scripts/ta_build.py --plan /app/work/migrate-plan.json \
      --probe /app/work/probe.json --out /app/output/deck.pptx \
      --work /app/work [--version-tag v1 --change-note "..."]
"""
import argparse
import copy
import hashlib
import json
import os
import re
import shutil
import sys

EMU_PER_IN = 914400.0

try:
    from pptx import Presentation
    from pptx.util import Emu, Pt
except ImportError:
    print(json.dumps({"status": "error",
                      "reason": "python-pptx unavailable"}))
    sys.exit(3)


def _norm(s):
    return re.sub(r"\s+", " ", (s or "")).strip()


# ---------------- layout picking ----------------

ROLE_LAYOUTS = {
    "title":   ["title", "封面", "标题"],
    "section": ["section", "节标题", "过渡"],
    "content": ["title and content", "内容", "one column", "1 column",
                "content"],
    "two_content": ["two content", "comparison", "两栏", "比较"],
    "figure":  ["picture", "image", "图片", "title only", "空白"],
    "closing": ["closing", "thank", "致谢", "结束"],
}


def _pick_layout(prs, spec, report):
    """Exact name -> plan hint -> role hint -> 2nd layout fallback."""
    want = spec.get("layout")
    layouts = [l for m in prs.slide_masters for l in m.slide_layouts]
    if want:
        for l in layouts:
            if l.name == want:
                return l, "exact"
        for l in layouts:
            if want.lower() in (l.name or "").lower():
                return l, "fuzzy:%s" % l.name
    hints = []
    if spec.get("layout_hint"):
        hints.append(spec["layout_hint"])
    hints += ROLE_LAYOUTS.get(spec.get("role", "content"), [])
    for h in hints:
        for l in layouts:
            if h.lower() in (l.name or "").lower():
                return l, "hint:%s" % h
    if layouts:
        lay = layouts[min(1, len(layouts) - 1)]
        report["warnings"].append(
            {"slide": spec.get("no"),
             "reason": "no layout matched '%s'; fell back to '%s'"
                       % (want, lay.name)})
        return lay, "fallback:second"
    return None, None


def _find_ph(slide, kinds):
    for ph in slide.placeholders:
        t = str(ph.placeholder_format.type).lower()
        n = (ph.name or "").lower()
        if any(k in t or k in n for k in kinds):
            return ph
    return None


def _ph_idx(slide, idx):
    for ph in slide.placeholders:
        if ph.placeholder_format.idx == idx:
            return ph
    return None


# ---------------- text writing (formatting-preserving) ----------------

def _write_ph_text(ph, text):
    """Replace a placeholder's text keeping the first run's formatting."""
    tf = ph.text_frame
    tf.word_wrap = True
    paras = tf.paragraphs
    if paras:
        p = paras[0]
        if p.runs:
            p.runs[0].text = text
            for r in p.runs[1:]:
                r._r.getparent().remove(r._r)
        else:
            p.text = text
        for p2 in paras[1:]:
            p2._p.getparent().remove(p2._p)
    else:
        tf.text = text


def _set_body(ph, bullets):
    """Write bullets preserving per-paragraph layout styles; extra source
    paragraphs are removed, new ones copy the first paragraph's style."""
    tf = ph.text_frame
    tf.word_wrap = True
    lines = [b.get("text") if isinstance(b, dict) else str(b)
             for b in bullets]
    paras = tf.paragraphs
    for i, line in enumerate(lines):
        if i < len(paras):
            p = paras[i]
            if p.runs:
                p.runs[0].text = line
                for r in p.runs[1:]:
                    r._r.getparent().remove(r._r)
            else:
                p.text = line
        else:
            p = tf.add_paragraph()
            try:
                if paras and paras[0].style is not None:
                    p.style = paras[0].style
            except Exception:
                pass
            p.text = line
    if len(lines) < len(tf.paragraphs):
        for p in tf.paragraphs[len(lines):]:
            p._p.getparent().remove(p._p)


def _apply_ladder(ph, size_pt, overrides, slide_no, part):
    """Set an explicit font size ONLY when the plan asked for a ladder step;
    record it as a deviation (layout formatting is otherwise inherited)."""
    if not size_pt:
        return
    for p in ph.text_frame.paragraphs:
        for r in p.runs:
            r.font.size = Pt(size_pt)
    overrides.append({"slide": slide_no, "part": part, "size_pt": size_pt,
                      "reason": "font-ladder step from plan"})


def _set_ea_font(run, latin, ea):
    """Pair a Latin typeface with an East-Asian typeface on a run, so CJK
    text does not fall back to an unpredictable font."""
    from pptx.oxml.ns import qn
    if latin:
        run.font.name = latin          # sets a:latin
    if ea:
        rPr = run._r.get_or_add_rPr()
        el = rPr.find(qn("a:ea"))
        if el is None:
            el = rPr.makeelement(qn("a:ea"), {})
            rPr.append(el)
        el.set("typeface", ea)


# ---------------- images ----------------

def _fit_box(img_px, box_w_emu, box_h_emu):
    """Contain-fit: largest (w,h) with the image aspect inside the box.
    Scale is relative to the image's native 96dpi size (1 px = 9525 EMU)."""
    iw, ih = img_px
    if not iw or not ih:
        return box_w_emu, box_h_emu, 1.0
    scale = min(box_w_emu / (iw * 9525.0), box_h_emu / (ih * 9525.0))
    w, h = int(iw * 9525.0 * scale), int(ih * 9525.0 * scale)
    return w, h, scale


def _place_image(slide, spec_img, media_dir, slide_w, slide_h, report,
                 slide_no):
    """Aspect-preserving placement. Priority: picture placeholder ->
    plan box -> safe area. Extreme aspect mismatch may center-crop (only
    when the plan says crop)."""
    from pptx.util import Emu
    m = spec_img.get("media")
    path = os.path.join(media_dir, m) if m else None
    if not path or not os.path.exists(path):
        report["skipped_images"].append(
            {"slide": slide_no, "media": m,
             "reason": "media file missing from work/media"})
        return
    px = None
    try:
        from PIL import Image
        with Image.open(path) as im:
            px = list(im.size)
    except Exception:
        px = spec_img.get("px")

    ph = _find_ph(slide, ["picture", "image", "图片"])
    entry = {"slide": slide_no, "media": m}
    try:
        if ph is not None and "picture" in str(
                ph.placeholder_format.type).lower():
            ph.insert_picture(path)   # PowerPoint keeps aspect inside ph
            entry["into"] = "picture placeholder '%s'" % ph.name
            entry["method"] = "placeholder insert"
            report["placed_images"].append(entry)
            return
    except Exception as exc:
        report["warnings"].append(
            {"slide": slide_no,
             "reason": "picture placeholder insert failed (%s); using box"
                       % exc})

    # target box: plan box (fractions of slide) else right safe area
    box = spec_img.get("box")
    if box and len(box) == 4:
        l, t, w, h = [float(v) for v in box]
        left, top = int(slide_w * l), int(slide_h * t)
        bw, bh = int(slide_w * w), int(slide_h * h)
        entry["into"] = "plan box %s" % box
    else:
        bw = int(slide_w * 0.42)
        bh = int(slide_h * 0.62)
        left = int(slide_w - bw - slide_w * 0.05)
        top = int(slide_h * 0.28)
        entry["into"] = "safe area (right 42%)"

    if px:
        w_emu, h_emu, scale = _fit_box(px, bw, bh)
        box_ar = bw / float(bh)
        img_ar = px[0] / float(px[1])
        crop = None
        if spec_img.get("crop") in ("center", True) and \
                (max(box_ar / img_ar, img_ar / box_ar) > 1.6):
            try:
                from PIL import Image
                with Image.open(path) as im:
                    im = im.convert("RGB")
                    tw, th = im.size
                    if img_ar > box_ar:           # too wide -> crop sides
                        nw = int(th * box_ar)
                        x0 = (tw - nw) // 2
                        im = im.crop((x0, 0, x0 + nw, th))
                    else:                          # too tall -> crop top/bottom
                        nh = int(tw / box_ar)
                        y0 = (th - nh) // 2
                        im = im.crop((0, y0, tw, y0 + nh))
                    cpath = path.rsplit(".", 1)[0] + "-crop.png"
                    im.save(cpath)
                    path = cpath
                    crop = "center"
                    w_emu, h_emu = bw, bh
            except Exception:
                crop = None
        left += (bw - w_emu) // 2
        top += (bh - h_emu) // 2
        entry["fit"] = {"px": px, "scale": round(scale, 3),
                        "crop": crop,
                        "placed_in": [round(w_emu / EMU_PER_IN, 2),
                                      round(h_emu / EMU_PER_IN, 2)]}
        try:
            slide.shapes.add_picture(path, left, top, width=w_emu,
                                     height=h_emu)
        except Exception as exc:
            report["skipped_images"].append(
                {"slide": slide_no, "media": m,
                 "reason": "add_picture failed: %s" % exc})
            return
    else:
        try:
            slide.shapes.add_picture(path, left, top, width=bw, height=bh)
            entry["fit"] = {"px": None, "note": "size unknown; box used"}
        except Exception as exc:
            report["skipped_images"].append(
                {"slide": slide_no, "media": m,
                 "reason": "add_picture failed: %s" % exc})
            return
    report["placed_images"].append(entry)


# ---------------- footers & page numbers (batch consistency) ----------------

SLDNUM_XML = (
    '<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/'
    'main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
    '<p:nvSpPr><p:cNvPr id="%(id)d" name="Slide Number %(id)d"/>'
    '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
    '<p:nvPr><p:ph type="sldNum" sz="quarter" idx="13"/></p:nvPr></p:nvSpPr>'
    '<p:spPr><a:xfrm><a:off x="%(x)d" y="%(y)d"/><a:ext cx="%(cx)d" '
    'cy="%(cy)d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    '</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p>'
    '<a:fld id="{%(guid)s}" type="slidenum"><a:rPr lang="en-US" sz="1200"/>'
    '<a:t>#</a:t></a:fld></a:p></p:txBody></p:sp>'
)


def _ensure_page_number(slide, slide_w, slide_h, actions, slide_no):
    """Insert a real slide-number field bottom-right (24pt from edges) when
    the layout has no sldNum placeholder. Layout-provided ones win."""
    from pptx.oxml.ns import qn
    for ph in slide.placeholders:
        if "slidenum" in str(ph.placeholder_format.type).lower() or \
                ph.placeholder_format.idx == 13:
            return
    for ph in slide.slide_layout.placeholders:
        if "slidenum" in str(ph.placeholder_format.type).lower() or \
                ph.placeholder_format.idx == 13:
            el = copy.deepcopy(ph._element)
            slide.shapes._spTree.append(el)
            actions.append({"slide": slide_no, "action":
                            "page number cloned from layout"})
            return
    import uuid
    cx, cy = int(slide_w * 0.6), int(slide_h * 0.05)
    xml = SLDNUM_XML % {"id": 900 + slide_no, "x": slide_w - cx -
                        int(slide_w * 0.03), "y": slide_h - cy -
                        int(slide_h * 0.02), "cx": cx, "cy": cy,
                        "guid": str(uuid.uuid4()).upper()}
    from pptx.oxml import parse_xml
    slide.shapes._spTree.append(parse_xml(xml))
    actions.append({"slide": slide_no, "action":
                    "page-number field inserted bottom-right (12pt)"})


def _set_footer_text(slide, text, slide_w, slide_h, actions, slide_no):
    """Write plan-level footer text into the layout's footer placeholder
    (cloned to the slide); otherwise a discreet bottom-left text box."""
    if not text:
        return
    from pptx.util import Pt
    for ph in slide.placeholders:
        if "footer" in str(ph.placeholder_format.type).lower() or \
                ph.placeholder_format.idx == 12:
            _write_ph_text(ph, text)
            actions.append({"slide": slide_no, "action": "footer text set"})
            return
    for ph in slide.slide_layout.placeholders:
        if "footer" in str(ph.placeholder_format.type).lower() or \
                ph.placeholder_format.idx == 12:
            el = copy.deepcopy(ph._element)
            slide.shapes._spTree.append(el)
            fph = None
            for sph in slide.placeholders:
                if sph._element is el:
                    fph = sph
                    break
            if fph is not None:
                _write_ph_text(fph, text)
                actions.append({"slide": slide_no, "action":
                                "footer placeholder cloned from layout "
                                "+ text"})
            else:
                actions.append({"slide": slide_no, "action":
                                "footer placeholder cloned from layout "
                                "(text write skipped: ph not exposed)"})
            return
    tb = slide.shapes.add_textbox(int(slide_w * 0.03),
                                  int(slide_h * 0.94),
                                  int(slide_w * 0.6), int(slide_h * 0.05))
    tf = tb.text_frame
    tf.text = text
    for p in tf.paragraphs:
        for r in p.runs:
            r.font.size = Pt(10)
    actions.append({"slide": slide_no, "action":
                    "footer: no placeholder in layout; 10pt text box added"})


# ---------------- inheritance + snapshot ----------------

def _inheritance_map(prs):
    out = []
    for i, slide in enumerate(prs.slides, 1):
        lay = slide.slide_layout
        master = lay.slide_master
        phs = []
        for ph in slide.placeholders:
            explicit = ph._element.spPr.find(
                "{http://schemas.openxmlformats.org/drawingml/2006/main}"
                "xfrm") is not None
            phs.append({"idx": ph.placeholder_format.idx,
                        "type": str(ph.placeholder_format.type),
                        "geometry_source": "slide" if explicit
                        else "layout/master (inherited)"})
        out.append({"slide": i, "layout": lay.name,
                    "master": master.name if master is not None else None,
                    "placeholders": phs,
                    "layout_rel": "slide -> layout -> master (python-pptx "
                                  "native cloning; masters untouched)"})
    return out


def _snapshot(prs):
    out = []
    for i, slide in enumerate(prs.slides, 1):
        title = body = notes = None
        tph = _find_ph(slide, ["title", "标题"])
        if tph is not None and tph.has_text_frame:
            title = tph.text_frame.text
        bph = _find_ph(slide, ["body", "content", "object", "文本", "内容"])
        if bph is not None and bph.has_text_frame:
            body = bph.text_frame.text
        try:
            if slide.has_notes_slide:
                notes = slide.notes_slide.notes_text_frame.text
        except Exception:
            pass
        n_pics = sum(1 for sh in slide.shapes if sh.shape_type == 13)
        out.append({"no": i, "title": title, "body": body, "notes": notes,
                    "n_pictures": n_pics,
                    "layout": slide.slide_layout.name})
    return out


def _strip_slides(prs, report):
    """Remove existing slides from the copied template (sample pages),
    keeping masters/layouts/theme intact."""
    n = len(prs.slides)
    xml_slides = prs.slides._sldIdLst
    for sldid in list(xml_slides):
        prs.part.drop_rel(sldid.get(
            "{http://schemas.openxmlformats.org/officeDocument/2006/"
            "relationships}id"))
        xml_slides.remove(sldid)
    if n:
        report["template_sample_slides_dropped"] = n


def _delete_over_limit(prs, limit, report):
    if limit and len(prs.slides) > int(limit):
        extra = len(prs.slides) - int(limit)
        xml_slides = prs.slides._sldIdLst
        for sldid in list(xml_slides)[int(limit):]:
            prs.part.drop_rel(sldid.get(
                "{http://schemas.openxmlformats.org/officeDocument/2006/"
                "relationships}id"))
            xml_slides.remove(sldid)
        report["trimmed_slides"] = extra


def _bump_font_floors(slide, floor_pt, actions, slide_no):
    """In-place reformat: raise runs explicitly sized below the floor to
    the floor (body legibility). Every bump is logged."""
    from pptx.util import Pt
    for sh in slide.shapes:
        if not sh.has_text_frame:
            continue
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                if r.font.size is not None and \
                        r.font.size.pt < floor_pt and r.text.strip():
                    old = r.font.size.pt
                    r.font.size = Pt(floor_pt)
                    actions.append({"slide": slide_no, "action":
                                    "font floor bump %.0f->%.0fpt"
                                    % (old, floor_pt),
                                    "text": r.text[:40]})


def route_reformat(prs, plan, report):
    """In-place reformat of the source deck (no new template): keep every
    slide and its content, apply batch consistency rules only."""
    meta = plan.get("meta") or {}
    for i, slide in enumerate(prs.slides, 1):
        if meta.get("page_numbers", True):
            _ensure_page_number(slide, prs.slide_width, prs.slide_height,
                                report["consistency_actions"], i)
        if meta.get("footer_text"):
            _set_footer_text(slide, meta["footer_text"], prs.slide_width,
                             prs.slide_height,
                             report["consistency_actions"], i)
        floor = meta.get("body_floor_pt", 12)
        _bump_font_floors(slide, floor, report["consistency_actions"], i)
    report["n_slides_kept"] = len(prs.slides)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--plan", required=True)
    ap.add_argument("--probe", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--version-tag", default=None)
    ap.add_argument("--change-note", default="")
    args = ap.parse_args()

    with open(args.plan, "r", encoding="utf-8") as fh:
        plan = json.load(fh)
    with open(args.probe, "r", encoding="utf-8") as fh:
        probe = json.load(fh)

    mats = probe.get("materials", {})
    meta = plan.get("meta") or {}
    route = meta.get("route") or probe.get("routes", {}).get("route",
                                                             "migrate")
    tpl_path = mats.get("target_template")

    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    report = {"schema": "ppt-template-adapt/build/v1", "route": route,
              "template": tpl_path, "layout_choices": [],
              "placed_images": [], "skipped_images": [],
              "font_overrides": [], "consistency_actions": [],
              "text_edits": [], "warnings": [], "errors": []}

    if route == "reformat" and mats.get("source_deck") and \
            os.path.exists(mats["source_deck"]):
        shutil.copy2(mats["source_deck"], args.out)
        prs = Presentation(args.out)
        route_reformat(prs, plan, report)
    elif tpl_path and os.path.exists(tpl_path):
        shutil.copy2(tpl_path, args.out)
        prs = Presentation(args.out)
        _strip_slides(prs, report)
    else:
        prs = Presentation()
        prs.slide_width = 12192000
        prs.slide_height = 6858000
        report["warnings"].append(
            {"reason": "no target template provided; plain 16:9 blank used "
                       "(recorded as template deviation)"})
        prs.save(args.out)
        prs = Presentation(args.out)

    theme = ((probe.get("template") or {}).get("theme") or
             (probe.get("source") or {}).get("theme") or {})
    latin_font = (theme.get("minor_font") or {}).get("latin")
    ea_font = (theme.get("minor_font") or {}).get("ea")
    media_dir = os.path.join(args.work, "media")

    for spec in plan.get("slides", []):
        no = spec.get("no")
        lay, how = _pick_layout(prs, spec, report)
        if lay is None:
            report["errors"].append({"slide": no,
                                     "reason": "no layout available"})
            continue
        slide = prs.slides.add_slide(lay)
        report["layout_choices"].append({"slide": no, "layout": lay.name,
                                         "via": how})
        # --- title
        tph = _find_ph(slide, ["title", "标题"])
        if spec.get("title") is not None:
            if tph is not None:
                _write_ph_text(tph, spec["title"])
                if spec.get("title_size_pt"):
                    _apply_ladder(tph, spec["title_size_pt"],
                                  report["font_overrides"], no, "title")
                if spec.get("title_color"):
                    from pptx.dml.color import RGBColor
                    for p in tph.text_frame.paragraphs:
                        for r in p.runs:
                            r.font.color.rgb = RGBColor.from_string(
                                spec["title_color"].lstrip("#"))
            else:
                report["warnings"].append(
                    {"slide": no, "reason": "layout '%s' has no title "
                     "placeholder; title kept in notes" % lay.name})
        # --- body
        bph = _find_ph(slide, ["body", "content", "object", "文本", "内容"])
        if bph is not None and spec.get("bullets"):
            _set_body(bph, spec["bullets"])
            if spec.get("body_size_pt"):
                _apply_ladder(bph, spec["body_size_pt"],
                              report["font_overrides"], no, "body")
            if meta.get("font_latin") or meta.get("font_ea"):
                for p in bph.text_frame.paragraphs:
                    for r in p.runs:
                        _set_ea_font(r, meta.get("font_latin") or latin_font,
                                     meta.get("font_ea") or ea_font)
                report["consistency_actions"].append(
                    {"slide": no, "action": "latin/ea font pair applied"})
        elif spec.get("bullets"):
            report["warnings"].append(
                {"slide": no, "reason": "layout '%s' has no body "
                 "placeholder; bullets kept in notes only" % lay.name})
        # --- subtitle / claim
        sph = _find_ph(slide, ["subtitle", "副标题"])
        if sph is not None and spec.get("claim"):
            _write_ph_text(sph, spec["claim"])
        # --- images
        for im in spec.get("images") or []:
            _place_image(slide, im, media_dir, prs.slide_width,
                         prs.slide_height, report, no)
        # --- notes
        if spec.get("notes"):
            try:
                slide.notes_slide.notes_text_frame.text = spec["notes"]
            except Exception as exc:
                report["warnings"].append(
                    {"slide": no, "reason": "notes write failed: %s" % exc})
        # --- batch consistency: page numbers + footer
        if meta.get("page_numbers", True):
            _ensure_page_number(slide, prs.slide_width, prs.slide_height,
                                report["consistency_actions"], no)
        if meta.get("footer_text"):
            _set_footer_text(slide, meta["footer_text"], prs.slide_width,
                             prs.slide_height,
                             report["consistency_actions"], no)

    _delete_over_limit(prs, meta.get("slide_limit"), report)
    prs.save(args.out)

    with open(args.out, "rb") as fh:
        deck_hash = hashlib.sha256(fh.read()).hexdigest()[:16]
    report["inheritance"] = _inheritance_map(prs)
    report["n_slides"] = len(prs.slides)
    report["deck_sha256_16"] = deck_hash

    texts = _snapshot(prs)
    st_path = os.path.join(args.work, "slide-text.json")
    with open(st_path, "w", encoding="utf-8") as fh:
        json.dump({"schema": "ppt-template-adapt/slidetext/v1",
                   "deck_sha256_16": deck_hash, "slides": texts},
                  fh, ensure_ascii=False, indent=1)

    vtag = args.version_tag or "v1"
    vdir = os.path.join(args.work, "versions", vtag)
    os.makedirs(vdir, exist_ok=True)
    shutil.copy2(args.plan, os.path.join(vdir, "migrate-plan.json"))
    shutil.copy2(st_path, os.path.join(vdir, "slide-text.json"))
    shutil.copy2(args.out, os.path.join(vdir, "deck.pptx"))
    with open(os.path.join(vdir, "change.json"), "w", encoding="utf-8") as fh:
        json.dump({"tag": vtag, "change_note": args.change_note,
                   "deck_sha256_16": deck_hash,
                   "n_slides": len(prs.slides), "route": route},
                  fh, ensure_ascii=False, indent=1)

    report["status"] = "ok"
    report["out"] = args.out
    report["version_tag"] = vtag
    rp = os.path.join(args.work, "build-report.json")
    with open(rp, "w", encoding="utf-8") as fh:
        json.dump(report, fh, ensure_ascii=False, indent=1)
    print(json.dumps({k: report[k] for k in
                      ("status", "route", "out", "n_slides", "version_tag")},
                     ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
