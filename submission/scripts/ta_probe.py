#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""ta_probe — Phase 0 probe for the ppt-template-adapt skill.

Reads /input/case.json (+ /input/task.md), discovers the starting deck, the
target template and any paper/material, then writes an evidence-grade probe
of BOTH pptx files plus a tool/font inventory:

  <work>/probe.json        full probe (template map, source audit, tools)
  <work>/probe-digest.json compact digest the planning model reads instead
                           of the pptx files (token budget)
  <work>/media/slide-NN-img-K.<ext>  images extracted from the source deck
  <result-out>             skeleton result.json (written early, honestly)

Everything is read-only with respect to the inputs. Missing python-pptx,
locked files or absent materials are recorded, never faked.

Usage:
  python3 scripts/ta_probe.py --case /input/case.json --task /input/task.md \
      --work /app/work --result-out /app/output/result.json
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile

EMU_PER_IN = 914400.0


def _read_json(path):
    with open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


def _walk_files(root):
    out = []
    for dirpath, _dirs, files in os.walk(root):
        for f in files:
            out.append(os.path.join(dirpath, f))
    return out


def _probe_tools():
    def pyimport(mod):
        try:
            __import__(mod)
            return True
        except Exception:
            return False

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    fonts = None
    fc = shutil.which("fc-list")
    if fc:
        try:
            r = subprocess.run([fc, ":", "family"], capture_output=True,
                               timeout=60)
            fams = set()
            for ln in r.stdout.decode("utf-8", "replace").splitlines():
                for part in ln.split(","):
                    part = part.strip()
                    if part:
                        fams.add(part.lower())
            fonts = {"n_families": len(fams),
                     "sample": sorted(fams)[:400]}
        except Exception:
            fonts = None
    return {
        "pptx": pyimport("pptx"),
        "PIL": pyimport("PIL"),
        "pymupdf": pyimport("pymupdf") or pyimport("fitz"),
        "soffice": soffice,
        "pdftotext": shutil.which("pdftotext"),
        "fc_list": fc,
        "font_families": fonts,
    }


# ---------------- theme (fonts + colors) straight from the zip ----------------

def _theme_of(pptx_path):
    """Parse theme1.xml with stdlib only: major/minor latin+ea fonts and the
    color scheme. Returns {} when unreadable."""
    out = {}
    try:
        import xml.etree.ElementTree as ET
        with zipfile.ZipFile(pptx_path) as zf:
            names = [n for n in zf.namelist()
                     if re.match(r"ppt/theme/theme\d+\.xml$", n)]
            if not names:
                return {"error": "no theme part"}
            root = ET.fromstring(zf.read(sorted(names)[0]))
        ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}

        def font_of(tag):
            el = root.find(".//a:fontScheme/a:%s" % tag, ns)
            if el is None:
                return None
            lat = el.find("a:latin", ns)
            ea = el.find("a:ea", ns)
            return {"latin": lat.get("typeface") if lat is not None else None,
                    "ea": ea.get("typeface") if ea is not None else None}

        out["major_font"] = font_of("majorFont")
        out["minor_font"] = font_of("minorFont")
        scheme = {}
        clr = root.find(".//a:clrScheme", ns)
        if clr is not None:
            for child in clr:
                tag = child.tag.split("}")[1]
                val = None
                srgb = child.find("a:srgbClr", ns)
                sysc = child.find("a:sysClr", ns)
                if srgb is not None:
                    val = "#" + (srgb.get("val") or "")
                elif sysc is not None:
                    val = sysc.get("lastClr") or sysc.get("val")
                scheme[tag] = val
        out["colors"] = scheme
    except Exception as exc:
        out["error"] = "%s: %s" % (type(exc).__name__, exc)
    return out


# ---------------- pptx structure map (template OR source deck) ----------------

def _emu_in(v):
    return round(v / EMU_PER_IN, 2) if v is not None else None


def _map_pptx(path, want_media, media_dir):
    """Slide size, masters/layouts/placeholders (with geometry inches and
    inherited-vs-explicit flag), theme, slide inventory (texts, fonts,
    images). Media blobs extracted when want_media."""
    info = {"path": path, "exists": os.path.exists(path)}
    if not info["exists"]:
        return info
    try:
        from pptx import Presentation
    except ImportError:
        info["inspect_error"] = "python-pptx unavailable"
        return info
    try:
        prs = Presentation(path)
    except Exception as exc:
        info["inspect_error"] = "cannot open: %s: %s" % (type(exc).__name__,
                                                         exc)
        return info
    info["slide_width_emu"] = prs.slide_width
    info["slide_height_emu"] = prs.slide_height
    info["slide_size_in"] = [_emu_in(prs.slide_width),
                             _emu_in(prs.slide_height)]
    info["theme"] = _theme_of(path)

    layouts = []
    for master in prs.slide_masters:
        for lay in master.slide_layouts:
            phs = []
            for ph in lay.placeholders:
                phs.append({
                    "idx": ph.placeholder_format.idx,
                    "type": str(ph.placeholder_format.type),
                    "name": ph.name,
                    "pos_in": [_emu_in(ph.left), _emu_in(ph.top),
                               _emu_in(ph.width), _emu_in(ph.height)],
                    "prompt_text": (ph.text_frame.text[:80]
                                    if ph.has_text_frame else None),
                })
            layouts.append({"master": master.name, "name": lay.name,
                            "placeholders": phs,
                            "n_shapes": len(lay.shapes)})
    info["layouts"] = layouts

    def _run_font(r):
        f = r.font
        col = None
        try:
            if f.color and f.color.type is not None:
                col = str(f.color.rgb) if f.color.type == 1 else \
                    "theme:%s" % f.color.theme_color
        except Exception:
            col = None
        return {"size_pt": f.size.pt if f.size else None,
                "font": f.name, "bold": f.bold, "color": col}

    slides = []
    fonts_seen = set()
    for i, slide in enumerate(prs.slides, 1):
        shapes = []
        images = []
        for sh in slide.shapes:
            entry = {"name": sh.name,
                     "type": str(sh.shape_type),
                     "is_placeholder": sh.is_placeholder,
                     "pos_in": [_emu_in(sh.left), _emu_in(sh.top),
                                _emu_in(sh.width), _emu_in(sh.height)]}
            if sh.is_placeholder:
                entry["ph_idx"] = sh.placeholder_format.idx
                entry["ph_type"] = str(sh.placeholder_format.type)
                # inherited geometry? (no explicit slide-level xfrm)
                try:
                    entry["geometry_source"] = \
                        "slide" if sh._element.spPr.find(
                            "{http://schemas.openxmlformats.org/drawingml/"
                            "2006/main}xfrm") is not None else "layout/master"
                except Exception:
                    entry["geometry_source"] = None
            if sh.has_text_frame:
                paras = []
                for p in sh.text_frame.paragraphs:
                    runs = []
                    for r in p.runs:
                        rf = _run_font(r)
                        if rf["font"]:
                            fonts_seen.add(rf["font"])
                        runs.append(rf)
                    paras.append({"level": p.level, "runs": runs,
                                  "text": "".join(r.text for r in p.runs)})
                entry["paragraphs"] = paras
                entry["text"] = sh.text_frame.text
            if sh.shape_type == 13:  # PICTURE
                img = {"shape_name": sh.name,
                       "pos_in": entry["pos_in"]}
                try:
                    blob = sh.image.blob
                    ext = sh.image.ext
                    img["px"] = list(sh.image.size)
                    if want_media and media_dir:
                        os.makedirs(media_dir, exist_ok=True)
                        fname = "slide-%02d-img-%d.%s" % (i, len(images) + 1,
                                                          ext)
                        with open(os.path.join(media_dir, fname), "wb") as fh:
                            fh.write(blob)
                        img["media"] = fname
                        img["bytes"] = len(blob)
                except Exception as exc:
                    img["extract_error"] = str(exc)
                images.append(img)
            shapes.append(entry)
        notes = ""
        try:
            if slide.has_notes_slide:
                notes = slide.notes_slide.notes_text_frame.text
        except Exception:
            pass
        slides.append({"no": i,
                       "layout": (slide.slide_layout.name
                                  if slide.slide_layout is not None else None),
                       "shapes": shapes, "images": images, "notes": notes})
    info["slides"] = slides
    info["n_slides"] = len(slides)
    info["fonts_seen"] = sorted(fonts_seen)

    try:
        from pptx.oxml.ns import qn
        root_el = prs.slide_masters[0].element.getroottree().getroot()
        info["fonts_seen"] = sorted(set(info["fonts_seen"]) | {
            el.get("typeface") for el in root_el.iter(qn("a:latin"))
            if el.get("typeface") and
            not el.get("typeface").startswith("+")})
    except Exception:
        pass
    return info


# ---------------- material discovery ----------------

def _find_materials(case, input_root):
    files = _walk_files(input_root)
    pptxs, pdfs, others = [], [], []
    for f in files:
        low = f.lower()
        if low.endswith((".pptx", ".potx", ".ppt")):
            pptxs.append(f)
        elif low.endswith(".pdf"):
            pdfs.append(f)
        elif not low.endswith((".json", ".md")):
            others.append(f)

    hints = {}
    if isinstance(case, dict):
        def _scan(obj, prefix=""):
            if isinstance(obj, dict):
                for k, v in obj.items():
                    _scan(v, k)
            elif isinstance(obj, str) and len(obj) < 260:
                hints[prefix] = obj
        _scan(case)

    def find_by(words, pool):
        for f in pool:
            base = os.path.basename(f).lower()
            if any(w in base for w in words):
                return f
        return None

    source = template = paper = None
    for key, val in hints.items():
        kl = key.lower()
        try:
            matches = [f for f in pptxs + pdfs + others
                       if isinstance(val, str) and val and
                       (val in f or os.path.basename(val) ==
                        os.path.basename(f))]
        except Exception:
            matches = []
        if not matches:
            continue
        m = matches[0]
        if any(w in kl for w in ("template", "target")):
            template = template or m
        elif any(w in kl for w in ("source", "starting", "original", "deck",
                                   "input_pptx")):
            source = source or m
        elif m in pdfs:
            paper = paper or m

    # filename keywords, then positional fallbacks
    if not template:
        template = find_by(["template", "target", "master", "theme"], pptxs)
    if not source:
        source = find_by(["source", "starting", "start", "original", "deck",
                          "draft", "old", "current"], pptxs)
    # a pptx that is not the template is the source deck
    if template and not source:
        for f in pptxs:
            if os.path.abspath(f) != os.path.abspath(template):
                source = f
                break
    if not template and source and len(pptxs) == 1:
        # single deck + explicit "reformat in place" tasks
        template = None
    if not paper:
        paper = pdfs[0] if pdfs else None
    return {"source_deck": source, "target_template": template,
            "paper_pdf": paper, "all_pptxs": pptxs, "all_pdfs": pdfs,
            "others": others}


MIGRATE_WORDS = ("迁移", "适配", "套用", "换模板", "改模板", "模板", "template",
                 "migrate", "adapt", "restyle", "rebrand", "reformat",
                 "re-layout", "relayout", "apply")


def _route(task_text, mats):
    t = (task_text or "").lower()
    has_tpl = bool(mats.get("target_template"))
    has_src = bool(mats.get("source_deck"))
    if has_tpl and has_src:
        route, reason = "migrate", "source deck + target template present"
    elif has_tpl:
        route, reason = "build", "template only -> build pages from layouts"
    elif has_src:
        route, reason = "reformat", "source deck only -> in-place reformat " \
            "(no new template; record as deviation)"
    else:
        route, reason = "error", "neither source deck nor template found"
    verbs = sorted({w for w in MIGRATE_WORDS if w in t})
    return {"route": route, "reason": reason, "task_verbs": verbs}


def _hints_of(case):
    out = {}
    if isinstance(case, dict):
        for k, v in case.items():
            if any(s in k.lower() for s in
                   ("slide", "page", "audience", "duration", "time",
                    "minute", "template", "language", "limit", "footer",
                    "font", "color", "style")):
                out[k] = v
    return out


def _digest(probe):
    """Compact view for the planning model (token budget)."""
    tpl = probe.get("template") or {}
    src = probe.get("source") or {}
    d = {"route": probe.get("routes", {}).get("route"),
         "case_hints": probe.get("case_hints"),
         "tools": {k: bool(probe.get("tools", {}).get(k))
                   for k in ("pptx", "PIL", "pymupdf", "soffice")},
         "template": {
             "path": tpl.get("path"), "slide_size_in": tpl.get("slide_size_in"),
             "theme": tpl.get("theme"),
             "n_layouts": len(tpl.get("layouts") or []),
             "layouts": [{"name": l["name"], "master": l["master"],
                          "placeholders": [
                              {"idx": p["idx"],
                               "type": (p["type"] or "").split(" ")[0],
                               "pos_in": p["pos_in"]}
                              for p in l["placeholders"]]}
                         for l in (tpl.get("layouts") or [])]},
         "source": {
             "path": src.get("path"), "slide_size_in": src.get("slide_size_in"),
             "n_slides": src.get("n_slides"),
             "fonts_seen": src.get("fonts_seen"),
             "slides": [{"no": s["no"], "layout": s["layout"],
                         "texts": [sh.get("text") for sh in s["shapes"]
                                   if sh.get("text")][:6],
                         "images": [{"media": im.get("media"),
                                     "px": im.get("px"),
                                     "pos_in": im.get("pos_in")}
                                    for im in s["images"]],
                         "notes_head": (s["notes"] or "")[:160]}
                        for s in (src.get("slides") or [])]}}
    for s in d["source"]["slides"]:
        joined = []
        for t in s["texts"]:
            if t:
                joined.append(t[:700])
        s["texts"] = joined
    return d


def _result_skeleton(case, case_path, mats, tools, probe_path):
    contract = {}
    if isinstance(case, dict):
        contract = case.get("output_contract") or {}
    skel = {
        "schema": "ppt-template-adapt/result/v1",
        "case_id": (case or {}).get("case_id") or (case or {}).get("id"),
        "status": "pending",
        "status_reason": "",
        "input": {"case_json": case_path,
                  "source_deck": mats.get("source_deck"),
                  "target_template": mats.get("target_template"),
                  "paper_pdf": mats.get("paper_pdf")},
        "deck": {"route": None, "slide_count": None,
                 "template_used": mats.get("target_template"),
                 "slide_limit": (case or {}).get("slide_limit")
                 if isinstance(case, dict) else None},
        "main_results": [],
        "page_map": [],
        "sources": [],
        "export_checks": {},
        "checks": {},
        "uncertainty": [],
        "anomalies_and_issues": [],
        "changes": [{"step": "probe",
                     "note": "skeleton written by ta_probe.py",
                     "probe": os.path.basename(probe_path)}],
        "runtime": {"tools": {k: bool(v) if not isinstance(v, dict) else v
                              for k, v in tools.items() if k !=
                              "font_families"}},
        "output_contract_fields": contract if contract
        else "not specified in case.json",
    }
    return skel


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--case", default="/input/case.json")
    ap.add_argument("--task", default="/input/task.md")
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--result-out", default="/app/output/result.json")
    args = ap.parse_args()

    os.makedirs(args.work, exist_ok=True)
    os.makedirs(os.path.dirname(os.path.abspath(args.result_out)),
                exist_ok=True)

    case = {}
    if os.path.exists(args.case):
        try:
            case = _read_json(args.case)
        except Exception as exc:
            case = {"_parse_error": str(exc)}
    else:
        case = {"_missing": args.case}
    task_text = ""
    if os.path.exists(args.task):
        with open(args.task, "r", encoding="utf-8", errors="replace") as fh:
            task_text = fh.read()

    tools = _probe_tools()
    input_root = os.path.dirname(os.path.abspath(args.case)) or "/input"
    mats = _find_materials(case, input_root)

    media_dir = os.path.join(args.work, "media")
    template_info = (_map_pptx(mats["target_template"], False, None)
                     if mats["target_template"] else None)
    source_info = (_map_pptx(mats["source_deck"], True, media_dir)
                   if mats["source_deck"] else None)

    routes = _route(task_text, mats)

    # font availability: template/source fonts vs installed families
    def _real_font(name):
        return name and not name.startswith("+") and len(name) > 1

    font_risk = []
    if tools.get("font_families"):
        fams = set(tools["font_families"]["sample"])
        for label, info in (("template", template_info),
                            ("source", source_info)):
            want = set()
            tf = (info or {}).get("theme") or {}
            for k in ("major_font", "minor_font"):
                for which in ("latin", "ea"):
                    v = (tf.get(k) or {}).get(which)
                    if _real_font(v):
                        want.add(v.lower())
            for f in (info or {}).get("fonts_seen") or []:
                if _real_font(f):
                    want.add(f.lower())
            missing = sorted(w for w in want if w not in fams)
            if missing:
                font_risk.append({"where": label,
                                  "fonts_missing_locally": missing[:30]})

    probe = {
        "schema": "ppt-template-adapt/probe/v1",
        "case_id": (case or {}).get("case_id") or (case or {}).get("id"),
        "case_json": case,
        "task_md_excerpt": (task_text or "")[:4000],
        "materials": mats,
        "routes": routes,
        "tools": tools,
        "font_risk": font_risk,
        "template": template_info,
        "source": source_info,
        "status": "ok" if routes["route"] != "error" else "error",
        "status_reason": routes["reason"],
    }
    probe_path = os.path.join(args.work, "probe.json")
    with open(probe_path, "w", encoding="utf-8") as fh:
        json.dump(probe, fh, ensure_ascii=False, indent=1)
    with open(os.path.join(args.work, "probe-digest.json"), "w",
              encoding="utf-8") as fh:
        json.dump(_digest(probe), fh, ensure_ascii=False, indent=1)

    skel = _result_skeleton(case, args.case, mats, tools, probe_path)
    if probe["status"] == "error":
        skel["status"] = "error"
        skel["status_reason"] = routes["reason"]
    with open(args.result_out, "w", encoding="utf-8") as fh:
        json.dump(skel, fh, ensure_ascii=False, indent=1)

    print(json.dumps({
        "probe": probe_path, "digest": "probe-digest.json",
        "status": probe["status"], "route": routes["route"],
        "template": mats["target_template"], "source": mats["source_deck"],
        "n_source_slides": (source_info or {}).get("n_slides"),
        "n_template_layouts": len((template_info or {}).get("layouts")
                                  or []),
        "media_dir": media_dir if source_info else None,
        "font_risk": font_risk,
    }, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
