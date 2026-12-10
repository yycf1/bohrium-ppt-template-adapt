#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""ta_check — Phase 2 gate for the ppt-template-adapt skill.

Validates migrate-plan.json BEFORE anything is rendered. Exit codes:
  0 = pass (warnings allowed, listed in the report)
  2 = hard fail (plan must be fixed by the model; nothing was built)

Hard checks
  structure      every slide entry has the required fields
  layout_ref     referenced layout names exist in the template
  source_ref     source_slide numbers exist in the source deck
  verbatim       every number token in planned title/bullets appears
                character-for-character in the cited source slide text
                (declared exceptions with reasons are honoured)
  quote          evidence.quote is a real substring of the source slide
  fit            text fits the target placeholder at a font-ladder step
                that stays at/above the floor (body 12pt, title 18pt);
                if not even the floor fits -> demand compression
Soft checks (warnings)
  image_scale    contain-fit scale < 0.35 -> suggest crop/split/reference
  tiny_bitmap    source image long edge < 300 px
  dropped_pages  source slides not represented in the plan
  slide_limit    plan pages exceed the case slide limit
  contrast       planned explicit colors vs template background
  density        bullets per page > 6 or words per bullet > 22

Writes <work>/check-report.json with per-slide findings + suggested ladder
steps so the model can fix the plan in one round trip.

Usage:
  python3 scripts/ta_check.py --plan /app/work/migrate-plan.json \
      --probe /app/work/probe.json
"""
import argparse
import json
import math
import os
import re
import sys

EMU_PER_IN = 914400.0
BODY_LADDER = [20, 18, 16, 14, 12]      # pt, floor 12
TITLE_LADDER = [36, 32, 28, 24, 20, 18]  # pt, floor 18
NUM_RE = re.compile(r"\d+(?:[.,]\d+)?%?")


def _norm(s):
    return re.sub(r"\s+", "", (s or "")).lower()


# ---------------- text metrics (CJK-aware, conservative) ----------------

def _est_line_width_em(text):
    """Width of one line in em units, CJK-aware (upper 0.72, lower/digit
    0.52, CJK 1.0, space 0.30)."""
    w = 0.0
    for ch in text:
        o = ord(ch)
        if 0x2E80 <= o <= 0x9FFF or 0xFF00 <= o <= 0xFFEF or \
                0x3000 <= o <= 0x303F:
            w += 1.0
        elif ch == " ":
            w += 0.30
        elif ch.isupper():
            w += 0.72
        elif ch.isdigit():
            w += 0.52
        else:
            w += 0.48
    return w


def est_lines(text, box_w_in, font_pt):
    """Lines needed for text in a box of box_w_in inches at font_pt."""
    if not text:
        return 0
    usable_in = max(0.5, box_w_in - 0.2)          # insets both sides
    em_in = font_pt / 72.0                        # 1 em in inches
    lines = 0
    for para in text.split("\n"):
        w_in = _est_line_width_em(para) * em_in
        lines += max(1, math.ceil(w_in / usable_in))
    return max(1, int(lines))


def fit_ladder(text, box_w_in, box_h_in, ladder):
    """Return (fits, step_pt, est_lines, max_lines). Tries ladder steps in
    order; a step fits when estimated height <= box height."""
    if box_w_in is None or box_h_in is None or box_w_in <= 0 or box_h_in <= 0:
        return True, ladder[0], None, None     # unknown box -> cannot judge
    for pt in ladder:
        lines = est_lines(text, box_w_in, pt)
        max_lines = max(1.0, (box_h_in - 0.15) * 72.0 / (pt * 1.22))
        if lines <= max_lines:
            return True, pt, lines, round(max_lines, 1)
    pt = ladder[-1]
    lines = est_lines(text, box_w_in, pt)
    max_lines = max(1.0, (box_h_in - 0.15) * 72.0 / (pt * 1.22))
    return False, pt, lines, round(max_lines, 1)


def _contrast_ratio(hex_a, hex_b):
    def lum(h):
        h = h.lstrip("#")
        if len(h) != 6:
            return None
        try:
            r, g, b = (int(h[i:i + 2], 16) / 255.0 for i in (0, 2, 4))
        except ValueError:
            return None

        def f(c):
            return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
        r, g, b = f(r), f(g), f(b)
        return 0.2126 * r + 0.7152 * g + 0.0722 * b
    la, lb = lum(hex_a), lum(hex_b)
    if la is None or lb is None:
        return None
    hi, lo = max(la, lb), min(la, lb)
    return (hi + 0.05) / (lo + 0.05)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--plan", default="/app/work/migrate-plan.json")
    ap.add_argument("--probe", default="/app/work/probe.json")
    args = ap.parse_args()

    if not os.path.exists(args.plan):
        print(json.dumps({"status": "fail",
                          "reason": "plan not found: %s" % args.plan}))
        return 2
    with open(args.plan, "r", encoding="utf-8") as fh:
        plan = json.load(fh)
    with open(args.probe, "r", encoding="utf-8") as fh:
        probe = json.load(fh)

    tpl_layouts = {l["name"]: l for l in
                   ((probe.get("template") or {}).get("layouts") or [])}
    src_slides = {s["no"]: s for s in
                  ((probe.get("source") or {}).get("slides") or [])}
    src_texts = {no: _norm(" ".join(
        (sh.get("text") or "") for sh in s.get("shapes", [])
        if sh.get("text"))) for no, s in src_slides.items()}
    for no, s in src_slides.items():
        src_texts[no] += _norm(s.get("notes") or "")

    hard, warns, fit_suggest = [], [], []
    meta = plan.get("meta") or {}
    route = meta.get("route") or probe.get("routes", {}).get("route",
                                                             "migrate")
    slides = plan.get("slides")
    if not isinstance(slides, list):
        slides = []
    if route == "reformat" and not slides:
        # in-place reformat: no per-page content authored; nothing to gate
        report = {"schema": "ppt-template-adapt/check/v1",
                  "status": "pass", "n_hard": 0, "n_warn": 0, "hard": [],
                  "warnings": [], "ladder_suggestions": [],
                  "plan_pages": 0, "note": "reformat route: batch rules "
                  "only (page numbers, footer, font floors)",
                  "source_pages": len(src_slides)}
        rp = os.path.join(os.path.dirname(args.probe), "check-report.json")
        with open(rp, "w", encoding="utf-8") as fh:
            json.dump(report, fh, ensure_ascii=False, indent=1)
        print(json.dumps({"status": "pass", "n_hard": 0, "n_warn": 0,
                          "report": rp}, ensure_ascii=False))
        return 0
    if not slides:
        hard.append({"check": "structure", "reason": "slides[] missing/empty"})

    used_sources = set()
    for sl in slides:
        no = sl.get("no")
        # --- layout reference (same matching semantics as ta_build:
        # exact name, or plan name contained in a layout name)
        lname = sl.get("layout")
        resolvable = lname in tpl_layouts or (
            lname and any(lname.lower() in n.lower()
                          for n in tpl_layouts))
        if not resolvable:
            near = [n for n in tpl_layouts
                    if lname and n.lower() in lname.lower()]
            hard.append({"slide": no, "check": "layout_ref",
                         "reason": "layout '%s' not resolvable in template"
                                   "%s" % (lname,
                                           " (did you mean '%s'?)"
                                           % near[0] if near else "")})
        # --- source reference + verbatim numbers + quote
        sno = sl.get("source_slide")
        all_text = _norm((sl.get("title") or "") + "".join(
            b.get("text", "") if isinstance(b, dict) else str(b)
            for b in (sl.get("bullets") or [])))
        if sno in (None, "new", "NEW"):
            if not sl.get("reason_new"):
                warns.append({"slide": no, "check": "source_ref",
                              "reason": "new page without reason_new"})
            if NUM_RE.findall(all_text) and not sl.get("numbers_exception"):
                hard.append({"slide": no, "check": "verbatim",
                             "reason": "new page carries numbers; declare "
                                       "numbers_exception with provenance"})
        elif sno not in src_slides:
            hard.append({"slide": no, "check": "source_ref",
                         "reason": "source_slide %r not in source deck"
                                   % sno})
        else:
            used_sources.add(sno)
            stext = src_texts[sno]
            nums = NUM_RE.findall(all_text)
            decl = {NUM_RE.findall(e.get("token", ""))[0] if
                    NUM_RE.findall(e.get("token", "")) else e.get("token")
                    for e in (sl.get("numbers_exception") or [])}
            missing = [n for n in nums
                       if n not in stext and n not in decl
                       and n.rstrip("%") not in stext
                       and n.replace(",", ".") not in stext]
            if missing:
                hard.append({"slide": no, "check": "verbatim",
                             "reason": "numbers not in source slide %s: %s"
                                       % (sno, missing[:8])})
            ev = sl.get("evidence") or {}
            q = _norm(ev.get("quote") or "")
            if not q:
                warns.append({"slide": no, "check": "quote",
                              "reason": "no evidence quote"})
            elif len(q) >= 12 and q not in stext:
                hard.append({"slide": no, "check": "quote",
                             "reason": "quote not found in source slide %s"
                                       % sno})
        # --- fit with ladder
        lay = tpl_layouts.get(lname)
        if lay:
            def _box(kinds):
                for p in lay["placeholders"]:
                    t = (p.get("type") or "").lower()
                    if any(k in t for k in kinds):
                        pi = p.get("pos_in")
                        if pi and pi[2] and pi[3]:
                            return pi[2], pi[3]
                return None
            tb = _box(["title"])
            if tb and sl.get("title"):
                ok, step, ln, ml = fit_ladder(sl["title"], tb[0], tb[1],
                                              TITLE_LADDER)
                if not ok:
                    hard.append({"slide": no, "check": "fit",
                                 "reason": "title overflows even at %dpt "
                                           "(est %s > %s lines): shorten"
                                           % (step, ln, ml)})
                elif step != TITLE_LADDER[0]:
                    fit_suggest.append({"slide": no, "part": "title",
                                        "ladder_pt": step})
            bb = _box(["body", "object", "content", "subtitle"])
            body_txt = "\n".join(
                b.get("text", "") if isinstance(b, dict) else str(b)
                for b in (sl.get("bullets") or []))
            if bb and body_txt:
                want = sl.get("body_size_pt")
                ladder = BODY_LADDER if not want else \
                    [pt for pt in BODY_LADDER if pt <= want] or [want]
                ok, step, ln, ml = fit_ladder(body_txt, bb[0], bb[1], ladder)
                if not ok:
                    hard.append({"slide": no, "check": "fit",
                                 "reason": "body overflows even at %dpt floor "
                                           "(est %s > %s lines): compress or "
                                           "split page" % (step, ln, ml)})
                elif step != ladder[0]:
                    fit_suggest.append({"slide": no, "part": "body",
                                        "ladder_pt": step})
        # --- image plan
        media_dir = os.path.join(os.path.dirname(args.probe), "media")
        for im in sl.get("images") or []:
            m = im.get("media")
            if not m:
                continue
            px = im.get("px")
            if not px and os.path.exists(os.path.join(media_dir, m)):
                try:
                    from PIL import Image
                    with Image.open(os.path.join(media_dir, m)) as image:
                        px = list(image.size)
                except Exception:
                    px = None
            if px and max(px) < 300:
                warns.append({"slide": no, "check": "tiny_bitmap",
                              "reason": "%s is %spx; will look soft" % (m, px)})
            if lay and px:
                pb = None
                for p in lay["placeholders"]:
                    if "picture" in (p.get("type") or "").lower() and \
                            p.get("pos_in") and p["pos_in"][2]:
                        pb = p["pos_in"]
                if pb:
                    tw_in, th_in = pb[2], pb[3]
                    scale = min(tw_in * 96.0 / px[0], th_in * 96.0 / px[1])
                    if scale < 0.35:
                        warns.append({
                            "slide": no, "check": "image_scale",
                            "reason": "%s contain-fit scale %.2f -> crop, "
                                      "split page or reference_only"
                                      % (m, scale)})
        # --- density
        bl = sl.get("bullets") or []
        if len(bl) > 6:
            warns.append({"slide": no, "check": "density",
                          "reason": "%d bullets (max 6)" % len(bl)})
        for b in bl:
            t = b.get("text", "") if isinstance(b, dict) else str(b)
            if len(t.split()) > 22 and not re.search(r"[\u4e00-\u9fff]", t):
                warns.append({"slide": no, "check": "density",
                              "reason": "bullet > 22 words"})

    # --- coverage & limits
    dropped = sorted(set(src_slides) - used_sources -
                     set(meta.get("dropped_slides") or []))
    if dropped:
        warns.append({"check": "dropped_pages",
                      "reason": "source slides not in plan: %s (add to "
                                "meta.dropped_slides with reasons if "
                                "intentional)" % dropped})
    limit = meta.get("slide_limit")
    if limit and len(slides) > int(limit):
        hard.append({"check": "slide_limit",
                     "reason": "plan has %d pages, limit %s"
                               % (len(slides), limit)})
    # --- contrast for declared colors
    theme = (probe.get("template") or {}).get("theme") or {}
    bg = (theme.get("colors") or {}).get("lt1") or "#ffffff"
    for sl in slides:
        for key in ("title_color", "body_color"):
            c = sl.get(key)
            if c:
                r = _contrast_ratio(c if c.startswith("#") else "#" + c, bg)
                if r is not None and r < 3.0:
                    warns.append({"slide": sl.get("no"), "check": "contrast",
                                  "reason": "%s=%s contrast %.1f:1 on %s"
                                            % (key, c, r, bg)})

    status = "fail" if hard else "pass"
    report = {"schema": "ppt-template-adapt/check/v1", "status": status,
              "n_hard": len(hard), "n_warn": len(warns), "hard": hard,
              "warnings": warns, "ladder_suggestions": fit_suggest,
              "plan_pages": len(slides),
              "source_pages": len(src_slides)}
    rp = os.path.join(os.path.dirname(args.probe), "check-report.json")
    with open(rp, "w", encoding="utf-8") as fh:
        json.dump(report, fh, ensure_ascii=False, indent=1)
    print(json.dumps({"status": status, "n_hard": len(hard),
                      "n_warn": len(warns), "report": rp,
                      "hard": hard[:10]}, ensure_ascii=False, indent=1))
    return 2 if hard else 0


if __name__ == "__main__":
    sys.exit(main())
