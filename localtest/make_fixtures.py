#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build local test fixtures for ppt-template-adapt (test-only, NOT part
of the submission): a 16:9 target template with custom theme fonts, a
4:3 source deck with mixed fonts / long text / 2 figures / notes, and
three case.json inputs. Also regenerates the chart images.
"""
import json
import os
import re
import shutil
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
INPUTS = os.path.join(HERE, "inputs")


def chart_png(path, w, h):
    from PIL import Image, ImageDraw
    im = Image.new("RGB", (w, h), "white")
    d = ImageDraw.Draw(im)
    d.rectangle([0, 0, w - 1, h - 1], outline="black", width=2)
    d.line([40, h - 30, w - 20, h - 30], fill="black", width=2)   # x axis
    d.line([40, 10, 40, h - 30], fill="black", width=2)           # y axis
    # two "series": baseline vs calibrated
    xs = [60 + i * (w - 110) / 7 for i in range(8)]
    base = [h - 40 - i * 8 for i in range(8)]
    cal = [h - 60 - i * 12 for i in range(8)]
    d.line(list(zip(xs, base)), fill="#888888", width=3)
    d.line(list(zip(xs, cal)), fill="#1f6fb4", width=3)
    for x, y in zip(xs, base):
        d.ellipse([x - 3, y - 3, x + 3, y + 3], fill="#888888")
    for x, y in zip(xs, cal):
        d.ellipse([x - 3, y - 3, x + 3, y + 3], fill="#1f6fb4")
    d.text((50, 8), "baseline", fill="#888888")
    d.text((50, 24), "calibrated", fill="#1f6fb4")
    im.save(path)


def tiny_png(path):
    from PIL import Image
    Image.new("RGB", (120, 90), "#ddeeff").save(path)


def patch_theme_fonts(pptx_path, major_latin, minor_latin, ea):
    """Rewrite theme1.xml typefaces so the template has a distinctive,
    CJK-aware font scheme (like a real institutional template)."""
    tmp = pptx_path + ".tmp"

    def _patch_block(xml, tag, latin, ea):
        m = re.search(r'<a:%s>.*?</a:%s>' % (tag, tag), xml, re.S)
        if not m:
            return xml
        block = m.group(0)
        nb = re.sub(r'(<a:latin typeface=")[^"]*(")',
                    lambda mm: mm.group(1) + latin + mm.group(2),
                    block, count=1)
        if "<a:ea" in nb:
            nb = re.sub(r'(<a:ea typeface=")[^"]*(")',
                        lambda mm: mm.group(1) + ea + mm.group(2),
                        nb, count=1)
        else:
            nb = nb.replace("/>", "/><a:ea typeface=\"%s\"/>" % ea, 1)
        return xml.replace(block, nb)

    with zipfile.ZipFile(pptx_path) as zin, \
            zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.namelist():
            data = zin.read(item)
            if re.match(r"ppt/theme/theme\d+\.xml$", item):
                xml = data.decode("utf-8")
                xml = _patch_block(xml, "majorFont", major_latin, ea)
                xml = _patch_block(xml, "minorFont", minor_latin, ea)
                data = xml.encode("utf-8")
            zout.writestr(item, data)
    os.replace(tmp, pptx_path)


def make_template(path):
    from pptx import Presentation
    prs = Presentation()
    prs.slide_width = 12192000          # 16:9
    prs.slide_height = 6858000
    # drop default sample slide so the template has 0 slides (typical)
    xml_slides = prs.slides._sldIdLst
    for sldid in list(xml_slides):
        prs.part.drop_rel(sldid.get(
            "{http://schemas.openxmlformats.org/officeDocument/2006/"
            "relationships}id"))
        xml_slides.remove(sldid)
    prs.save(path)
    patch_theme_fonts(path, "Aptos Display", "Aptos", "DengXian")


def make_source(path, img1, img2, img_tiny):
    from pptx import Presentation
    from pptx.util import Inches, Pt
    prs = Presentation()
    prs.slide_width = 9144000           # 4:3 — differs from the template
    prs.slide_height = 6858000

    blank = prs.slide_layouts[6]

    def add_text(slide, left, top, w, h, runs, size=18, font="Arial"):
        tb = slide.shapes.add_textbox(Inches(left), Inches(top),
                                      Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        first = True
        for text, bold, fnt in runs:
            p = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            r = p.add_run()
            r.text = text
            r.font.size = Pt(size)
            r.font.bold = bold
            r.font.name = fnt
        return tb

    # slide 1 — cover
    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text = ("FusionQA: Retrieval-Augmented Answering "
                           "with Calibrated Fusion")
    s.placeholders[1].text = "Wei Li, Ana Ruiz  |  Group Meeting 2026-11-28"
    # slide 2 — outline
    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = "Outline"
    s.placeholders[1].text = ("Motivation\nMethod: calibrated fusion\n"
                              "Results on three benchmarks\nLimitations")
    # slide 3 — method (long text => ladder/overflow test), CJK run
    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = "Method: calibrate before fusion"
    s.placeholders[1].text = (
        "Score every passage with a temperature-scaled retriever\n"
        "Fuse top-10 passages weighted by calibrated probability\n"
        "Calibration loss L = CE(p_cal, y) on a held-out split of 8,000 "
        "examples\n"
        "Training: AdamW, lr 3e-5, 3 epochs, batch 32\n"
        "零额外推理开销：校准只作用于检索分数，融合阶段结构与基线完全一致\n"
        "No new parameters are introduced at inference time")
    for r in s.placeholders[1].text_frame.paragraphs[4].runs:
        r.font.name = "SimSun"
    s.notes_slide.notes_text_frame.text = (
        "Emphasize: calibration happens BEFORE fusion. Transition: does "
        "it help? Three benchmarks next.")
    # slide 4 — results + chart image
    s = prs.slides.add_slide(prs.slide_layouts[5])   # title only
    s.shapes.title.text = "Results: calibration lifts exact match"
    add_text(s, 0.5, 1.6, 4.2, 3.5, [
        ("NaturalQA: 62.4 -> 71.8 EM", False, "Arial"),
        ("TriviaQA: 55.1 -> 63.9 EM", False, "Arial"),
        ("SQuAD-open: 48.7 -> 56.2 EM", False, "Arial"),
        ("Fusion error down 23.5%", True, "Arial")], size=20)
    s.shapes.add_picture(img1, Inches(5.0), Inches(1.6), Inches(4.3),
                         Inches(2.7))
    s.notes_slide.notes_text_frame.text = "Fig. 2: per-benchmark EM."
    # slide 5 — wide banner figure + caption
    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = "Ablation: fusion depth"
    add_text(s, 0.5, 4.6, 8.0, 1.2, [
        ("Depth 5: +4.1 EM; depth 10: +7.2 EM; depth 20: +7.4 EM",
         False, "Arial")], size=16)
    s.shapes.add_picture(img2, Inches(0.6), Inches(1.5), Inches(8.3),
                         Inches(2.1))
    # slide 6 — appendix (to be dropped)
    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = "Appendix: raw per-seed numbers"
    add_text(s, 0.5, 1.5, 8.0, 4.0, [
        ("seed 1: 71.2, seed 2: 71.9, seed 3: 72.3 (NaturalQA)", False,
         "Arial")], size=14)
    # slide 7 — tiny bitmap slide (image-quality warning path)
    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = "System diagram (low-res source)"
    s.shapes.add_picture(img_tiny, Inches(2.8), Inches(2.0), Inches(3.0),
                         Inches(2.2))
    prs.save(path)


def write_cases():
    os.makedirs(INPUTS, exist_ok=True)
    # case 1: full migrate (drop slide 6 appendix; keep tiny-bitmap slide
    # to exercise the warning path)
    case1 = {
        "case_id": "local-migrate-01",
        "task": "把 source-deck.pptx 迁入 template.pptx：16:9 模板真实套用，"
                "保留全部数字与图表，页脚写 FusionQA 2026-12-10，编号页码，"
                "附录页不迁移，不超过 6 页。",
        "slide_limit": 6,
        "audience": "lab group meeting",
        "language": "en",
        "output_contract": {
            "editable_deck": "pptx on the target template",
            "page_evidence_map": "per page source anchors",
            "render_records": "PDF/PNG + deviation log"},
    }
    with open(os.path.join(INPUTS, "case1.json"), "w", encoding="utf-8") as fh:
        json.dump(case1, fh, ensure_ascii=False, indent=1)
    # case 2: no template (reformat route + degradation test)
    case2 = {
        "case_id": "local-reformat-02",
        "task": "Reformat source-deck-only.pptx in place: enforce >=12pt "
                "body text, page numbers, keep every number verbatim.",
        "output_contract": {"editable_deck": "pptx", "honest_deviations":
                            "no template provided"},
    }
    with open(os.path.join(INPUTS, "case2.json"), "w", encoding="utf-8") as fh:
        json.dump(case2, fh, ensure_ascii=False, indent=1)
    # case 3: template-only build route
    case3 = {
        "case_id": "local-build-03",
        "task": "Build a 3-page deck on template.pptx from material.md "
                "(contents given), footer 'Project Review', page numbers.",
        "slide_limit": 3,
        "output_contract": {"editable_deck": "pptx on template"},
    }
    with open(os.path.join(INPUTS, "case3.json"), "w", encoding="utf-8") as fh:
        json.dump(case3, fh, ensure_ascii=False, indent=1)
    with open(os.path.join(INPUTS, "material.md"), "w", encoding="utf-8") as fh:
        fh.write("# Catalyst screening\n- Best hit: Pd/CeO2, yield 94.6%\n"
                 "- Runner-up: Pt/CeO2, yield 88.1%\n- Scale-up kept "
                 "92.0% at 10 L\n")


def main():
    os.makedirs(INPUTS, exist_ok=True)
    img1 = os.path.join(INPUTS, "fig-em.png")
    img2 = os.path.join(INPUTS, "fig-depth.png")
    img_tiny = os.path.join(INPUTS, "fig-tiny.png")
    chart_png(img1, 860, 540)
    chart_png(img2, 1240, 320)
    tiny_png(img_tiny)
    make_template(os.path.join(INPUTS, "template.pptx"))
    make_source(os.path.join(INPUTS, "source-deck.pptx"), img1, img2,
                img_tiny)
    shutil.copy2(os.path.join(INPUTS, "source-deck.pptx"),
                 os.path.join(INPUTS, "source-deck-only.pptx"))
    write_cases()
    print(json.dumps({"inputs": sorted(os.listdir(INPUTS))}, indent=1))


if __name__ == "__main__":
    main()
