#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Local-only helper (NOT part of the submission): convert pptx -> pdf via
PowerPoint COM, standing in for the platform office-renderer/soffice."""
import os
import sys

import win32com.client


def convert(deck, outdir):
    deck = os.path.abspath(deck)
    outdir = os.path.abspath(outdir)
    pdf = os.path.join(outdir, os.path.splitext(os.path.basename(deck))[0]
                       + ".pdf")
    app = win32com.client.Dispatch("PowerPoint.Application")
    try:
        pres = app.Presentations.Open(deck, ReadOnly=True, WithWindow=False)
        try:
            pres.SaveAs(pdf, 32)  # ppSaveAsPDF
        finally:
            pres.Close()
    finally:
        app.Quit()
    return pdf


if __name__ == "__main__":
    print(convert(sys.argv[1], sys.argv[2]))
