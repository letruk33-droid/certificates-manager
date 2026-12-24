# -*- coding: utf-8 -*-
"""Сборка всех листов: SVG + PDF (+ PNG-превью для проверки)."""
import importlib
import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
OUT_SVG = ROOT / "drawings"
OUT_PDF = ROOT / "pdf"

SHEETS = [
    ("d01_general", "01-obshiy-vid"),
    ("d02_frame", "02-rama"),
    ("d03_front_susp", "03-podveska-perednyaya"),
    ("d04_rear_susp", "04-podveska-zadnyaya"),
    ("d05_steering", "05-rulevoe"),
    ("d06_drivetrain", "06-privod-tormoza"),
    ("d07_cockpit", "07-kokpit-organy"),
    ("d08_cage", "08-karkas-bezopasnosti"),
]


def emit(sheet, name):
    OUT_SVG.mkdir(parents=True, exist_ok=True)
    OUT_PDF.mkdir(parents=True, exist_ok=True)
    svg = OUT_SVG / (name + ".svg")
    pdf = OUT_PDF / (name + ".pdf")
    sheet.to_svg(str(svg))
    sheet.to_pdf(str(pdf))
    return svg, pdf


def main(only=None):
    os.chdir(HERE)
    sys.path.insert(0, str(HERE))
    made = []
    for mod, name in SHEETS:
        if only and mod not in only:
            continue
        try:
            m = importlib.import_module(mod)
        except ModuleNotFoundError:
            continue
        sheet = m.build()
        svg, pdf = emit(sheet, name)
        made.append((svg, pdf))
        print("ok  %-24s %s" % (name, pdf.name))
    return made


def preview(pdf_path, png_path, dpi=110):
    import pymupdf
    doc = pymupdf.open(str(pdf_path))
    page = doc[0]
    pix = page.get_pixmap(dpi=dpi)
    pix.save(str(png_path))
    doc.close()


if __name__ == "__main__":
    args = sys.argv[1:]
    only = args if args else None
    main(only)
