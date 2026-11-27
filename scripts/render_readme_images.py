"""Rasterise the README images into docs/img/.

Called by scripts/export_readme_images.ps1 with the folder of sheet PDFs it exported from
the saved workbook. Also renders the shipped PDF reports. Needs PyMuPDF and Pillow.
"""
from pathlib import Path
import sys

import pymupdf
from PIL import Image, ImageChops

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "docs" / "img"
PAD = 28


def render(pdf, target, dpi=200, max_width=1800):
    doc = pymupdf.open(pdf)
    pix = doc[0].get_pixmap(dpi=dpi, alpha=False)
    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    box = ImageChops.difference(img, Image.new("RGB", img.size, "white")).getbbox()
    if box:
        l, t, r, b = box
        img = img.crop((max(l - PAD, 0), max(t - PAD, 0), min(r + PAD, img.width), min(b + PAD, img.height)))
    if img.width > max_width:
        img = img.resize((max_width, round(img.height * max_width / img.width)), Image.LANCZOS)
    img.save(target, optimize=True)
    print(f"  {Path(pdf).name} -> docs/img/{target.name} {img.size}")


def main(sheet_folder):
    OUT.mkdir(parents=True, exist_ok=True)
    for pdf in sorted(Path(sheet_folder).glob("*.pdf")):
        render(pdf, OUT / (pdf.stem + ".png"))
    reports = {
        "reports/Valuation_Case.pdf": "valuation-case.png",
        "reports/ACME_Annual_Review.pdf": "annual-report.png",
        "reports/Peer_Comparison.pdf": "peer-comparison.png",
        "screenshots/Dashboard.pdf": "dashboard.png",
        "screenshots/Home.pdf": "home.png",
    }
    for src, name in reports.items():
        render(ROOT / src, OUT / name)


if __name__ == "__main__":
    main(sys.argv[1])
