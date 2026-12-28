#!/usr/bin/env python3
"""Exercise PR 7 structured PDF composition with real multi-page PDFs."""

from __future__ import annotations

import argparse
import json
import tempfile
import os
import sys
sys.dont_write_bytecode = True
os.environ["PYTHONDONTWRITEBYTECODE"] = "1"
import subprocess
from pathlib import Path

from pypdf import PdfReader, PdfWriter
from pypdf.generic import NameObject, ArrayObject, DecodedStreamObject
from PIL import Image, ImageChops
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas


ROOT = Path(__file__).resolve().parents[2]
ENGINE = [str(ROOT / "app/lib/python/python.exe"), "-B", str(ROOT / "app/tools/pdf_engine.py")]


def fixture(mode, source, target):
    if mode == "--encrypt":
        pdf = PdfWriter(clone_from=source)
        pdf.encrypt("userpass", "ownerpass")
        pdf.write(target)
        return
    doc = canvas.Canvas(target, pagesize=A4)
    for i, line in enumerate(Path(source).read_text("utf-8-sig").splitlines()):
        if i and i % 50 == 0:
            doc.showPage()
        doc.drawString(36, 790 - 14 * (i % 50), line)
    doc.save()


def make_source(path: Path, label: str, pages: int) -> None:
    doc = canvas.Canvas(str(path), pagesize=A4)
    for number in range(1, pages + 1):
        doc.setFont("Helvetica-Bold", 24)
        doc.drawString(72, 760, f"{label} page {number}")
        doc.setFont("Helvetica", 11)
        doc.drawString(72, 730, f"source marker: {label.lower()}-{number}")
        doc.showPage()
    doc.save()


def outline_titles(reader: PdfReader) -> list[str]:
    result: list[str] = []

    def walk(nodes: list[object]) -> None:
        for node in nodes:
            if isinstance(node, list):
                walk(node)
            else:
                title = getattr(node, "title", "")
                if title:
                    result.append(str(title))

    walk(reader.outline)
    return result


def check_pixels(work):
    src = work / "rotations.pdf"
    doc = canvas.Canvas(str(src), pagesize=(300, 400))
    for _ in range(6):
        doc.rect(100, 150, 40, 50, fill=1)
        doc.drawInlineImage(Image.new("RGB", (15, 20), "red"), 120, 220)
        doc.linkURL("https://example.invalid", (100, 150, 140, 200))
        doc.showPage()
    doc.save()
    pdf = PdfWriter(clone_from=src)
    for i, rotation in enumerate((0, 0, 90, 180, 270, 0)):
        page = pdf.pages[i]
        if i:
            page.cropbox.lower_left = (15, 40)
            page.cropbox.upper_right = (285, 375)
        page.rotate(rotation)
    state = DecodedStreamObject()
    state.set_data(b"\n1 0 0 1 70 90 cm 0 0 1 1 re W n\n")
    last = pdf.pages[-1]
    last[NameObject("/Contents")] = ArrayObject([last.raw_get("/Contents"), pdf._add_object(state)])
    source = work / "states.pdf"
    pdf.write(source)
    original = PdfReader(source)
    for mode in ("visible", "none", "shift"):
        output = work / f"{mode}.pdf"
        manifest = dict(outputPdf=str(output), pages=[dict(
            sourcePdf=str(source), sourcePageStart=1, sourcePageEnd=6,
            numberingMode="visible" if mode == "visible" else "none",
            punchShiftPt=10 if mode == "shift" else 0, bookmarkTitle="検証用")])
        spec = work / f"{mode}.json"
        spec.write_text(json.dumps(manifest), encoding="utf-8")
        subprocess.run([*ENGINE, "compose", "--manifest", spec], check=True)
        reader = PdfReader(output, strict=True)
        assert outline_titles(reader) == ["検証用"] and reader.outline[0].typ == "/Fit"
        assert reader.get_destination_page_number(reader.outline[0]) == 0
        assert len(reader.pages) == 6
        for a, b in zip(original.pages, reader.pages):
            assert (a.mediabox, a.cropbox, a.rotation) == (b.mediabox, b.cropbox, b.rotation)
            assert b["/Annots"][0].get_object()["/A"]["/URI"] == "https://example.invalid"
            raw = a["/Contents"]
            contents = raw if isinstance(raw, list) else [raw]
            assert [x.get_object()._data for x in contents] == [x.get_object()._data for x in b["/Contents"][1:-1]]
            if mode == "visible":
                assert b["/Resources"]["/Font"]["/F_RB_PG"]["/BaseFont"] == "/Helvetica"
    cmd = """
    $ErrorActionPreference = 'Stop'
    . ./app/tools/PdfEngine.ps1
    Import-RbEngine WinPdfEngine
    foreach ($mode in 'visible','none','shift') {
        [WinPdfEngine]::Raster((Join-Path $env:RB_PIXEL_TEST "$mode.pdf"),$env:RB_PIXEL_TEST,"$mode-",144)
    }
    """
    subprocess.run(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", cmd],
                   env={**os.environ, "RB_PIXEL_TEST": str(work)}, cwd=ROOT, check=True)
    for i in range(1, 7):
        def pixels(mode):
            with Image.open(work / f"{mode}-{i:04d}.png") as im:
                return im.convert("L")
        plain, visible, shifted = map(pixels, ("none", "visible", "shift"))
        w, h = plain.size
        assert (w, h) == ((600, 800) if i == 1 else (670, 540) if i in (3, 5) else (540, 670))
        x, y, r, b = ImageChops.difference(plain, visible).getbbox()
        assert abs(x+r-w) < 8 and 30 <= h-b <= 41 and r-x > b-y >= 7, (i, x, y, r, b)
        def ink(im):
            return im.point(lambda v: 255 if v < 100 else 0).getbbox()
        start, moved = ink(plain), ink(shifted)
        assert abs(moved[0]-start[0] - (20 if i % 2 else -20)) <= 2 and abs(moved[1]-start[1]) <= 1
        print("PASS page", i, "number bounds", (x, y, r, b), "shift", moved[0]-start[0])


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--keep", action="store_true")
    args = parser.parse_args()
    work = Path(tempfile.mkdtemp(prefix="rb-compose-"))
    source_a = work / "alpha.pdf"
    source_b = work / "beta.pdf"
    output = work / "structured.pdf"
    manifest_path = work / "manifest.json"
    make_source(source_a, "Alpha", 3)
    make_source(source_b, "Beta", 2)
    manifest = {
        "schemaVersion": 3,
        "projectId": "PR7",
        "createdAt": "2026-08-06T23:00:00+09:00",
        "outputPdf": str(output),
        "document": {
            "title": "実践資料パック",
            "subtitle": "PR 7 structured composition",
            "targetName": "本体",
        },
        "pageNumber": {"fontSize": 8, "bottomPt": 18, "format": "hyphenated"},
        "pages": [
            {
                "pageId": "alpha-item",
                "title": "Alpha excerpt",
                "bookmarkTitle": "営業部 / Alpha excerpt",
                "sectionId": "source:alpha",
                "sectionTitle": "営業部",
                "sourcePdf": str(source_a),
                "sourcePageStart": 2,
                "sourcePageEnd": 3,
                "numberingMode": "visible",
                "punchShiftPt": 0,
            },
            {
                "pageId": "beta-item",
                "title": "Beta first page",
                "bookmarkTitle": "管理部 / Beta first page",
                "sectionId": "source:beta",
                "sectionTitle": "管理部",
                "sourcePdf": str(source_b),
                "sourcePageStart": 1,
                "sourcePageEnd": 1,
                "numberingMode": "visible",
                "punchShiftPt": 0,
            },
        ],
    }
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    command = [*ENGINE, "compose", "--manifest", str(manifest_path)]
    result = subprocess.run(command, cwd=ROOT, text=True, capture_output=True, encoding="utf-8", errors="replace")
    if result.returncode:
        raise RuntimeError(result.stdout + result.stderr)
    reader = PdfReader(output)
    assert len(reader.pages) == 3, f"expected 3 source pages, got {len(reader.pages)}"
    assert "Alpha page 2" in (reader.pages[0].extract_text() or "")
    assert "Alpha page 3" in (reader.pages[1].extract_text() or "")
    assert "Alpha page 1" not in "\n".join((p.extract_text() or "") for p in reader.pages)
    assert "Beta page 1" in (reader.pages[2].extract_text() or "")
    assert outline_titles(reader) == ["営業部 / Alpha excerpt", "管理部 / Beta first page"]
    print(f"PASS structured composition: {output}")
    print("PASS pageRange selected Alpha 2-3 and Beta 1")
    print("PASS source-only composition without generated cover, TOC, or dividers")
    print("PASS item-derived PDF bookmarks")
    check_pixels(work)
    if not args.keep:
        import shutil
        shutil.rmtree(work)
    return 0


if __name__ == "__main__":
    if len(sys.argv) == 4 and sys.argv[1] in ("--fixture", "--encrypt"):
        fixture(*sys.argv[1:])
    else:
        raise SystemExit(main())
