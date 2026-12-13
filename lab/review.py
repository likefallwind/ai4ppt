"""Local rendering and structure checks for an existing candidate."""

import argparse
import json
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from zipfile import ZipFile

import pymupdf
from pptx import Presentation

from .api import save
from .generate import ROOT


def inspect(path):
    deck = Presentation(path)
    pages = []
    for slide in deck.slides:
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        counts = {
            tag: len(slide._element.findall(".//{*}" + tag))
            for tag in (
                "sp",
                "tbl",
                "chart",
                "pic",
                "grpSp",
                "cxnSp",
                "stCxn",
                "endCxn",
            )
        }
        pages.append(dict(notes=notes, **counts))
    with ZipFile(path) as archive:
        books = [f for f in archive.namelist() if f.endswith(".xlsx")]
    return {
        "pages": pages,
        "workbooks": books,
        "ratio": deck.slide_width / deck.slide_height,
    }


def review(dest):
    start = time.monotonic()
    path = dest / "deck.pptx"
    result = inspect(path)
    tools = ROOT / ".upstream/skills/skills/pptx/scripts"
    recipes = ROOT / ".upstream/slide-recipes/skills/slide-recipes/scripts"
    for name, script in [
        ("validate", tools / "office/validate.py"),
        ("content", tools / "slide_text.py"),
        ("editable", recipes / "pptx-editable-check.py"),
    ]:
        with (dest / (name + ".log")).open("w") as log:
            check = subprocess.run(
                [sys.executable, script, path],
                stdout=log,
                stderr=subprocess.STDOUT,
                check=False,
                timeout=90,
            )
            result[name + "_exit"] = check.returncode
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(
            [
                "libreoffice",
                "-env:UserInstallation=" + Path(tmp).as_uri(),
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                tmp,
                path,
            ],
            timeout=90,
            check=True,
        )
        with pymupdf.open(str(Path(tmp) / "deck.pdf")) as pdf:
            if len(pdf) != len(result["pages"]):
                raise ValueError("PDF slide count mismatch")
            for n, page in enumerate(pdf, 1):
                scale = 1280 / page.rect.width
                pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale))
                pix.save(str(dest / f"{n:02}.jpg"), jpg_quality=88)
        (dest / "deck.pdf").write_bytes((Path(tmp) / "deck.pdf").read_bytes())
    result["seconds"] = round(time.monotonic() - start, 2)
    result["renderer"] = subprocess.check_output(
        ["libreoffice", "--version"], text=True
    ).strip()
    expected = json.loads((dest.parent / "run.json").read_text())["pages"]
    result["expected_pages"] = expected
    save(dest / "review.json", result)
    failed = [
        name for name, value in result.items() if name.endswith("_exit") and value
    ]
    if (
        failed
        or len(result["pages"]) != expected
        or not all(p["notes"].strip() for p in result["pages"])
    ):
        raise ValueError(
            f"failed checks {failed} or missing pages/notes, see {dest}/review.json"
        )
    print(
        dest,
        "slides",
        len(result["pages"]),
        "expected",
        expected,
        "notes",
        sum(bool(p["notes"].strip()) for p in result["pages"]),
        {
            tag: sum(p[tag] for p in result["pages"])
            for tag in ("tbl", "chart", "pic", "grpSp", "cxnSp", "stCxn", "endCxn")
        },
        "books",
        len(result["workbooks"]),
        "validator",
        result["validate_exit"],
        flush=True,
    )


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("paths", nargs="+", type=Path)
    for dest in parser.parse_args().paths:
        review(dest.resolve())
