"""Batch adapter to PPT Master's Quick SVG checker, notes splitter and native exporter."""

import re
import subprocess
import sys

from defusedxml import ElementTree

from .generate import ROOT


def pages_from(raw, count):
    pages = re.findall(r"(<svg\b.*?</svg>)\s*<notes>(.*?)</notes>", raw, re.DOTALL)
    if len(pages) != count:
        raise ValueError(f"Expected {count} SVG/notes pairs, got {len(pages)}")
    for svg, note in pages:
        if not note.strip():
            raise ValueError("empty notes")
        for item in ElementTree.fromstring(svg).iter():
            if item.tag.split("}")[-1] in (
                "script",
                "image",
                "foreignObject",
                "style",
                "use",
            ):
                raise ValueError("forbidden element")
            for key, val in item.attrib.items():
                if key.endswith("href") or re.search(r"url\((?!#)", val):
                    raise ValueError("external references forbidden")
    return pages


def export(raw, count, dest):
    pages = pages_from(raw, count)
    scripts = ROOT / ".upstream/ppt-master/skills/ppt-master/scripts"
    with (dest / "build.log").open("w") as log:

        def tool(name, *args):
            print(name, *args, file=log, flush=True)
            subprocess.run(
                [sys.executable, scripts / (name + ".py"), *args],
                stdout=log,
                stderr=subprocess.STDOUT,
                timeout=90,
                check=True,
            )

        tool("attribution_guard")
        tool("project_manager", "init", "lesson", "--dir", dest, "--quick-generate")
        (project,) = dest.glob("lesson_*")
        folder = project / "svg_output"
        for n, (svg, note) in enumerate(pages, 1):
            (folder / f"{n:03}_page.svg").write_text(svg)
            if n == count or (count >= 7 and n == 5):
                tool("compact_svg_styles", folder, "--inplace")
                tool("compact_svg_coordinates", folder, "--inplace")
                tool("stamp_native_fallbacks", folder, "--write")
                tool(
                    "svg_quality_checker",
                    project,
                    "--quick-generate",
                    "--canonical-authoring",
                    "--stage",
                    "final" if n == count else "early",
                    "--json",
                )
        (project / "notes").mkdir(exist_ok=True)
        (project / "notes/total.md").write_text(
            "\n\n---\n\n".join(
                f"# Slide {n}\n\n{note}" for n, (_, note) in enumerate(pages, 1)
            )
        )
        tool("total_md_split", project)
        tool(
            "svg_to_pptx",
            project,
            "--quick-generate",
            "--with-notes",
            "--native-charts-and-tables",
            "-o",
            dest / "deck.pptx",
        )
