"""Generate a local, fetch-free comparison page from an explicit candidate list."""

import argparse
import json
from pathlib import Path


def gallery(manifest):
    config = json.loads(manifest.read_text())
    for case in config["cases"]:
        dest = manifest.parent / case["path"]
        case["pages"] = json.loads((dest / "review.json").read_text())["pages"]
        case["source"] = next(
            (
                p.name
                for p in dest.glob("build.*")
                if p.suffix in (".py", ".js", ".mjs")
            ),
            "response.txt",
        )
        for page in range(1, len(case["pages"]) + 1):
            if not (dest / f"{page:02}.jpg").exists():
                raise FileNotFoundError(dest)
    template = Path(__file__).with_name("gallery.html").read_text()
    data = json.dumps(config, ensure_ascii=False).replace("<", r"\u003c")
    manifest.with_suffix(".html").write_text(template.replace("/*DATA*/", data))


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("manifest", type=Path)
    gallery(parser.parse_args().manifest)
