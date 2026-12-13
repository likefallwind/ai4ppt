"""Build model output offline. The untrusted script sees only its source and runtime libraries."""

import argparse
import json
import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from zipfile import ZipFile

from .api import save
from .generate import ROOT


def extract(raw, fmt):
    code = raw.strip()
    match = re.fullmatch(r"```[\w.+-]*\s*\n(.*)\n```", code, re.DOTALL)
    if match:
        code = match[1]
    if fmt == "auto":
        if re.search(r"^(?:from pptx|import pptx)", code, re.MULTILINE):
            fmt = "py"
        elif "pptxgenjs" in code:
            fmt = "mjs" if re.search(r"^import ", code, re.MULTILINE) else "js"
        else:
            raise ValueError("Unsupported source language")
    if fmt not in ("js", "mjs", "py"):
        raise ValueError("Unsupported format")
    return fmt, code + "\n"


def sandbox(source, dest):
    python = source.suffix == ".py"
    image = (
        "python:3.12-slim@sha256:5b5fe805d367f8f5a359ded6ab2652b7f9a206453ee6ee789c0045ba6ec15016"
        if python
        else "node:22-bookworm-slim@sha256:bb1bfa8eeb0ecbb463fc52f1b689d147b73f53cc57ab6cf0d22eb27504e27070"
    )
    cmd = [
        "docker",
        "run",
        "--rm",
        "--network=none",
        "--read-only",
        "--cap-drop=ALL",
        "--security-opt=no-new-privileges",
        "--user=65534:65534",
        "--memory=768m",
        "--pids-limit=32",
        "--cpus=1",
        "--tmpfs=/out:rw,noexec,nosuid,size=48m,mode=1777",
        "--tmpfs=/tmp:rw,noexec,nosuid,size=32m,mode=1777",
        "-w",
        "/out",
        "-v",
        f"{source.parent}:/src:ro",
    ]
    if python:
        deps = Path(sys.prefix) / "lib/python3.12/site-packages"
        cmd += ["-v", f"{deps}:/libs:ro", "-e", "PYTHONPATH=/libs"]
    else:
        cmd += ["-v", f"{ROOT}/lab/node_modules:/node_modules:ro"]
    runner = "python" if python else "node"
    cmd += [
        image,
        "sh",
        "-ec",
        f"timeout 60 {runner} /src/{source.name} >&2; test -f deck.pptx; test ! -L deck.pptx; cat deck.pptx",
    ]
    with (dest / "build.log").open("wb") as err, tempfile.TemporaryFile() as out:
        subprocess.run(cmd, stdout=out, stderr=err, timeout=90, check=True)
        with ZipFile(out) as z:
            if (
                sum(i.file_size for i in z.infolist()) > 100_000_000
                or "ppt/presentation.xml" not in z.namelist()
            ):
                raise ValueError("unexpected PPTX")
        out.seek(0)
        with (dest / "deck.pptx").open("wb") as f:
            shutil.copyfileobj(out, f)


def build(run, attempt):
    meta = json.loads((run / "run.json").read_text())
    dest = run / attempt
    result = json.loads((dest / "result.json").read_text())
    if result.get("error") or result.get("finish") != "stop":
        raise ValueError("incomplete model response")
    if (dest / "deck.pptx").exists():
        raise FileExistsError("use a fresh attempt directory")
    raw = (dest / "response.txt").read_text()
    fmt = meta["config"]["format"]
    t = time.monotonic()
    try:
        if fmt == "svg":
            from .master import export

            export(raw, meta["pages"], dest)
        else:
            fmt, code = extract(raw, fmt)
            source = dest / ("build." + fmt)
            source.write_text(code)
            with tempfile.TemporaryDirectory() as d:
                folder = Path(d)
                folder.chmod(0o755)
                shutil.copy(source, folder)
                config = meta["config"]
                for target, relative in config.get("runtime_files", {}).items():
                    target_path = folder / target
                    if not target_path.resolve().is_relative_to(folder):
                        raise ValueError("invalid build path")
                    upstream = (ROOT / ".upstream" / config["upstream"]).resolve()
                    file = (upstream / relative).resolve()
                    if not file.is_relative_to(upstream):
                        raise ValueError("invalid upstream file")
                    target_path.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy(file, target_path)
                sandbox(folder / source.name, dest)
    finally:
        save(
            dest / "build.json",
            {
                "seconds": round(time.monotonic() - t, 2),
                "built": (dest / "deck.pptx").exists(),
            },
        )


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("run", type=Path)
    p.add_argument("attempt", nargs="?", default="01")
    a = p.parse_args()
    build(a.run.resolve(), a.attempt)
