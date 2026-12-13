"""Run a configurable suite or rebuild saved candidates with no model calls."""

import argparse
import json
import shutil
import subprocess
import sys
from pathlib import Path

from .api import save
from .build import build
from .generate import ROOT, ROUTES, prompt_for
from .review import review


def replay(saved, dest):
    dest.mkdir(parents=True, exist_ok=False)
    for name in ("run.json", "lesson.md"):
        shutil.copy(saved.parent / name, dest)
    candidate = dest / "01"
    candidate.mkdir()
    result = json.loads((saved / "result.json").read_text())
    if result.get("finish") != "stop" or result.get("error"):
        raise ValueError("cannot replay incomplete output")
    shutil.copy(saved / "response.txt", candidate)
    save(candidate / "result.json", {"kind": "replay", "finish": "stop"})
    save(dest / "replay.json", {"source": str(saved), "model_calls": 0})
    build(dest, "01")
    review(candidate)


def run(config, base, live, selected):
    lesson = ROOT / config["lesson"]
    routes = selected or config["routes"]
    if not set(routes).issubset(config["routes"]):
        raise ValueError("unknown route")
    for name in routes:
        route = json.loads((ROUTES / (name + ".json")).read_text())
        prompt = prompt_for(route, lesson.read_text(), config["pages"])
        print(name, config["model"], len(prompt), "characters", flush=True)
    if not live:
        return
    base.mkdir(parents=True, exist_ok=False)
    save(base / "suite.json", {**config, "routes": routes})
    failed = []
    for name in routes:
        dest = base / name
        command = [
            sys.executable,
            "-m",
            "lab.generate",
            name,
            str(dest),
            "--lesson",
            str(lesson),
            "--model",
            config["model"],
            "--limit",
            str(config["limit"]),
            "--pages",
            str(config["pages"]),
        ]
        subprocess.run(command, check=True)
        try:
            build(dest, "01")
            review(dest / "01")
        except (ValueError, OSError, subprocess.SubprocessError) as error:
            failed.append(name)
            (dest / "failure.txt").write_text(str(error))
    if failed:
        raise SystemExit("build/review failed: " + ", ".join(failed))


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("output", type=Path)
    parser.add_argument("--config", type=Path, default=ROOT / "lab/p0.json")
    parser.add_argument("--only", nargs="+")
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--live", action="store_true")
    mode.add_argument("--replay", type=Path, nargs="+")
    args = parser.parse_args()
    if args.replay:
        for saved in args.replay:
            replay(saved, args.output.resolve() / saved.parent.name)
    else:
        run(
            json.loads(args.config.read_text()),
            args.output.resolve(),
            args.live,
            args.only,
        )
