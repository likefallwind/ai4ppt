"""Prepare pinned, unmodified upstream checkouts and JS runtime."""

import json
import subprocess

from .generate import ROOT

LAB = ROOT / "lab"


def prepare():
    for name, (repo, sha, *paths) in json.loads(
        (LAB / "upstream.json").read_text()
    ).items():
        dest = ROOT / ".upstream" / name
        git = ["git", "-C", dest]
        if not dest.exists():
            dest.mkdir(parents=True)
            subprocess.run([*git, "init", "-q"], check=True)
            subprocess.run(
                [*git, "remote", "add", "origin", f"https://github.com/{repo}.git"],
                check=True,
            )
            subprocess.run(
                [*git, "sparse-checkout", "set", "--cone", *paths], check=True
            )
            subprocess.run(
                [*git, "fetch", "--filter=blob:none", "--depth=1", "origin", sha],
                check=True,
            )
            subprocess.run([*git, "checkout", "--detach", sha], check=True)
        if (
            subprocess.check_output([*git, "rev-parse", "HEAD"], text=True).strip()
            != sha
        ):
            raise ValueError(
                f"{dest}: unexpected revision, preserve existing checkout before updating"
            )
        for folder in paths:
            if not (dest / folder).is_dir():
                raise FileNotFoundError(dest / folder)
    subprocess.run(
        [
            "npm",
            "ci",
            "--prefix",
            str(LAB),
            "--no-fund",
            "--no-audit",
            "--ignore-scripts",
        ],
        check=True,
    )


if __name__ == "__main__":
    prepare()
