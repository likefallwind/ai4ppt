"""Apply an explicit, recorded set of model-proposed text edits to a new candidate."""

import argparse
import json
import re
from pathlib import Path

from .api import call, save


def patch(text, response):
    edits = json.loads(re.sub(r"^\s*```(?:json)?\s*|\s*```\s*$", "", response))
    for edit in edits:
        old, new = edit["old"], edit["new"]
        if not old or old not in text:
            raise ValueError("edit target missing: " + old[:100])
        text = text.replace(old, new)
    return text


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("prev", type=Path)
    parser.add_argument("dest", type=Path)
    parser.add_argument("--feedback", type=Path)
    args = parser.parse_args()
    prev = args.prev
    src = (prev / "response.txt").read_text()
    model = json.loads((prev / "request.json").read_text())["model"]
    feedback = (args.feedback or prev / "build.log").read_text()
    prompt = f"""修复以下模型生成的课件源文件。保留全部未涉及的内容、文件格式、页数、备注及输出路径。只返回 JSON 数组，如 [{{"old":"精确原文","new":"替换内容"}}]，按顺序做全文字符串替换，可用短前缀。不要解释。避免重复同类错误。JS 环境 PptxGenJS 4.0.1，ShapeType 和 ChartType 属于实例。反馈如下：
{feedback[-8000:]}
源码如下：
{src}"""
    call(args.dest, model, prompt, 8192)
    edits = args.dest / "edits.txt"
    (args.dest / "response.txt").rename(edits)
    save(args.dest / "parent.json", {"attempt": prev.name, "feedback": feedback})
    try:
        updated = patch(src, edits.read_text())
    except (ValueError, KeyError, TypeError) as exc:
        (args.dest / "patch_error.txt").write_text(str(exc))
        raise
    (args.dest / "response.txt").write_text(updated)


if __name__ == "__main__":
    main()


def assisted(prev, dest, edits):
    dest.mkdir()
    save(dest / "edits.txt", edits)
    updated = patch(
        (prev / "response.txt").read_text(), (dest / "edits.txt").read_text()
    )
    save(
        dest / "result.json",
        {"finish": "stop", "kind": "codex-assisted", "parent": prev.name},
    )
    (dest / "response.txt").write_text(updated)
