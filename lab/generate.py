import argparse
import hashlib
import json
import subprocess
from pathlib import Path

from .api import call, save

ROOT = Path(__file__).resolve().parents[1]
ROUTES = Path(__file__).parent / "routes"


def prompt_for(config, lesson, pages):
    refs = config.get("references", [])
    source = ROOT / ".upstream" / config.get("upstream", "")
    prefix = "".join(
        f"--- {file} ---\n{(source / file).read_text()}\n" for file in refs
    )
    if prefix:
        prefix += "\n以上是制作参考，优先遵守以下实际课件任务及输出约定。\n"
    prompt = (
        prefix
        + lesson
        + f"""
完整制作以上 {pages} 页。制作专业美观、清晰易读的 16:9 PPTX。全部视觉内容编程创建，文字、示意图、表格和图表均须在 PowerPoint 中按用途编辑，相关元素合理分组。禁用图片、外部素材、截图和栅格化。
{config["instruction"]}"""
    )
    if config["format"] != "svg":
        prompt += "可用环境为 Python 3.12、python-pptx 1.0.2、Node.js 22、pptxgenjs 4.0.1、Noto Sans CJK SC。仅返回一个完整可直接运行的源码文件，写出当前目录 deck.pptx。不要 Markdown 或额外说明。不要访问网络、调用外部命令或读取本地资料。"
    return prompt


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("route", choices=[p.stem for p in ROUTES.glob("*.json")])
    parser.add_argument("run", type=Path)
    parser.add_argument("--lesson", type=Path, default=ROOT / "pilot/xor.md")
    parser.add_argument("--pages", type=int, default=10)
    parser.add_argument("--limit", type=int, default=65536)
    parser.add_argument("--model", default="deepseek-v4.1-flash")
    parser.add_argument("--dry-run", action="store_true")
    args = parser.parse_args()
    config = json.loads((ROUTES / (args.route + ".json")).read_text())
    lesson = args.lesson.read_text()
    prompt = prompt_for(config, lesson, args.pages)
    if args.dry_run:
        print(prompt)
        return
    args.run.mkdir(exist_ok=False, parents=True)
    (args.run / "lesson.md").write_text(lesson)
    if "upstream" in config:
        repo = ROOT / ".upstream" / config["upstream"]
        config["commit"] = subprocess.check_output(
            ["git", "-C", repo, "rev-parse", "HEAD"], text=True
        ).strip()
    save(
        args.run / "run.json",
        {
            "route": args.route,
            "config": config,
            "pages": args.pages,
            "lesson_sha256": hashlib.sha256(lesson.encode()).hexdigest(),
        },
    )
    call(args.run / "01", args.model, prompt, args.limit)


if __name__ == "__main__":
    main()
