"""Collect one source candidate per invocation. Never execute model output."""
import argparse
import datetime
import hashlib
import json
import os
from pathlib import Path
import time
import urllib.request
import urllib.error

parser = argparse.ArgumentParser()
parser.add_argument("run", type=Path)
parser.add_argument("route", choices=["open", "py", "js"])
parser.add_argument("--model", choices=["deepseek-v4.1-flash", "glm-5.3-flash"], default="deepseek-v4.1-flash")
parser.add_argument("--probe", action="store_true")
args = parser.parse_args()
lesson = Path(__file__).with_name("xor.md").read_text()
route = {"open":"可自由选择语言和实现方式。", "py":"请用 python-pptx 直接创建原生对象。", "js":"请用 PptxGenJS 直接创建原生对象。"}[args.route]
scope = "完整制作以上 10 页。" if not args.probe else "只制作上面第 3、5、6、8 项，共 4 页，保持此顺序。"
prompt = lesson + f"""
{scope}制作专业美观、清晰易读的 16:9 PPTX。全部视觉内容编程创建，文字、示意图、表格和图表均须在 PowerPoint 中按用途编辑，相关元素合理分组。禁用图片、外部素材、截图和栅格化。
{route}可用环境为 Python 3.12、python-pptx 1.0.2、Node.js 22、pptxgenjs 4.0.1、Noto Sans CJK SC。仅返回一个完整可直接运行的源码文件，写出当前目录 deck.pptx。不要 Markdown 或额外说明。不要访问网络、调用外部命令或读取本地资料。"""
body = dict(model=args.model, messages=[dict(role="user", content=prompt)],
            max_tokens=9000 if args.probe else 16000, thinking={"type":"disabled"})
key = os.environ["GATEWAY_KEY"]
req = urllib.request.Request("http://127.0.0.1:8111/v1/chat/completions", data=json.dumps(body).encode(),
                             headers={"Authorization":"Bearer "+key,"Content-Type":"application/json"})
args.run.mkdir(parents=True, exist_ok=False)
def save(name, data):
    (args.run/name).write_text(json.dumps(data, ensure_ascii=False, indent=2)+"\n")
save("request.json",body)
meta = dict(start=datetime.datetime.now(datetime.timezone.utc).isoformat(), route=args.route,
            lesson_sha256=hashlib.sha256(lesson.encode()).hexdigest(), cost=None)
t = time.monotonic()
try:
    with urllib.request.build_opener(urllib.request.ProxyHandler({})).open(req, timeout=310) as r:
        result = json.load(r)
    choice = result["choices"][0]
    meta.update(model=result["model"],usage=result.get("usage"),finish=choice["finish_reason"])
    (args.run/"source.txt").write_text(choice["message"]["content"])
except Exception as exc:
    meta["error"] = str(exc)
    if isinstance(exc, urllib.error.HTTPError):
        try:
            meta["code"] = json.load(exc)["error"]["code"]
        except (ValueError, KeyError, TypeError):
            pass
    raise
finally:
    meta["seconds"] = round(time.monotonic()-t,2)
    save("result.json",meta)
    print(meta, flush=True)
