"""Record one gateway call in a new directory. Preserve partial streams."""

import datetime
import json
import os
import time
import urllib.error
import urllib.request
from pathlib import Path


def save(path, value):
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n")


def call(folder: Path, model, prompt, limit):
    request = {
        "model": model,
        "messages": [{"role": "user", "content": prompt}],
        "stream": True,
        "stream_options": {"include_usage": True},
        "thinking": {"type": "disabled"},
        "max_tokens": limit,
    }
    req = urllib.request.Request(
        "http://127.0.0.1:8111/v1/chat/completions",
        data=json.dumps(request).encode(),
        headers={
            "Content-Type": "application/json",
            "Authorization": "Bearer " + os.environ["GATEWAY_KEY"],
        },
    )
    folder.mkdir(parents=True, exist_ok=False)
    save(folder / "request.json", request)
    start = time.monotonic()
    meta = {"start": datetime.datetime.now(datetime.UTC).isoformat(), "cost": None}
    try:
        client = urllib.request.build_opener(urllib.request.ProxyHandler({}))
        with (
            client.open(req, timeout=310) as response,
            (folder / "response.txt").open("w") as out,
        ):
            for line in response:
                if time.monotonic() - start > 900:
                    raise TimeoutError("stream exceeded 15 min")
                if not line.startswith(b"data:"):
                    continue
                data = line[5:].strip()
                if data == b"[DONE]":
                    break
                event = json.loads(data)
                if event.get("error"):
                    raise RuntimeError(event["error"].get("code", "stream error"))
                if event.get("model"):
                    meta["model"] = event["model"]
                if event.get("usage"):
                    meta["usage"] = event["usage"]
                for choice in event.get("choices", []):
                    out.write(choice.get("delta", {}).get("content") or "")
                    if choice.get("finish_reason"):
                        meta["finish"] = choice["finish_reason"]
        if meta.get("finish") != "stop":
            raise RuntimeError("incomplete response")
    except Exception as exc:
        meta["error"] = str(exc)
        if isinstance(exc, urllib.error.HTTPError):
            try:
                meta["code"] = json.load(exc)["error"]["code"]
            except (ValueError, KeyError, TypeError):
                pass
        raise
    finally:
        meta["seconds"] = round(time.monotonic() - start, 2)
        save(folder / "result.json", meta)
        print(meta, flush=True)
