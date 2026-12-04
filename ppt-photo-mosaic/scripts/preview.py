#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""渲染某一页为 PNG，用于人工/模型验收排布效果。

用法:
    python3 preview.py deck.pptx --slide 12 [-o preview.png] [--open]

注意: slidep 会按输出路径缓存关键帧，重复用同一个文件名会拿到旧图，
所以本脚本默认每次生成带时间戳的新文件名。
"""
import argparse
import os
import subprocess
import sys
import tempfile
import time


def render(pptx, slide, out):
    cmd = ["slidep", "screenshot", pptx, "--page-index", str(slide - 1), "--out", out]
    for attempt in range(3):
        p = subprocess.run(cmd, capture_output=True, text=True)
        msg = (p.stdout or "") + (p.stderr or "")
        if p.returncode == 0 and os.path.exists(out) and os.path.getsize(out) > 1000:
            return out, msg
        if "not open" in msg.lower() or "presentation" in msg.lower() or attempt == 0:
            time.sleep(0.6)
            continue
        break
    return None, msg


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--slide", type=int, required=True, help="页码，从 1 开始")
    ap.add_argument("-o", "--out")
    ap.add_argument("--open", action="store_true")
    a = ap.parse_args()

    out = a.out or os.path.join(tempfile.gettempdir(),
                                "slide%d_%d.png" % (a.slide, int(time.time() * 1000)))
    got, msg = render(a.pptx, a.slide, out)
    if not got:
        print("渲染失败（确认 slidep 可用 / 文件未被占用）:\n" + msg[-500:])
        sys.exit(1)
    print(got)
    if a.open and sys.platform == "darwin":
        subprocess.run(["open", got])


if __name__ == "__main__":
    main()
