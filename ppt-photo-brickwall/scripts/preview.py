#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把生成的砖墙页渲染成 PNG，用来肉眼验收砖缝是否均匀、边界是否齐平。

用法:
    python3 preview.py 砖块图片墙.pptx [-o preview.png] [--open]

注意: slidep 会按输出路径缓存，重复用同一个文件名可能拿到旧图，
所以默认每次生成带时间戳的新文件名。
"""
import argparse
import os
import subprocess
import sys
import tempfile
import time


def render(pptx, out, slide=1):
    cmd = ["slidep", "screenshot", pptx, "--page-index", str(slide - 1), "--out", out]
    msg = ""
    for attempt in range(3):
        p = subprocess.run(cmd, capture_output=True, text=True)
        msg = (p.stdout or "") + (p.stderr or "")
        if p.returncode == 0 and os.path.exists(out) and os.path.getsize(out) > 1000:
            return out, msg
        time.sleep(0.6)
    return None, msg


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--slide", type=int, default=1, help="页码，从 1 开始（本 skill 输出只有 1 页）")
    ap.add_argument("-o", "--out")
    ap.add_argument("--open", action="store_true")
    a = ap.parse_args()

    out = a.out or os.path.join(tempfile.gettempdir(),
                                "brick_%d.png" % int(time.time() * 1000))
    got, msg = render(a.pptx, out, a.slide)
    if not got:
        print("渲染失败（确认 slidep 可用 / 文件未被占用）:\n" + msg[-500:])
        sys.exit(1)
    print(got)
    if a.open and sys.platform == "darwin":
        subprocess.run(["open", got])


if __name__ == "__main__":
    main()
