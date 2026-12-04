#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""按"椭圆包络"生成图片排布坐标（不写 PPT，只出 plan.json）。

用法:
    python3 layout.py recipe.json --pptx deck.pptx --slide 12 -o plan.json
    python3 layout.py recipe.json --aspects '{"rIdA":1.578}' -o plan.json

recipe.json 结构:
{
  "area":   [44, 176, 820, 294],        可放图片的区域 [x, y, w, h]，单位 pt
  "ellipse": {"ry": 132, "rx_scale": 0.97, "cut": 0.5},
  "rows": [
    {"role": "top",    "h": 56, "overlap": 26, "ids": ["rIdA", "rIdB"]},
    {"role": "big",    "h": [104, 132, 114], "gap": 22, "ids": ["rIdC", "rIdD", "rIdE"]},
    {"role": "bottom", "h": 62, "overlap": 12, "ids": ["rIdF", "rIdG"]},
    {"role": "end",    "h": 56, "ids": ["rIdH"]}
  ],
  "rotate": 0,
  "jitter": 0,
  "z": {"big": 2, "top": 1, "bottom": 1, "end": 1}
}

role 说明:
  big     中间一行，高度可以是单值或列表（列表用于"两侧矮、中间高"的渐变，消除竖直墙）
  top     压在 big 上方的一排，越靠两端越下沉（椭圆上弧）
  bottom  压在 big 下方的一排，越靠两端越上抬（椭圆下弧）
  end     左右两端各一张，垂直居中，用于把椭圆"尖"补出来

宽度永远 = 高度 × 原图宽高比，不会拉伸图片。
"""
import argparse
import json
import math
import sys
import subprocess
import os

EMU = 12700.0


def load_aspects(args):
    asp, names, pics = {}, {}, []
    if args.pptx:
        here = os.path.dirname(os.path.abspath(__file__))
        out = subprocess.run(
            [sys.executable, os.path.join(here, "inspect_slide.py"), args.pptx, "--slide", str(args.slide)],
            capture_output=True, text=True)
        if out.returncode != 0:
            raise SystemExit("读取 pptx 失败: " + out.stdout[:400])
        data = json.loads(out.stdout)
        pics = data["pictures"]
        for p in pics:
            if p.get("aspect"):
                asp[p["rid"]] = p["aspect"]
        names = {p["rid"]: p["name"] for p in pics}
    if args.aspects:
        asp.update(json.loads(args.aspects))
    return asp, names, pics


def auto_recipe(pics, args):
    """从该页图片自动推导一份 recipe：面积最大的 N 张当 big，其余按宽高比分流到上下排。"""
    if args.ids:
        want = [x.strip() for x in args.ids.split(",") if x.strip()]
        usable = [p for p in pics if p["rid"] in want]
        if len(usable) < len(want):
            missing = set(want) - {p["rid"] for p in usable}
            print("警告: 这些 rId 在本页没找到 -> %s" % ",".join(missing))
    else:
        usable = [p for p in pics
                  if p.get("aspect")
                  and p.get("w", 0) >= args.min_size
                  and p.get("h", 0) >= args.min_size]
    if not usable:
        raise SystemExit("该页没有满足条件的图片（可调小 --min-size 或用 --ids 指定）")
    skipped = len(pics) - len(usable)
    if skipped:
        print("已忽略 %d 张小于 %.0fpt 的图片（多为图标/装饰）" % (skipped, args.min_size))
    if args.ids:
        big_ids = [p["rid"] for p in usable][:args.big]
    else:
        by_area = sorted(usable, key=lambda p: p.get("w", 0) * p.get("h", 0), reverse=True)
        big_ids = [p["rid"] for p in by_area[:args.big]]
    order = {p["rid"]: p.get("x", 0) for p in usable}
    big_ids.sort(key=lambda r: order.get(r, 0))
    rest = [p for p in usable if p["rid"] not in big_ids]
    rest.sort(key=lambda p: p["aspect"], reverse=True)
    top_ids = [p["rid"] for p in rest[:args.top]]
    bot_ids = [p["rid"] for p in rest[args.top:args.top + args.bottom]]
    left = [p["rid"] for p in rest[args.top + args.bottom:]]

    if args.big_h:
        bh = [float(v) for v in args.big_h.split(",")]
    else:
        n = len(big_ids)
        bk = [0.79, 1.0, 0.86, 0.9, 0.82]
        bh = [round(args.big_main * bk[i] if i < len(bk) else args.big_main * 0.85, 1) for i in range(n)]
    if len(bh) < len(big_ids):
        bh += [bh[-1]] * (len(big_ids) - len(bh))

    rows = [{"role": "top", "h": args.small_h, "overlap": args.overlap_top, "ids": top_ids},
            {"role": "big", "h": bh[:len(big_ids)], "gap": args.gap_big, "ids": big_ids},
            {"role": "bottom", "h": args.small_h_d, "overlap": args.overlap_bottom, "ids": bot_ids}]
    if left:
        rows.append({"role": "end", "h": args.small_h, "ids": left[:2]})
        if len(left) > 2:
            rows[0]["ids"] += left[2:]
    area = [float(v) for v in args.area.split(",")]
    return {"area": area,
            "ellipse": {"ry": args.ry if args.ry else area[3] / 2.0 * 0.9,
                        "rx_scale": 0.97, "cut": args.cut, "tuck": -2},
            "rows": rows}


def hlist(h, n):
    if isinstance(h, (int, float)):
        return [float(h)] * n
    vals = [float(v) for v in h]
    if len(vals) >= n:
        return vals[:n]
    return vals + [vals[-1]] * (n - len(vals))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("recipe", nargs="?", help="recipe.json；用 --auto 时可省略")
    ap.add_argument("--pptx")
    ap.add_argument("--slide", type=int, default=1)
    ap.add_argument("--aspects", help='JSON: {"rIdA": 1.578}')
    ap.add_argument("-o", "--out", default="plan.json")
    ap.add_argument("--auto", action="store_true", help="从该页图片自动推导 recipe")
    ap.add_argument("--area", default="44,176,820,290", help="允许放图区域 x,y,w,h（pt）")
    ap.add_argument("--big", type=int, default=3, help="大图数量")
    ap.add_argument("--top", type=int, default=4, help="上排张数")
    ap.add_argument("--bottom", type=int, default=6, help="下排张数")
    ap.add_argument("--big-h", help="大图高度，逗号分隔，如 104,132,114")
    ap.add_argument("--big-main", type=float, default=132, help="大图基准高度（自动渐变时）")
    ap.add_argument("--small-h", type=float, default=56, help="上排高度")
    ap.add_argument("--small-h-d", type=float, default=62, help="下排高度")
    ap.add_argument("--overlap-top", type=float, default=26)
    ap.add_argument("--overlap-bottom", type=float, default=12)
    ap.add_argument("--gap-big", type=float, default=22)
    ap.add_argument("--cut", type=float, default=0.5, help="两端缩小强度 0~0.6")
    ap.add_argument("--ry", type=float, default=0, help="椭圆半径，0=按区域高度自动")
    ap.add_argument("--min-size", type=float, default=50,
                    help="参与排布的最小边长（pt），过滤图标类小图")
    ap.add_argument("--ids", help="显式指定参与排布的 rId，逗号分隔，按该顺序排")
    a = ap.parse_args()

    asp, names, pics = load_aspects(a)
    if a.auto:
        recipe = auto_recipe(pics, a)
        if not a.recipe:
            a.recipe = "recipe.auto.json"
        json.dump(recipe, open(a.recipe, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        print("自动推导 recipe ->", a.recipe)
    else:
        if not a.recipe:
            raise SystemExit("需要 recipe.json，或加 --auto")
        recipe = json.load(open(a.recipe, encoding="utf-8"))

    ax, ay, aw, ah = [float(v) for v in recipe.get("area", [44, 170, 872, 300])]
    cx, cy = ax + aw / 2.0, ay + ah / 2.0
    ell = recipe.get("ellipse", {})
    RY = float(ell.get("ry", ah / 2.0))
    RX = aw / 2.0 * float(ell.get("rx_scale", 0.97))
    CUT = float(ell.get("cut", 0.5))
    tuck = float(ell.get("tuck", -2))
    rot0 = float(recipe.get("rotate", 0))
    jitter = float(recipe.get("jitter", 0))
    zmap = {"big": 2, "top": 1, "bottom": 1, "end": 1}
    zmap.update(recipe.get("z", {}))

    rows = recipe["rows"]
    bigs = [r for r in rows if r["role"] == "big"]
    if not bigs:
        raise SystemExit("recipe 里必须有 role=big 的行（用来定位椭圆腰部）")
    big = bigs[0]
    big_h = hlist(big.get("h", 120), len(big["ids"]))
    big_gap = float(big.get("gap", 20))
    big_w = [round(h * asp[r], 1) for r, h in zip(big["ids"], big_h)]
    big_span = sum(big_w) + big_gap * (len(big_w) - 1)
    big_limit = aw * float(recipe.get("big_span_ratio", 0.94))
    if big_span > big_limit and recipe.get("fit", True):
        k = big_limit / big_span
        big_h = [h * k for h in big_h]
        big_w = [round(h * asp[r], 1) for r, h in zip(big["ids"], big_h)]
        big_span = sum(big_w) + big_gap * (len(big_w) - 1)
    big_top = cy - max(big_h) / 2.0
    big_bot = cy + max(big_h) / 2.0

    plan = []

    def f(dx):
        return math.sqrt(max(0.0, 1.0 - (min(abs(dx), RX - 1) / RX) ** 2))

    # 中间行
    x = cx - big_span / 2.0
    for i, (rid, h) in enumerate(zip(big["ids"], big_h)):
        w = big_w[i]
        plan.append({"rid": rid, "name": names.get(rid, ""), "aspect": asp[rid],
                     "x": round(x, 1), "y": round(cy - h / 2.0, 1), "w": w, "h": round(h, 1),
                     "rot": rot0, "z": zmap.get("big", 2)})
        x += w + big_gap

    def side_row(row, is_top):
        ids = row["ids"]
        hmax = float(row.get("h", 56))
        ov = float(row.get("overlap", 0))
        cut = float(row.get("cut", CUT))
        # 先用中心位置估算宽度，再按估算宽度排布（与实际渲染基本一致）
        est = []
        for i, rid in enumerate(ids):
            dx = (i - (len(ids) - 1) / 2.0) * 150
            h = hmax * (1 - cut * (1 - f(dx)))
            est.append(h * asp[rid])
        target = aw * float(row.get("span_ratio", recipe.get("side_span_ratio", 0.78)))
        if recipe.get("fit", True):
            for _ in range(4):
                tot = sum(est) - ov * (len(ids) - 1)
                if tot <= target:
                    break
                k = (target + ov * (len(ids) - 1)) / (sum(est) or 1)
                est = [e * k for e in est]
        tot = sum(est) - ov * (len(ids) - 1)
        x = cx - tot / 2.0
        for rid, w0 in zip(ids, est):
            h = hmax * (1 - cut * (1 - f(x + w0 / 2.0 - cx)))
            w = round(h * asp[rid], 1)
            drop = RY - RY * f(x + w / 2.0 - cx)
            y = (big_top + tuck + drop - h) if is_top else (big_bot - tuck - drop)
            plan.append({"rid": rid, "name": names.get(rid, ""), "aspect": asp[rid],
                         "x": round(x, 1), "y": round(y, 1), "w": w, "h": round(h, 1),
                         "rot": rot0, "z": zmap.get("top" if is_top else "bottom", 1)})
            x += w - ov

    for row in rows:
        if row["role"] == "top":
            side_row(row, True)
        elif row["role"] == "bottom":
            side_row(row, False)
        elif row["role"] == "end":
            ids = row["ids"]
            h = float(row.get("h", 56))
            edges = [(ax + 2, -1), (ax + aw - 2, 1)]   # 左端、右端
            for rid, (ex, sign) in zip(ids, edges):
                w = round(h * asp[rid], 1)
                xx = ex if sign < 0 else ex - w
                plan.append({"rid": rid, "name": names.get(rid, ""), "aspect": asp[rid],
                             "x": round(xx, 1), "y": round(cy - h / 2.0, 1), "w": w, "h": round(h, 1),
                             "rot": rot0, "z": zmap.get("end", 1)})

    if jitter:
        seed = int(recipe.get("seed", 7))
        for i, it in enumerate(sorted(plan, key=lambda d: (d["x"], d["z"]))):
            n1 = ((seed * 1103515245 + i * 12345) >> 8) % 1000 / 1000.0 - 0.5
            n2 = ((seed * 22695477 + i * 54321) >> 8) % 1000 / 1000.0 - 0.5
            it["x"] = round(it["x"] + n1 * jitter * 2, 1)
            it["y"] = round(it["y"] + n2 * jitter * 2, 1)
            if it["rot"] == 0 and recipe.get("rotate") is None:
                it["rot"] = round(n1 * 6, 1)

    json.dump(plan, open(a.out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)

    xs = [p["x"] for p in plan]
    xe = [p["x"] + p["w"] for p in plan]
    ys = [p["y"] for p in plan]
    ye = [p["y"] + p["h"] for p in plan]
    print("plan ->", a.out)
    print("  图片数 %d | 包围盒 x %.0f..%.0f  y %.0f..%.0f | 腰部宽 %.0f" %
          (len(plan), min(xs), max(xe), min(ys), max(ye), big_span))
    warn = []
    for p in plan:
        if p["x"] < ax - 1 or p["x"] + p["w"] > ax + aw + 1:
            warn.append("  超宽: %s x=%.0f w=%.0f" % (p["name"] or p["rid"], p["x"], p["w"]))
        if p["y"] < ay - 1 or p["y"] + p["h"] > ay + ah + 1:
            warn.append("  超高: %s y=%.0f h=%.0f" % (p["name"] or p["rid"], p["y"], p["h"]))
    if warn:
        print("\n".join(warn))


if __name__ == "__main__":
    main()
