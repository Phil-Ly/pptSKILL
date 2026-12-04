#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
图片横幅生成器 —— 把一组图片按「等高 / 无缝 / 可整组拖动」摆进一张 16:9 空白页。

产出是一个新的 .pptx（只有一页空白页 + 一条图片横幅），图片是独立的图片对象，
带 PowerPoint 原生裁切（srcRect），并且被组合成一个整体，可以在 PPT 里整组拖动、
整组缩放，也可以取消组合后单张微调。

示例：
  python3 make_banner_ppt.py imgs/*.jpg -o 横幅页.pptx
  python3 make_banner_ppt.py --dir photos --height 1.5 --top 4.4 -o out.pptx
  python3 make_banner_ppt.py --dir photos --rows 2 --height 0.65 --row-gap 0.12 -o 两行.pptx

所有坐标单位默认英寸（in），页宽 13.333in / 页高 7.5in（16:9）。
"""

import argparse
import json
import re
import tempfile
from pathlib import Path
from xml.sax.saxutils import escape

from PIL import Image, ImageOps
from pptx import Presentation
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Emu

EMU_IN = 914400
PAGE_W_IN = 13.3333  # 16:9
PAGE_H_IN = 7.5
DEFAULT_HEIGHT_IN = 1.31  # 常见汇报页底部图片带的经验高度
DEFAULT_TOP_IN = 4.51     # 同一版式下的横幅顶边距
IMG_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff", ".webp"}

ANCHORS = {
    # name: (horizontal_keep_bias, vertical_keep_bias)
    # 0.0 = 保留左边/上边，1.0 = 保留右边/下边，0.5 = 居中
    "center": (0.5, 0.5),
    "left": (0.0, 0.5),
    "right": (1.0, 0.5),
    "top": (0.5, 0.0),
    "bottom": (0.5, 1.0),
}


def emu(inches: float) -> int:
    return int(round(inches * EMU_IN))


def pct(x: float) -> str:
    return f"{x * 100:.1f}%"


def natural_key(path: Path):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", path.name)]


def collect_images(paths, directory) -> list:
    files = []
    if directory:
        d = Path(directory)
        if not d.is_dir():
            raise SystemExit(f"目录不存在：{d}")
        files += [p for p in d.iterdir() if p.suffix.lower() in IMG_EXTS and not p.name.startswith(".")]
        files.sort(key=natural_key)
    for p in paths or []:
        q = Path(p)
        if not q.exists():
            raise SystemExit(f"图片不存在：{q}")
        files.append(q)
    if not files:
        raise SystemExit("没有拿到任何图片（用位置参数或 --dir 指定）")

    # 去重（保持顺序）
    seen, uniq = set(), []
    for f in files:
        key = str(f.resolve())
        if key not in seen:
            seen.add(key)
            uniq.append(f)
    return uniq


def normalize(src: Path, tmpdir: Path):
    """处理手机照片的 EXIF 旋转。返回 (可插入的路径, 显示宽, 显示高)。"""
    with Image.open(src) as im:
        w, h = im.size
        orient = 1
        try:
            orient = im.getexif().get(274, 1) or 1
        except Exception:
            orient = 1
        if orient in (1, 0):
            return src, w, h
        fixed = ImageOps.exif_transpose(im)
        out = tmpdir / (src.stem + "_exif" + (".jpg" if im.format == "JPEG" else src.suffix))
        if out.suffix.lower() in (".jpg", ".jpeg"):
            fixed.convert("RGB").save(out, "JPEG", quality=95)
        else:
            fixed.save(out)
        return out, fixed.size[0], fixed.size[1]


def build_group(pic_elems, x, y, cx, cy, name: str):
    """把若干 <p:pic> 包进一个 grpSp（恒等变换，子坐标与页面坐标一致）。"""
    xml = (
        f"<p:grpSp {nsdecls('p', 'a')}>"
        f'<p:nvGrpSpPr><p:cNvPr id="0" name="{escape(name)}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        f"<p:grpSpPr><a:xfrm>"
        f'<a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/>'
        f'<a:chOff x="{x}" y="{y}"/><a:chExt cx="{cx}" cy="{cy}"/>'
        f"</a:xfrm></p:grpSpPr>"
        f"</p:grpSp>"
    )
    return parse_xml(xml)


def main(argv=None):
    ap = argparse.ArgumentParser(
        description="把一组图片做成等高无缝横幅，放进一张 16:9 空白页的新 PPT。",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    ap.add_argument("images", nargs="*", help="图片路径，按此顺序从左到右")
    ap.add_argument("--dir", "-d", help="从目录取图（按文件名自然排序：2 在 10 前面）")
    ap.add_argument("--out", "-o", default="图片横幅.pptx", help="输出的 pptx 路径")
    ap.add_argument("--height", "-H", type=float, default=DEFAULT_HEIGHT_IN, help="图片统一高度（英寸）")
    ap.add_argument("--top", "-t", type=float, default=DEFAULT_TOP_IN, help="横幅顶边距页面顶部（英寸）")
    ap.add_argument("--page-width", type=float, default=PAGE_W_IN, help="页面宽度（英寸）")
    ap.add_argument("--page-height", type=float, default=PAGE_H_IN, help="页面高度（英寸）")
    ap.add_argument("--overflow", "-x", type=float, default=0.0, help="左右各超出页面多少（英寸，0=刚好铺满）")
    ap.add_argument("--gap", "-g", type=float, default=0.0, help="图与图之间的间隙（英寸，默认 0 无缝）")
    ap.add_argument("--rows", "-r", type=int, default=1, help="分成几行（图片按顺序均分，多出的给前面几行）")
    ap.add_argument("--row-gap", type=float, default=0.12, help="行与行之间的间隙（英寸，仅 --rows>1 生效）")
    ap.add_argument("--anchor", "-a", default="center", choices=sorted(ANCHORS),
                    help="裁切时保留原图的哪个部位")
    ap.add_argument("--fit", default="page", choices=("page", "natural"),
                    help="page=总宽对齐页面宽（必要时裁剪）；natural=保持原比例，宽度随图片而定")
    ap.add_argument("--no-group", action="store_true", help="不组合（默认组合成一组，方便整组拖动）")
    ap.add_argument("--json", action="store_true", help="只输出 JSON 摘要")
    args = ap.parse_args(argv)

    files = collect_images(args.images, args.dir)
    tmpdir = Path(tempfile.mkdtemp(prefix="banner_imgs_"))

    # ---------- 1. 读图，拿显示尺寸 ----------
    items = []
    for f in files:
        path, w, h = normalize(f, tmpdir)
        if w <= 0 or h <= 0:
            raise SystemExit(f"无法读取图片尺寸：{f}")
        items.append({"src": path, "name": f.name, "w": w, "h": h, "a": w / h})

    # ---------- 2. 分行 ----------
    H = emu(args.height)
    gap = emu(args.gap)
    row_gap = emu(args.row_gap)
    n = len(items)
    rows = max(1, min(int(args.rows), n))
    per = [n // rows + (1 if i < n % rows else 0) for i in range(rows)]
    chunks, k = [], 0
    for c in per:
        if c > 0:
            chunks.append(items[k:k + c])
            k += c

    # ---------- 3. 逐行计算版位 ----------
    plan = []
    scales = []
    for r, chunk in enumerate(chunks):
        natural_total = args.height * sum(it["a"] for it in chunk) + args.gap * (len(chunk) - 1)

        if args.fit == "page":
            target_total_in = args.page_width + 2 * args.overflow
            scale = target_total_in / natural_total
            left_in = -args.overflow
        else:
            target_total_in = natural_total
            scale = 1.0
            left_in = (args.page_width - natural_total) / 2
        scales.append(scale)

        # 允许的宽度给间隙：图片均分剩余宽度
        avail = emu(target_total_in) - gap * (len(chunk) - 1)
        if avail <= 0:
            raise SystemExit(f"间隙太大：{len(chunk)} 张图 × {args.gap}in 已超过总宽 {target_total_in}in")
        sum_a = sum(it["a"] for it in chunk)
        row_left = emu(left_in)
        row_top = emu(args.top) + r * (H + row_gap)
        cursor = row_left
        acc = 0.0
        for i, it in enumerate(chunk):
            acc += it["a"]
            nxt = row_left + gap * i + int(round(avail * acc / sum_a))
            plan.append({"x": cursor, "w": nxt - cursor, "top": row_top, "row": r, "item": it})
            cursor = nxt + gap

    # ---------- 4. 裁切比例 ----------
    for p in plan:
        it = p["item"]
        slot_a = p["w"] / H
        a_img = it["a"]
        hb, vb = ANCHORS[args.anchor]
        cl = cr = ct = cb = 0.0
        cut = 0.0
        if slot_a < a_img:            # 版位比原图窄 -> 左右裁
            cut = 1.0 - slot_a / a_img
            cl = cut * (1 - hb)
            cr = cut * hb
        elif slot_a > a_img:          # 版位比原图宽 -> 上下裁
            cut = 1.0 - a_img / slot_a
            ct = cut * (1 - vb)
            cb = cut * vb
        p.update(slot_a=slot_a, cl=cl, cr=cr, ct=ct, cb=cb, cut_ratio=cut,
                 axis=("左右" if (cl or cr) else ("上下" if (ct or cb) else "无")))

    # ---------- 5. 建 PPT ----------
    prs = Presentation()
    prs.slide_width = Emu(emu(args.page_width))
    prs.slide_height = Emu(emu(args.page_height))
    layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[-1]
    slide = prs.slides.add_slide(layout)
    for ph in list(slide.placeholders):
        ph._element.getparent().remove(ph._element)

    pics = []
    for i, p in enumerate(plan, 1):
        pic = slide.shapes.add_picture(str(p["item"]["src"]), p["x"], p["top"],
                                       width=p["w"], height=H)
        pic.crop_left, pic.crop_right = p["cl"], p["cr"]
        pic.crop_top, pic.crop_bottom = p["ct"], p["cb"]
        pic.name = f"{i:02d} {Path(p['item']['name']).stem}"
        pics.append(pic)

    x0 = min(p["x"] for p in plan)
    x1 = max(p["x"] + p["w"] for p in plan)
    total_w = x1 - x0
    total_h = rows * H + (rows - 1) * row_gap
    grouped = False
    if not args.no_group and len(pics) > 1:
        spTree = slide.shapes._spTree
        ids = [int(e.get("id")) for e in spTree.iter(qn("p:cNvPr")) if e.get("id")]
        grp = build_group([p._element for p in pics], x0, emu(args.top), total_w, total_h,
                          f"图片横幅（{len(pics)}张{f'×{rows}行' if rows > 1 else ''}）")
        grp.find(qn("p:nvGrpSpPr")).find(qn("p:cNvPr")).set("id", str(max(ids) + 1))
        first = pics[0]._element
        idx = list(spTree).index(first)
        spTree.insert(idx, grp)
        for pic in pics:
            grp.append(pic._element)
        grouped = True

    out = Path(args.out)
    if out.parent and not out.parent.exists():
        out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))

    # ---------- 5. 汇报 ----------
    summary = {
        "out": str(out.resolve()),
        "slide": f"{args.page_width}x{args.page_height}in",
        "count": n,
        "rows": rows,
        "per_row": per,
        "height_in": args.height,
        "row_gap_in": args.row_gap if rows > 1 else 0,
        "top_in": args.top,
        "total_width_in": round(total_w / EMU_IN, 3),
        "total_height_in": round(total_h / EMU_IN, 3),
        "bottom_in": round((emu(args.top) + total_h) / EMU_IN, 3),
        "page_width_in": args.page_width,
        "overflow_each_side_in": round((total_w / EMU_IN - args.page_width) / 2, 3),
        "grouped": grouped,
        "fit_scale": [round(s, 3) for s in scales],
        "items": [
            {
                "row": p["row"] + 1,
                "file": p["item"]["name"],
                "px": f"{p['item']['w']}x{p['item']['h']}",
                "width_in": round(p["w"] / EMU_IN, 3),
                "crop_axis": p["axis"],
                "crop_ratio": round(p["cut_ratio"], 3),
                "dpi_at_height": round(p["item"]["h"] * (1 - p["ct"] - p["cb"]) / args.height),
            }
            for p in plan
        ],
    }

    if args.json:
        print(json.dumps(summary, ensure_ascii=False, indent=2))
    else:
        print(f"已生成：{out.resolve()}")
        print(f"页面 {args.page_width}x{args.page_height}in ｜ {n} 张图 / {rows} 行"
              f"（{' + '.join(str(c) for c in per)}）｜ 每行高 {args.height}in"
              f"{f' / 行间 {args.row_gap}in' if rows > 1 else ''}")
        diff = total_w / EMU_IN - args.page_width
        if diff > 0.005:
            edge = "左右各超出 %.3fin" % (diff / 2)
        elif diff < -0.005:
            edge = "两侧各留白 %.3fin" % (-diff / 2)
        else:
            edge = "通栏对齐页宽"
        print(f"整块 {summary['total_width_in']}x{summary['total_height_in']}in ｜ "
              f"top {args.top}in → bottom {summary['bottom_in']}in ｜ "
              f"{edge} ｜ {'已组合' if grouped else '未组合'}")
        print("-" * 78)
        print(f"{'行':<3}{'#':<4}{'文件':<26}{'原图px':<13}{'版宽in':<8}{'裁切':<14}{'有效DPI'}")
        for i, it in enumerate(summary["items"], 1):
            crop = "无" if it["crop_ratio"] == 0 else f"{it['crop_axis']}裁 {pct(it['crop_ratio'])}"
            print(f"{it['row']:<3}{i:<4}{it['file'][:24]:<26}{it['px']:<13}{it['width_in']:<8}{crop:<14}{it['dpi_at_height']}")
        print("-" * 78)
        mx = max(scales)
        if args.fit == "page" and abs(mx - 1) > 0.35:
            print(f"提示：为对齐页宽，最大横向缩放系数 {mx:.2f}，个别图片被裁掉较多；"
                  f"想少裁一点可以改 --height / --rows 或 --fit natural。")
        low = [i for i in summary["items"] if i["dpi_at_height"] < 150]
        if low:
            print(f"提示：{len(low)} 张图在 {args.height}in 高度下有效分辨率 < 150 DPI，放大后可能发虚。")
        print("图片已组合成一个整体：在 PPT 里可整组拖动/缩放；右键取消组合后可单张微调。")


if __name__ == "__main__":
    main()
