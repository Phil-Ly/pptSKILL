#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
砖块错位图片墙 —— 把一组**横向**图片排成砖墙式错开排列的矩形，放进一张空白 16:9 页。

特点：
  * 图片永远是横向（宽 > 高），不会被转成竖图；
  * 排列方向可选：横向（一排排横向铺开、逐排上下错开）或纵向（一列列竖着往下铺、逐列左右错开）；
  * 每块"砖"统一尺寸，靠 srcRect 做 cover 裁切，所以整块矩形边缘齐平、砖缝均匀；
  * 每张图都是独立的图片对象并组合成一个整体：PPT 里可整组拖动/缩放，取消组合可单张微调。

示例：
  python3 make_brick_ppt.py --dir photos -o 砖墙页.pptx
  python3 make_brick_ppt.py --dir photos --direction vertical -o 砖墙竖排.pptx
  python3 make_brick_ppt.py --dir photos --lanes 3 --ratio 1.8 --gap 0.12 -o out.pptx

所有坐标单位默认英寸（in），页宽 13.333in / 页高 7.5in（16:9）。
版面比例可用 --aspect 直接指定（1:1 / 9:16 / 4:3 …），按等面积换算宽高，默认面积恒为 100 平方英寸。
"""

import argparse
import json
import math
import re
import tempfile
from pathlib import Path
from xml.sax.saxutils import escape

from PIL import Image, ImageOps
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Emu

EMU_IN = 914400
PAGE_W_IN = 13.3333
PAGE_H_IN = 7.5
IMG_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff", ".webp"}

ANCHORS = {
    # name: (horizontal_keep_bias, vertical_keep_bias)  0=保留左/上，1=保留右/下
    "center": (0.5, 0.5),
    "left": (0.0, 0.5),
    "right": (1.0, 0.5),
    "top": (0.5, 0.0),
    "bottom": (0.5, 1.0),
}

DIRECTIONS = {
    "horizontal": False, "h": False, "row": False, "rows": False, "横向": False,
    "vertical": True, "v": True, "col": True, "cols": True, "columns": True, "纵向": True, "竖排": True,
}

EDGES = ("flush", "notch", "bleed")


def emu(inches: float) -> int:
    return int(round(inches * EMU_IN))


def pct(x: float) -> str:
    return f"{x * 100:.1f}%"


def size_from_aspect(spec: str, base_w: float = PAGE_W_IN, base_h: float = PAGE_H_IN):
    """把 '1:1' / '9:16' / '4:3' 换算成页宽页高（英寸）。

    按**等面积**换算：默认 13.333×7.5 = 100 平方英寸，所以 1:1 → 10×10in、9:16 → 7.5×13.333in。
    这样换比例时砖块实际大小不变，只是版心形状变了，不会出现"改比例后图全变模糊/变巨大"。
    """
    txt = str(spec).strip().replace("：", ":").replace("/", ":").replace("x", ":").replace("X", ":")
    if ":" not in txt:
        raise SystemExit(f"--aspect 写法不对：{spec}（用 1:1 / 9:16 / 4:3 这样）")
    a, b = txt.split(":", 1)
    try:
        a, b = float(a), float(b)
    except ValueError:
        raise SystemExit(f"--aspect 写法不对：{spec}（用 1:1 / 9:16 / 4:3 这样）")
    if a <= 0 or b <= 0:
        raise SystemExit(f"--aspect 的两个数都必须大于 0：{spec}")

    area = float(base_w) * float(base_h)
    w = math.sqrt(area * a / b)
    h = math.sqrt(area * b / a)
    if max(w, h) > 56:
        raise SystemExit(f"--aspect {spec} 换算出的页面 {w:.2f}x{h:.2f}in 超过 PowerPoint 上限 56in")
    return round(w, 4), round(h, 4)


def natural_key(path: Path):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", path.name)]


def parse_margin(s: str):
    """支持 '0.5' / '0.5,0.4'（上下,左右）/ '0.6,0.5,0.6,0.5'（上右下左）。"""
    parts = [float(x) for x in str(s).replace(" ", "").split(",") if x != ""]
    if len(parts) == 1:
        return parts[0], parts[0], parts[0], parts[0]
    if len(parts) == 2:
        return parts[0], parts[1], parts[0], parts[1]
    if len(parts) == 4:
        return parts[0], parts[1], parts[2], parts[3]
    raise SystemExit("--margin 只接受 1 / 2 / 4 个数，例如 0.5 或 0.6,0.4 或 0.6,0.5,0.6,0.5")


def collect_images(paths, directory):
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

    seen, uniq = set(), []
    for f in files:
        k = str(f.resolve())
        if k not in seen:
            seen.add(k)
            uniq.append(f)
    return uniq


POWERPOINT_SAFE = {"JPEG", "PNG", "BMP", "GIF", "TIFF"}


def normalize(src: Path, tmpdir: Path):
    """统一成 PowerPoint 能直接吃的位图，返回 (可插入路径, 显示宽, 显示高)。

    处理两件事：
      1. 手机照片的 EXIF 旋转（否则插入后是躺倒的）；
      2. 扩展名骗人的图（.jpg 实为 webp/png）或 webp 等 PowerPoint 不认的格式，转一份临时 jpg。
    """
    with Image.open(src) as im:
        fmt = (im.format or "").upper()
        try:
            orient = im.getexif().get(274, 1) or 1
        except Exception:
            orient = 1

        need_exif = orient not in (1, 0)
        need_transcode = fmt not in POWERPOINT_SAFE
        if not need_exif and not need_transcode:
            return src, im.size[0], im.size[1]

        fixed = ImageOps.exif_transpose(im) if need_exif else im
        out = tmpdir / (src.stem + "_norm.jpg")
        if fixed.mode in ("RGBA", "LA", "P"):
            fixed = fixed.convert("RGBA")
            bg = Image.new("RGB", fixed.size, (255, 255, 255))
            bg.paste(fixed, mask=fixed.split()[-1])
            fixed = bg
        else:
            fixed = fixed.convert("RGB")
        fixed.save(out, "JPEG", quality=95)
        return out, fixed.size[0], fixed.size[1]


def build_group(x, y, cx, cy, name: str):
    """生成一个恒等变换的 grpSp（子坐标 = 页面坐标）。"""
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


def plan_lanes(across_extent: int, along_extent: int, k: int, ratio: float,
               gap: int, offset: float, edge: str, vertical: bool):
    """算每条砖道里的砖位（沿道方向的起点与长度）。

    关键点：每条道里的砖数 m 固定，砖长由 m 反解 —— base = (B - (m-1)*g) / m，
    这样 m 块砖加 m-1 条缝正好铺满整条道。错位道把这些砖整体向右挪 offset，
    两端由首末两块砖吸收差额（首块变窄、末块变宽），于是**砖数不变、边界仍旧齐平**，
    不会因为"补半砖"凭空多出砖位、逼着复用图片。
    """
    k = max(1, min(k, 40))
    avail_across = across_extent - (k - 1) * gap
    if avail_across <= 0:
        raise SystemExit(f"间隙太大：{k} 条砖道 × {gap / EMU_IN:.3f}in 已超过可用空间")

    base_across = avail_across // k
    rem_across = avail_across - base_across * k

    lanes, cursor = [], 0
    for i in range(k):
        size = base_across + (1 if i < rem_across else 0)
        lanes.append({"i": i, "across": cursor, "size": size})
        cursor += size + gap

    for lane in lanes:
        size = lane["size"]
        along_nominal = size / ratio if vertical else size * ratio
        m = max(1, int(round((along_extent + gap) / (along_nominal + gap))))
        base = (along_extent - (m - 1) * gap) // m
        if base <= 0:
            base = max(1, int(round(along_nominal)))
            m = max(1, (along_extent + gap) // (base + gap))
        rem = along_extent - (m - 1) * gap - base * m   # 0 ~ m-1 EMU 的零头，塞进末块

        odd = lane["i"] % 2 == 1
        o = int(round((base + gap) * offset)) if odd else 0

        lens, shift = [], 0
        if m == 1:
            lens = [along_extent]
        elif odd and edge == "notch":
            lens = [base] * (m - 1)
            shift = o
        elif odd and edge == "bleed":
            lens = [base] * (m + 1)
            shift = -o
        elif odd:
            lens = [base - o] + [base] * (m - 2) + [base + o]
            if lens[0] <= base * 0.15:
                lens = [base] * m
        else:
            lens = [base] * m
        lens[-1] += rem

        if edge == "bleed" and odd and m >= 2:
            span = sum(lens) + (len(lens) - 1) * gap
            pos = (along_extent - span) // 2
        else:
            pos = shift

        slots = []
        for ln in lens:
            slots.append((pos, ln))
            pos += ln + gap
        lane["slots"] = slots

    return lanes


def count_slots(across_extent, along_extent, k, ratio, gap, offset, edge, vertical):
    """按真实砖位算总数（错位道的端头补齐会改变每道的砖数，不能简单 k×m）。"""
    return sum(len(l["slots"]) for l in
               plan_lanes(across_extent, along_extent, k, ratio, gap, offset, edge, vertical))


def fit_block_to_count(n, across_extent, along_extent, gap, ratio, limit=14):
    """图片数凑不成"铺满整页"的整数砖位时，反过来按 n 掏出一个刚好装下的矩形。

    只在 n 能被 (砖道数 × 每道砖数) 整除的排法里找，取覆盖面积最大的一种：
    砖块按 ratio 放大到能放进区域的最大尺寸，整块居中。返回 (k, 块宽, 块高) 或 None。
    """
    best = None
    for k in range(1, min(n, limit) + 1):
        if n % k:
            continue
        m = n // k
        across_max = (across_extent - (k - 1) * gap) // k
        base_max_by_along = (along_extent - (m - 1) * gap) // m
        if across_max <= 0 or base_max_by_along <= 0:
            continue
        base = min(int(round(across_max * ratio)), base_max_by_along)
        if base <= 0:
            continue
        across = int(round(base / ratio))
        block_a = k * across + (k - 1) * gap          # across 方向的块长
        block_b = m * base + (m - 1) * gap            # along 方向的块长
        if block_a > across_extent or block_b > along_extent:
            continue
        if min(block_a, block_b) < emu(1.5):           # 太窄的"细带"不如铺满整页
            continue
        coverage = block_a * block_b
        cand = (-coverage, abs(k - math.sqrt(n)))
        if best is None or cand < best[0]:
            best = (cand, k, block_a, block_b)
    return None if best is None else best[1:]


def choose_layout(n, across_extent, along_extent, gap, offset, edge, vertical,
                  lanes=0, brick=0.0, ratio=None):
    """挑砖道数；砖位数凑不齐图片数时，在 1.15~2.2 之间微调砖块比例来找"刚好铺满"的组合。

    返回 (砖道数, 实际使用的砖块长宽比)。
    """
    base = 1.5 if ratio is None else float(ratio)

    if lanes and lanes > 0:
        return max(1, min(int(lanes), 40)), base
    if brick and brick > 0:
        across_size = emu(brick) if vertical else emu(brick / base)
        k = max(1, int(round((across_extent + gap) / (across_size + gap))))
        return min(k, 40), base

    limit = min(max(n, 1), 14)
    best_k, best_score = 1, None
    for kk in range(1, limit + 1):
        if across_extent - (kk - 1) * gap <= 0:
            break
        s = count_slots(across_extent, along_extent, kk, base, gap, offset, edge, vertical)
        sc = (abs(s - n), 0 if s >= n else 1, kk)   # 差一样多时宁可多一块，也别丢图
        if best_score is None or sc < best_score:
            best_k, best_score = kk, sc

    if ratio is not None or best_score[0] == 0:
        return best_k, base

    # 比例微调：优先保住接近默认 1.5 的砖形，其次砖道数别跑太远
    found = None
    for kk in range(max(1, best_k - 2), min(limit, best_k + 2) + 1):
        for i in range(0, 106):          # 1.15 ~ 2.20，步长 0.01
            r = round(1.15 + i * 0.01, 2)
            s = count_slots(across_extent, along_extent, kk, r, gap, offset, edge, vertical)
            if s != n:
                continue
            cand = (round(abs(r - 1.5), 4), abs(kk - best_k), r, kk)
            if found is None or cand < found:
                found = cand
    if found:
        return found[3], found[2]
    return best_k, base


def main(argv=None):
    ap = argparse.ArgumentParser(
        description="把一组横向图片排成砖块错位的矩形，放进一张空白页的新 PPT。",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    ap.add_argument("images", nargs="*", help="图片路径（按此顺序铺砖）")
    ap.add_argument("--dir", "-d", help="从目录取图（文件名自然排序）")
    ap.add_argument("--out", "-o", default="砖块图片墙.pptx", help="输出 pptx")
    ap.add_argument("--direction", "-D", default="horizontal", help="排列方向：horizontal/横向 或 vertical/纵向")
    ap.add_argument("--ratio", "-R", type=float, default=None,
                    help="砖块长宽比（宽/高），默认 1.5（3:2）；砖位数凑不齐时会自动微调并告知")
    ap.add_argument("--vertical", "-V", action="store_true", help="等价于 --direction vertical（图片仍保持横向）")
    ap.add_argument("--gap", "-g", type=float, default=0.08, help="砖缝（英寸），0 = 无缝")
    ap.add_argument("--offset", type=float, default=0.5, help="错位量，占一块砖的比例（0.5 = 半砖错缝）")
    ap.add_argument("--lanes", "-n", type=int, default=0, help="砖道数（横向=行数 / 纵向=列数），0 = 自动")
    ap.add_argument("--brick", "-b", type=float, default=0.0, help="砖块长边尺寸（英寸），用于反推砖道数；0 = 不用")
    ap.add_argument("--margin", "-m", default="0.5", help="页边距，1/2/4 个数：0.5 或 0.6,0.4 或 上,右,下,左")
    ap.add_argument("--edge", default="flush", choices=EDGES,
                    help="错位道两端怎么处理：flush=首末块吸收差额(默认，砖数不变且边界齐平) / notch=留缺口 / bleed=出血")
    ap.add_argument("--anchor", "-a", default="center", choices=sorted(ANCHORS), help="裁切保留部位")
    ap.add_argument("--aspect", "-A", default=None,
                    help="版面比例，如 16:9 / 1:1 / 9:16 / 4:3；按等面积换算页宽页高（100 平方英寸），默认 16:9")
    ap.add_argument("--page-width", type=float, default=PAGE_W_IN, help="页面宽（英寸），仅在没给 --aspect 时生效")
    ap.add_argument("--page-height", type=float, default=PAGE_H_IN, help="页面高（英寸），仅在没给 --aspect 时生效")
    ap.add_argument("--bg", default="FFFFFF", help="页面底色，默认纯白")
    ap.add_argument("--no-group", action="store_true", help="不组合成一组")
    ap.add_argument("--json", action="store_true", help="只输出 JSON 摘要")
    args = ap.parse_args(argv)

    vertical = DIRECTIONS.get(str(args.direction).strip().lower(), None)
    if vertical is None:
        raise SystemExit(f"不认识的方向：{args.direction}（用 horizontal 或 vertical）")
    if args.vertical:
        vertical = True
    if args.ratio is not None and args.ratio <= 1.0:
        raise SystemExit("--ratio 必须 > 1：本 skill 保证图片始终横向，砖块宽必须大于高")
    if args.offset < 0 or args.offset >= 1:
        raise SystemExit("--offset 取值 0 ~ 0.99（0.5 为标准错缝）")

    files = collect_images(args.images, args.dir)
    tmpdir = Path(tempfile.mkdtemp(prefix="brick_imgs_"))

    items = []
    for f in files:
        path, w, h = normalize(f, tmpdir)
        if w <= 0 or h <= 0:
            raise SystemExit(f"无法读取图片尺寸：{f}")
        items.append({"src": path, "name": f.name, "w": w, "h": h, "a": w / h})

    mt, mr, mb, ml = parse_margin(args.margin)
    page_w_in, page_h_in = args.page_width, args.page_height
    if args.aspect:
        page_w_in, page_h_in = size_from_aspect(args.aspect)
    page_w, page_h = emu(page_w_in), emu(page_h_in)
    block_x, block_y = emu(ml), emu(mt)
    block_w = page_w - emu(ml) - emu(mr)
    block_h = page_h - emu(mt) - emu(mb)
    if block_w <= 0 or block_h <= 0:
        raise SystemExit("页边距把可用区域算成负数了，检查 --margin")

    across_extent = block_w if vertical else block_h
    along_extent = block_h if vertical else block_w
    gap = emu(args.gap)

    n_img = len(items)
    k, ratio = choose_layout(n_img, across_extent, along_extent, gap, args.offset,
                             args.edge, vertical, args.lanes, args.brick, args.ratio)
    ratio_auto = (args.ratio is None) and abs(ratio - 1.5) > 1e-9

    # 砖位数还是对不上图片数：改成"按张数掏一个矩形，整块居中"，比硬塞少用/复用图片更接近预期
    floated = False
    if not (args.lanes or args.brick) and args.ratio is None:
        if count_slots(across_extent, along_extent, k, ratio, gap,
                       args.offset, args.edge, vertical) != n_img:
            fit = fit_block_to_count(n_img, across_extent, along_extent, gap, ratio)
            if fit:
                fk, f_across, f_along = fit
                if count_slots(f_across, f_along, fk, ratio, gap,
                               args.offset, args.edge, vertical) == n_img:
                    k, floated = fk, True
                    if not vertical:
                        block_x += (block_w - f_along) // 2
                        block_y += (block_h - f_across) // 2
                        across_extent, along_extent = f_across, f_along
                    else:
                        block_x += (block_w - f_across) // 2
                        block_y += (block_h - f_along) // 2
                        across_extent, along_extent = f_across, f_along

    lanes = plan_lanes(across_extent, along_extent, k, ratio, gap,
                       args.offset, args.edge, vertical)

    slots = [(ln, s) for ln in lanes for s in ln["slots"]]
    n_slots = len(slots)
    if n_slots == 0:
        raise SystemExit("没有排出任何砖位，检查 --lanes / --ratio")

    # ---------- 铺砖：够就裁、不够就循环 ----------
    tiles, dup_used, dropped = [], [], []
    for idx, (lane, (along_start, along_len)) in enumerate(slots):
        it = items[idx] if idx < len(items) else items[idx % len(items)]
        if idx >= len(items):
            dup_used.append(it["name"])
        across_start = lane["across"]
        size = lane["size"]
        if not vertical:
            x, y, w, h = along_start, across_start, along_len, size
        else:
            x, y, w, h = across_start, along_start, size, along_len
        tiles.append({"x": block_x + x, "y": block_y + y, "w": w, "h": h,
                      "lane": lane["i"], "item": it})
    if n_slots < len(items):
        dropped = [it["name"] for it in items[n_slots:]]

    # ---------- 裁切 ----------
    hb, vb = ANCHORS[args.anchor]
    for t in tiles:
        slot_a = t["w"] / t["h"]
        img_a = t["item"]["a"]
        cl = cr = ct = cb = 0.0
        cut = 0.0
        if slot_a < img_a:
            cut = 1.0 - slot_a / img_a
            cl, cr = cut * (1 - hb), cut * hb
            axis = "左右"
        elif slot_a > img_a:
            cut = 1.0 - img_a / slot_a
            ct, cb = cut * (1 - vb), cut * vb
            axis = "上下"
        else:
            axis = "无"
        w_px = t["item"]["w"] * (1 - cl - cr)
        h_px = t["item"]["h"] * (1 - ct - cb)
        t.update(cl=cl, cr=cr, ct=ct, cb=cb, cut=cut, axis=axis,
                 dpi=int(min(w_px / (t["w"] / EMU_IN), h_px / (t["h"] / EMU_IN))))

    # ---------- 建 PPT ----------
    prs = Presentation()
    prs.slide_width = Emu(page_w)
    prs.slide_height = Emu(page_h)
    layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[-1]
    slide = prs.slides.add_slide(layout)
    for ph in list(slide.placeholders):
        ph._element.getparent().remove(ph._element)

    try:
        bg = slide.background.fill
        bg.solid()
        bg.fore_color.rgb = RGBColor.from_string(args.bg.upper())
    except Exception:
        pass

    pics = []
    for i, t in enumerate(tiles, 1):
        pic = slide.shapes.add_picture(str(t["item"]["src"]), t["x"], t["y"],
                                       width=t["w"], height=t["h"])
        pic.crop_left, pic.crop_right = t["cl"], t["cr"]
        pic.crop_top, pic.crop_bottom = t["ct"], t["cb"]
        pic.name = f"{i:02d} {Path(t['item']['name']).stem}"
        pics.append(pic)

    x0 = min(t["x"] for t in tiles)
    y0 = min(t["y"] for t in tiles)
    x1 = max(t["x"] + t["w"] for t in tiles)
    y1 = max(t["y"] + t["h"] for t in tiles)
    grouped = False
    if not args.no_group and len(pics) > 1:
        spTree = slide.shapes._spTree
        ids = [int(e.get("id")) for e in spTree.iter(qn("p:cNvPr")) if e.get("id")]
        rows = k
        name = f"砖块图片墙（{len(pics)}块·{rows}{'列' if vertical else '行'}{'·纵向' if vertical else '·横向'}）"
        grp = build_group(x0, y0, x1 - x0, y1 - y0, name)
        grp.find(qn("p:nvGrpSpPr")).find(qn("p:cNvPr")).set("id", str(max(ids) + 1))
        idx = list(spTree).index(pics[0]._element)
        spTree.insert(idx, grp)
        for pic in pics:
            grp.append(pic._element)
        grouped = True

    out = Path(args.out)
    if out.parent and not out.parent.exists():
        out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))

    # ---------- 汇报 ----------
    per_lane = {}
    for t in tiles:
        per_lane[t["lane"]] = per_lane.get(t["lane"], 0) + 1
    summary = {
        "out": str(out.resolve()),
        "direction": "vertical" if vertical else "horizontal",
        "page": f"{page_w_in}x{page_h_in}in",
        "aspect": args.aspect or f"{page_w_in / page_h_in:.4f}",
        "count_images": len(items),
        "count_tiles": len(tiles),
        "lanes": k,
        "tiles_per_lane": [per_lane.get(i, 0) for i in range(k)],
        "brick_ratio": round(ratio, 3),
        "ratio_auto": ratio_auto,
        "gap_in": args.gap,
        "offset": args.offset,
        "edge": args.edge,
        "block_in": [round((x1 - x0) / EMU_IN, 3), round((y1 - y0) / EMU_IN, 3)],
        "block_xy_in": [round(x0 / EMU_IN, 3), round(y0 / EMU_IN, 3)],
        "block_fitted_to_count": floated,
        "grouped": grouped,
        "repeated": dup_used,
        "unused": dropped,
        "tiles": [
            {
                "lane": t["lane"] + 1,
                "file": t["item"]["name"],
                "px": f"{t['item']['w']}x{t['item']['h']}",
                "slot_in": f"{t['w'] / EMU_IN:.2f}x{t['h'] / EMU_IN:.2f}",
                "crop": f"{t['axis']}{pct(t['cut'])}" if t["cut"] > 0.001 else "无",
                "dpi": t["dpi"],
            }
            for t in tiles
        ],
    }

    if args.json:
        print(json.dumps(summary, ensure_ascii=False, indent=2))
        return

    print(f"已生成：{out.resolve()}")
    print(f"页面 {page_w_in}x{page_h_in}in（{args.aspect or f'{page_w_in / page_h_in:.2f}:1'}）"
          f" ｜ 方向 {'纵向' if vertical else '横向'} ｜ "
          f"{len(items)} 张图 → {len(tiles)} 块砖 ｜ {k} 条砖道"
          f"（{' + '.join(str(c) for c in summary['tiles_per_lane'])}）")
    print(f"砖块长宽比 {ratio}{'（自动微调）' if ratio_auto else ''} ｜ 砖缝 {args.gap}in ｜ "
          f"错位 {args.offset:.0%} ｜ 边缘 {args.edge} ｜ "
          f"整块 {summary['block_in'][0]}x{summary['block_in'][1]}in @ "
          f"({summary['block_xy_in'][0]}, {summary['block_xy_in'][1]}) ｜ "
          f"{'已组合' if grouped else '未组合'}")

    if floated:
        print(f"  · 张数刚好凑不出铺满整页的整数砖位，已按 {len(tiles)} 块砖掏出一块 "
              f"{summary['block_in'][0]}x{summary['block_in'][1]}in 的矩形并居中；"
              f"想铺满整页可加 --lanes 指定砖道数（会复用/少用少量图片）。")
    if ratio_auto:
        print(f"  · 为凑齐 {len(tiles)} 块砖，砖块比例从 1.5 微调到 {ratio}。")
    if summary["repeated"]:
        print(f"  ⚠ 砖位比图片多 {len(summary['repeated'])} 个，已从头循环复用："
              f"{', '.join(summary['repeated'][:4])}{' ...' if len(summary['repeated']) > 4 else ''}")
    if summary["unused"]:
        print(f"  ⚠ 砖位比图片少 {len(summary['unused'])} 个，以下图片没用上（务必告知用户）："
              f"{', '.join(summary['unused'][:5])}{' ...' if len(summary['unused']) > 5 else ''}")

    print("-" * 80)
    print(f"{'道':<4}{'#':<4}{'文件':<26}{'原图px':<13}{'砖位in':<14}{'裁切':<14}{'DPI'}")
    for i, t in enumerate(summary["tiles"], 1):
        print(f"{t['lane']:<4}{i:<4}{t['file'][:24]:<26}{t['px']:<13}{t['slot_in']:<14}{t['crop']:<14}{t['dpi']}")
    print("-" * 80)

    heavy = [t for t in summary["tiles"] if t["crop"].startswith(("左右", "上下")) and
             float(t["crop"][2:-1]) > 55]
    if heavy:
        print(f"提示：{len(heavy)} 块砖被裁掉 55% 以上 —— 想少裁就调小 --lanes（砖更大）或改 --ratio。")
    low = [t for t in summary["tiles"] if t["dpi"] < 150]
    if low:
        print(f"提示：{len(low)} 块砖有效分辨率 < 150 DPI，放大后可能发虚。")
    print("图片已组合：PPT 里可整组拖动/缩放；右键取消组合后可单块微调。")


if __name__ == "__main__":
    main()
