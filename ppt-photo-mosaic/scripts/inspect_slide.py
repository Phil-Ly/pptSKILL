#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""导出 PPTX 某一页里所有图片的 rId / 媒体文件 / 宽高比 / 当前绝对坐标。

用法:
    python3 inspect_slide.py deck.pptx --slide 12 [--json out.json]

输出为 JSON（stdout），字段:
    slide        页码（从 1 开始）
    slide_size   页面尺寸，单位 pt
    pictures     [{rid, name, media, aspect, x, y, w, h}]
    texts        [{name, x, y, w, h, text}]  含文字的形状，用于确定图片可占用区域
"""
import argparse
import json
import struct
import sys
import zipfile
from xml.etree import ElementTree as ET

P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
EMU = 12700.0


def img_size(blob):
    """返回 (宽, 高) 像素；仅支持 png / jpeg / gif / bmp / webp。"""
    if blob[:8] == b"\x89PNG\r\n\x1a\n":
        return struct.unpack(">II", blob[16:24])
    if blob[:6] in (b"GIF87a", b"GIF89a"):
        return struct.unpack("<HH", blob[6:10])
    if blob[:2] == b"BM":
        return struct.unpack("<ii", blob[18:26])
    if blob[:4] == b"RIFF" and blob[8:12] == b"WEBP":
        if blob[12:16] == b"VP8X":
            w = int.from_bytes(blob[24:27], "little") + 1
            h = int.from_bytes(blob[27:30], "little") + 1
            return w, h
        if blob[12:16] == b"VP8 ":
            w = int.from_bytes(blob[26:28], "little") & 0x3FFF
            h = int.from_bytes(blob[28:30], "little") & 0x3FFF
            return w, h
    if blob[:2] == b"\xff\xd8":
        i = 2
        while i < len(blob) - 9:
            if blob[i] != 0xFF:
                i += 1
                continue
            marker = blob[i + 1]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                h, w = struct.unpack(">HH", blob[i + 5:i + 9])
                return w, h
            seg = struct.unpack(">H", blob[i + 2:i + 4])[0]
            i += 2 + seg
    raise ValueError("无法识别的图片格式")


def xfrm_of(el, tag):
    """返回 (x, y, cx, cy)，单位 EMU；tag 为 'xfrm' 或 'grpSpPr/xfrm'。"""
    node = el.find(".//" + A + "xfrm")
    if node is None:
        return None
    off, ext = node.find(A + "off"), node.find(A + "ext")
    if off is None or ext is None:
        return None
    return (int(off.get("x")), int(off.get("y")), int(ext.get("cx")), int(ext.get("cy")))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--slide", type=int, required=True, help="页码，从 1 开始")
    ap.add_argument("--json", help="同时写入该文件")
    a = ap.parse_args()

    z = zipfile.ZipFile(a.pptx)
    pres = ET.fromstring(z.read("ppt/presentation.xml"))
    sld = pres.find(P + "sldSz")
    slide_w, slide_h = int(sld.get("cx")) / EMU, int(sld.get("cy")) / EMU

    sname = "ppt/slides/slide%d.xml" % a.slide
    rname = "ppt/slides/_rels/slide%d.xml.rels" % a.slide
    root = ET.fromstring(z.read(sname))
    rels = {}
    if rname in z.namelist():
        for rel in ET.fromstring(z.read(rname)):
            rels[rel.get("Id")] = rel.get("Target")

    def media_path(target):
        return "ppt/" + target[3:] if target.startswith("../") else target

    def abs_geom(el, parent_scale, parent_off, parent_choff):
        g = xfrm_of(el, "xfrm")
        if g is None:
            return None
        x, y, cx, cy = g
        sx = parent_scale[0] if parent_scale else 1.0
        sy = parent_scale[1] if parent_scale else 1.0
        ox = parent_off[0] if parent_off else 0
        oy = parent_off[1] if parent_off else 0
        chx = parent_choff[0] if parent_choff else 0
        chy = parent_choff[1] if parent_choff else 0
        return (ox + (x - chx) * sx, oy + (y - chy) * sy, cx * sx, cy * sy)

    pics, texts = [], []

    def walk(node, scale, off, choff):
        for ch in node:
            tag = ch.tag
            if tag == P + "grpSp":
                g = xfrm_of(ch, "grpSpPr")
                nv = ch.find(P + "nvGrpSpPr/" + P + "cNvPr")
                nm = nv.get("name") if nv is not None else ""
                if g:
                    gx, gy, gcx, gcy = g
                    # chOff / chExt 决定子元素坐标映射
                    xf = ch.find(P + "grpSpPr/" + A + "xfrm")
                    cho = xf.find(A + "chOff") if xf is not None else None
                    che = xf.find(A + "chExt") if xf is not None else None
                    cox = int(cho.get("x")) if cho is not None else 0
                    coy = int(cho.get("y")) if cho is not None else 0
                    ccx = int(che.get("cx")) if che is not None else gcx
                    ccy = int(che.get("cy")) if che is not None else gcy
                    nsx = (gcx / ccx) if ccx else 1.0
                    nsy = (gcy / ccy) if ccy else 1.0
                    ax = (off[0] if off else 0) + (gx - (choff[0] if choff else 0)) * (scale[0] if scale else 1.0)
                    ay = (off[1] if off else 0) + (gy - (choff[1] if choff else 0)) * (scale[1] if scale else 1.0)
                    walk(ch, (nsx * (scale[0] if scale else 1.0), nsy * (scale[1] if scale else 1.0)),
                         (ax, ay), (cox, coy))
                continue
            if tag == P + "pic":
                nv = ch.find(".//" + P + "cNvPr")
                name = nv.get("name") if nv is not None else ""
                blip = ch.find(".//" + A + "blip")
                rid = blip.get(R + "embed") if blip is not None else None
                geom = abs_geom(ch, scale, off, choff)
                entry = {"rid": rid, "name": name, "media": None, "aspect": None, "px": None}
                tgt = rels.get(rid)
                if tgt:
                    mp = media_path(tgt)
                    entry["media"] = mp
                    try:
                        w, h = img_size(z.read(mp))
                        entry["px"] = [w, h]
                        entry["aspect"] = round(w / h, 4)
                    except Exception:
                        pass
                if geom:
                    entry.update({
                        "x": round(geom[0] / EMU, 1), "y": round(geom[1] / EMU, 1),
                        "w": round(geom[2] / EMU, 1), "h": round(geom[3] / EMU, 1),
                    })
                pics.append(entry)
                continue
            if tag == P + "sp":
                nv = ch.find(".//" + P + "cNvPr")
                name = nv.get("name") if nv is not None else ""
                txt = "".join(t.text or "" for t in ch.iter(A + "t"))
                geom = abs_geom(ch, scale, off, choff)
                if geom:
                    texts.append({
                        "name": name, "text": txt[:80],
                        "x": round(geom[0] / EMU, 1), "y": round(geom[1] / EMU, 1),
                        "w": round(geom[2] / EMU, 1), "h": round(geom[3] / EMU, 1),
                    })
                continue

    spTree = root.find(".//" + P + "cSld/" + P + "spTree")
    walk(spTree, (1.0, 1.0), (0, 0), (0, 0))

    out = {"slide": a.slide, "file": a.pptx,
           "slide_size": [round(slide_w, 1), round(slide_h, 1)],
           "pictures": pics, "texts": texts}
    s = json.dumps(out, ensure_ascii=False, indent=1)
    if a.json:
        open(a.json, "w").write(s)
    print(s)


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print(json.dumps({"error": str(e)}, ensure_ascii=False))
        sys.exit(1)
