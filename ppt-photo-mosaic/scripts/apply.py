#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把 layout.py 生成的 plan.json 写回 PPTX 指定页。

用法:
    python3 apply.py deck.pptx --slide 12 --plan plan.json --out deck_out.pptx

常用参数:
    --replace-all          先删掉该页所有图片再排（默认只删 plan 里出现的 rId）
    --border D8E0EA        图片外框颜色，传 none 关闭
    --shadow 26000         外阴影透明度（0 关闭，26000 为淡阴影）
    --before "文本框 31"   图片插入到该形状之前（保证该形状压在图片上）
    --media-dir DIR        图片来自本地文件夹时，自动加入 ppt/media 与 rels
"""
import argparse
import json
import os
import re
import shutil
import zipfile
from xml.sax.saxutils import escape

EMU = 12700.0


def pic_xml(sid, name, rid, x, y, w, h, rot, border, shadow):
    ln = ""
    if border and border.lower() != "none":
        ln = ('<a:ln w="9525"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln>' % border)
    eff = ""
    if shadow and float(shadow) > 0:
        eff = ('<a:effectLst><a:outerShdw blurRad="190500" dist="50800" dir="5400000" '
               'algn="ctr" rotWithShape="0"><a:srgbClr val="1B2A4A">'
               '<a:alpha val="%d"/></a:srgbClr></a:outerShdw></a:effectLst>' % int(shadow))
    return (
        '<p:pic><p:nvPicPr><p:cNvPr id="%d" name="%s"/>'
        '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
        '<p:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        '<p:spPr><a:xfrm rot="%d"><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>%s%s</p:spPr></p:pic>'
        % (sid, escape(name), rid, int(rot * 60000), int(x * EMU), int(y * EMU),
           int(w * EMU), int(h * EMU), ln, eff)
    )


def cut_block(xml, start_tag, end_tag, start):
    """从 start 处删掉一个完整的 start_tag...end_tag 块。"""
    i = xml.find(end_tag, start)
    if i < 0:
        return xml
    return xml[:start] + xml[i + len(end_tag):]


def remove_pics(xml, rids):
    """按 <p:pic> 块逐个匹配删除（图片不会嵌套，先切块再判断 rid，避免跨块误删）。"""
    rids = set(rids)
    out, pos, removed = [], 0, 0
    while True:
        i = xml.find("<p:pic>", pos)
        if i < 0:
            out.append(xml[pos:])
            break
        j = xml.find("</p:pic>", i)
        if j < 0:
            out.append(xml[pos:])
            break
        block = xml[i:j + len("</p:pic>")]
        m = re.search(r'r:embed="([^"]+)"', block)
        if m and m.group(1) in rids:
            out.append(xml[pos:i])
            removed += 1
        else:
            out.append(xml[pos:j + len("</p:pic>")])
        pos = j + len("</p:pic>")
    return "".join(out), removed


def prune_empty_groups(xml):
    changed = True
    guard = 0
    while changed and guard < 50:
        changed = False
        guard += 1
        for m in re.finditer(r"<p:grpSp>", xml):
            start = m.start()
            depth, i = 0, start
            end = -1
            while i < len(xml):
                if xml.startswith("</p:grpSp>", i):
                    depth -= 1
                    i += len("</p:grpSp>")
                    if depth == 0:
                        end = i
                        break
                    continue
                if xml.startswith("<p:grpSp>", i) or xml.startswith("<p:grpSp ", i):
                    depth += 1
                    i = xml.find(">", i) + 1
                    continue
                i += 1
            if end < 0:
                break
            block = xml[start:end]
            inner = block[len("<p:grpSp>"):]
            if not re.search(r"<p:pic|<p:sp[ >]|<p:cxnSp|<p:graphicFrame", inner):
                xml = xml[:start] + xml[end:]
                changed = True
                break
    return xml


def add_media(data, files, next_media_idx):
    """把本地图片加进 ppt/media，返回 {file: (media_path, ext)}"""
    out = {}
    for f in files:
        ext = os.path.splitext(f)[1].lower().lstrip(".")
        while True:
            name = "ppt/media/image%d.%s" % (next_media_idx, ext)
            next_media_idx += 1
            if name not in data:
                break
        data[name] = open(f, "rb").read()
        out[f] = name
    return out


def ensure_content_types(ct_xml, exts):
    for ext in exts:
        if not re.search(r'<Default[^>]*Extension="%s"' % re.escape(ext), ct_xml, re.I):
            ct_xml = ct_xml.replace("</Types>",
                                    '<Default Extension="%s" ContentType="image/%s"/></Types>'
                                    % (ext, "jpeg" if ext in ("jpg", "jpeg") else ext))
    return ct_xml


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--slide", type=int, required=True)
    ap.add_argument("--plan", required=True)
    ap.add_argument("--out")
    ap.add_argument("--replace-all", action="store_true")
    ap.add_argument("--border", default="D8E0EA")
    ap.add_argument("--shadow", default="26000")
    ap.add_argument("--before", help="插到这个形状名之前")
    ap.add_argument("--media-dir", help="plan 里用 file 字段引用本地图片时的根目录")
    a = ap.parse_args()

    out = a.out or a.pptx
    plan = json.load(open(a.plan, encoding="utf-8"))

    zin = zipfile.ZipFile(a.pptx)
    data = {n: zin.read(n) for n in zin.namelist()}
    zin.close()

    sxml_path = "ppt/slides/slide%d.xml" % a.slide
    rels_path = "ppt/slides/_rels/slide%d.xml.rels" % a.slide
    xml = data[sxml_path].decode("utf-8")
    rels = data[rels_path].decode("utf-8")

    # 本地图片：加入 media + rels
    local_files = []
    for it in plan:
        if it.get("file"):
            p = it["file"]
            if a.media_dir and not os.path.isabs(p):
                p = os.path.join(a.media_dir, p)
            it["file_abs"] = p
            local_files.append(p)

    if local_files:
        idx = 1
        for n in data:
            m = re.match(r"ppt/media/image(\d+)\.", n)
            if m:
                idx = max(idx, int(m.group(1)) + 1)
        media = add_media(data, local_files, idx)
        exts = set()
        used = [int(x) for x in re.findall(r'Id="rId(\d+)"', rels)]
        next_rid = (max(used) + 1) if used else 1
        for f, mp in media.items():
            rid = "rId%d" % next_rid
            next_rid += 1
            tgt = "../" + mp[len("ppt/"):]
            rels = rels.replace("</Relationships>",
                                '<Relationship Id="%s" Type="http://schemas.openxmlformats.org/'
                                'officeDocument/2006/relationships/image" Target="%s"/></Relationships>'
                                % (rid, tgt))
            for it in plan:
                if it.get("file_abs") == f:
                    it["rid"] = rid
            exts.add(os.path.splitext(f)[1].lower().lstrip("."))
        data["[Content_Types].xml"] = ensure_content_types(
            data["[Content_Types].xml"].decode("utf-8"), sorted(exts)).encode("utf-8")

    rids = [it["rid"] for it in plan if it.get("rid")]
    if a.replace_all:
        present = set(re.findall(r'<p:pic>.*?r:embed="([^"]+)".*?</p:pic>', xml, re.S))
        rids = sorted(present)
    xml, n_removed = remove_pics(xml, rids)
    xml = prune_empty_groups(xml)

    max_id = 200
    for v in re.findall(r'<p:cNvPr id="(\d+)"', xml):
        max_id = max(max_id, int(v))

    pics = []
    for i, it in enumerate(sorted(plan, key=lambda d: d.get("z", 1))):
        pics.append(pic_xml(max_id + 1 + i, it.get("name") or it["rid"], it["rid"],
                            it["x"], it["y"], it["w"], it["h"], it.get("rot", 0),
                            a.border, a.shadow))

    if a.before:
        m = re.search(r'name="%s"' % re.escape(a.before), xml)
        if not m:
            raise SystemExit("找不到形状: " + a.before)
        ins = xml.rfind("<p:sp>", 0, m.start())
        if ins < 0:
            ins = xml.rfind("<p:sp ", 0, m.start())
        if ins < 0:
            raise SystemExit("形状不是 <p:sp>，无法定位插入点: " + a.before)
    else:
        ins = xml.rfind("</p:spTree>")
    xml = xml[:ins] + "".join(pics) + xml[ins:]

    data[sxml_path] = xml.encode("utf-8")
    data[rels_path] = rels.encode("utf-8")

    tmp = out + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n, b in data.items():
            z.writestr(n, b)
    shutil.move(tmp, out)

    xs = [p["x"] for p in plan]
    xe = [p["x"] + p["w"] for p in plan]
    ys = [p["y"] for p in plan]
    ye = [p["y"] + p["h"] for p in plan]
    print("删除旧图 %d 张，写入新图 %d 张 -> %s" % (n_removed, len(pics), out))
    print("  包围盒 x %.0f..%.0f  y %.0f..%.0f" % (min(xs), max(xe), min(ys), max(ye)))


if __name__ == "__main__":
    main()
