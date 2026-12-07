# -*- coding: utf-8 -*-
"""校验 xlsx 里是否还有「行高装不下文字」的单元格。

用法：
    python check_row_heights.py <文件.xlsx> [--sheet 表名]

对每个可见行的每个自动换行单元格，用真实字体算出需要几行，
再与行高对比，列出仍然放不下的。退出码 0 = 全部通过，1 = 有问题。
"""
import argparse
import sys
import zipfile
from pathlib import Path

from lxml import etree
from PIL import ImageFont

M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"m": M}

LINE_RATIO = 1.295
MDW = 9.11
COL_PAD_PX = 5
CELL_PAD_PX = 5
NO_LINE_START = "，。、；：？！）》】」』%…"

FONT_FILES = {
    "宋体": "C:/Windows/Fonts/simsun.ttc",
    "simsun": "C:/Windows/Fonts/simsun.ttc",
    "新宋体": "C:/Windows/Fonts/simsun.ttc",
    "微软雅黑": "C:/Windows/Fonts/msyh.ttc",
    "microsoft yahei": "C:/Windows/Fonts/msyh.ttc",
    "黑体": "C:/Windows/Fonts/simhei.ttf",
    "simhei": "C:/Windows/Fonts/simhei.ttf",
}
_c = {}


def font(name, size):
    k = (name, round(size, 2))
    if k not in _c:
        p = FONT_FILES.get((name or "").strip().lower(), FONT_FILES["宋体"])
        _c[k] = ImageFont.truetype(p, max(1, int(round(size * 96 / 72))), index=0)
    return _c[k]


def nlines(t, f, av):
    if av <= 1:
        return 1
    total = 0
    for para in t.split("\n"):
        if not para:
            total += 1
            continue
        line, n = "", 0
        for ch in para:
            if f.getlength(line + ch) <= av or not line:
                line += ch
            elif ch in NO_LINE_START:
                line += ch
            else:
                n += 1
                line = ch
        total += n + 1
    return max(1, total)


def ci(ref):
    s = "".join(ch for ch in ref if ch.isalpha())
    n = 0
    for ch in s:
        n = n * 26 + (ord(ch) - 64)
    return n


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("--sheet", help="只检查指定工作表")
    args = ap.parse_args()

    z = zipfile.ZipFile(args.src)
    sst = []
    if "xl/sharedStrings.xml" in z.namelist():
        sr = etree.fromstring(z.read("xl/sharedStrings.xml"))
        sst = ["".join(t.text or "" for t in si.iter("{%s}t" % M))
               for si in sr.findall("m:si", NS)]

    st = etree.fromstring(z.read("xl/styles.xml"))
    fonts = []
    for f in st.findall(".//m:fonts/m:font", NS):
        nm, sz = f.find("m:name", NS), f.find("m:sz", NS)
        fonts.append((nm.get("val") if nm is not None else "宋体",
                      float(sz.get("val")) if sz is not None else 11.0))
    xfs = st.findall(".//m:cellXfs/m:xf", NS)
    wraps, fids = [], []
    for xf in xfs:
        al = xf.find("m:alignment", NS)
        wraps.append(bool(al is not None and al.get("wrapText") in ("1", "true")))
        fids.append(int(xf.get("fontId") or 0))

    wb = etree.fromstring(z.read("xl/workbook.xml"))
    rels = etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    r2t = {x.get("Id"): x.get("Target") for x in rels}

    total_bad = checked = 0
    for s in wb.findall(".//m:sheets/m:sheet", NS):
        name = s.get("name")
        if args.sheet and args.sheet not in name:
            continue
        tgt = r2t[s.get("{%s}id" % R)].lstrip("/")
        if not tgt.startswith("xl/"):
            tgt = "xl/" + tgt
        root = etree.fromstring(z.read(tgt))

        colw = {}
        for c in root.findall(".//m:cols/m:col", NS):
            w = float(c.get("width") or 8.43)
            for i in range(int(c.get("min")), int(c.get("max")) + 1):
                colw[i] = w

        sd = root.find("m:sheetData", NS)
        if sd is None:
            continue
        bad = []
        for row in sd.findall("m:row", NS):
            if row.get("hidden") == "1":
                continue
            r = int(row.get("r"))
            h = float(row.get("ht")) if row.get("ht") else 14.25
            for c in row.findall("m:c", NS):
                t, v = c.get("t"), c.find("m:v", NS)
                if t == "s" and v is not None and v.text:
                    txt = sst[int(v.text)]
                elif t == "inlineStr":
                    isel = c.find("m:is", NS)
                    txt = ("".join(x.text or "" for x in isel.iter("{%s}t" % M))
                           if isel is not None else "")
                elif v is not None and v.text:
                    txt = v.text
                else:
                    continue
                if not txt.strip():
                    continue
                idx = int(c.get("s")) if c.get("s") else 0
                if idx >= len(wraps) or not wraps[idx]:
                    continue
                nm, size = fonts[fids[idx]] if fids[idx] < len(fonts) else ("宋体", 11.0)
                avail = colw.get(ci(c.get("r")), 8.43) * MDW + COL_PAD_PX - CELL_PAD_PX
                need = nlines(txt, font(nm, size), avail)
                lineh = round(size * LINE_RATIO, 1)
                # 至少能放 1 行；再按 (行高 - 内边距) 估算能放几行，容差 0.8 磅抵掉取整误差
                cap = max(1, int((h - 4 + 0.8) // lineh))
                checked += 1
                if need > cap:
                    bad.append((c.get("r"), need, cap, round(h, 1), txt[:24]))
        total_bad += len(bad)
        print("== %s：检查 %s" % (name, "通过" if not bad else "%d 处仍放不下" % len(bad)))
        for x in bad[:30]:
            print("   %-6s 需%d行/只能放%d行 (行高%.1f) | %s" % x)

    print("\n共检查 %d 个单元格，放不下 %d 个。" % (checked, total_bad))
    return 0 if total_bad == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
