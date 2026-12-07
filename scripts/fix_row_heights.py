# -*- coding: utf-8 -*-
"""修复 Excel 打印时单元格文字被截断（行高不足）的问题。

用法：
    python fix_row_heights.py <源文件.xlsx> [-o 输出文件.xlsx] [--dry-run] [--report]

默认输出到源文件同目录，文件名加 "_行高修复" 后缀，不修改源文件。

原理
----
xlsx 里每一行可以带一个固定行高 <row ht="107.8" customHeight="1">。
一旦文字变多（改了内容、加了列、字号变大），固定的行高就装不下，
打印/导出 PDF 时多出来的行会被直接裁掉——屏幕上"看起来"有字，打出来没有。

本工具用 Windows 上真实的中文字体文件逐字测量换行，算出每行真正需要的
高度，只增不减地写回。同时清理会让 Excel「自动调整行高」失效的固定标记。
"""
import argparse
import math
import re
import shutil
import sys
import zipfile
from pathlib import Path

from lxml import etree
from PIL import ImageFont

M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"m": M}

# ---- 排版常量（由 Excel 实测反推，见 SKILL.md「为什么用这些数字」）----
LINE_RATIO = 1.295   # 行距 = 字号 × 1.295（11 号 → 14.25 磅）
PAD_PT = 4.0         # 单元格上下内边距
SLACK_PT = 1.5       # 安全余量，抵消打印缩放取整
MDW = 9.11           # 默认字体最大数字宽度（像素）
COL_PAD_PX = 5       # 列宽公式里的固定 5 像素
CELL_PAD_PX = 5      # 单元格左右内边距
NO_LINE_START = "，。、；：？！）》】」』%…"  # 不能出现在行首的字符

FONT_FILES = {
    "宋体": "C:/Windows/Fonts/simsun.ttc",
    "simsun": "C:/Windows/Fonts/simsun.ttc",
    "新宋体": "C:/Windows/Fonts/simsun.ttc",
    "微软雅黑": "C:/Windows/Fonts/msyh.ttc",
    "microsoft yahei": "C:/Windows/Fonts/msyh.ttc",
    "黑体": "C:/Windows/Fonts/simhei.ttf",
    "simhei": "C:/Windows/Fonts/simhei.ttf",
}
_font_cache = {}


def get_font(name, size_pt):
    key = (name, round(size_pt, 2))
    if key not in _font_cache:
        path = FONT_FILES.get((name or "").strip().lower(), FONT_FILES["宋体"])
        px = max(1, int(round(size_pt * 96 / 72)))
        try:
            _font_cache[key] = ImageFont.truetype(path, px, index=0)
        except Exception:
            _font_cache[key] = ImageFont.load_default()
    return _font_cache[key]


def text_width(font, s):
    try:
        return font.getlength(s)
    except Exception:
        return font.getbbox(s)[2]


def wrap_lines(text, font, avail_px):
    """按实际字宽贪心换行，中文标点不落到行首。返回行数。"""
    if avail_px <= 1:
        return 1
    total = 0
    for para in text.split("\n"):
        if not para:
            total += 1
            continue
        line, n = "", 0
        for ch in para:
            if text_width(font, line + ch) <= avail_px or not line:
                line += ch
            elif ch in NO_LINE_START:
                line += ch
            else:
                n += 1
                line = ch
        total += n + 1
    return max(1, total)


def col_to_idx(ref):
    s = "".join(ch for ch in ref if ch.isalpha())
    n = 0
    for ch in s:
        n = n * 26 + (ord(ch) - 64)
    return n


def load_shared_strings(z):
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    root = etree.fromstring(z.read("xl/sharedStrings.xml"))
    return ["".join(t.text or "" for t in si.iter("{%s}t" % M))
            for si in root.findall("m:si", NS)]


def load_styles(z):
    st = etree.fromstring(z.read("xl/styles.xml"))
    fonts = []
    for f in st.findall(".//m:fonts/m:font", NS):
        nm, sz = f.find("m:name", NS), f.find("m:sz", NS)
        fonts.append((nm.get("val") if nm is not None else "宋体",
                      float(sz.get("val")) if sz is not None else 11.0))
    xfs = st.findall(".//m:cellXfs/m:xf", NS)
    wraps, fontids = [], []
    for xf in xfs:
        al = xf.find("m:alignment", NS)
        wraps.append(bool(al is not None and al.get("wrapText") in ("1", "true")))
        fontids.append(int(xf.get("fontId") or 0))
    return fonts, wraps, fontids


def cell_text(c, sst):
    t, v = c.get("t"), c.find("m:v", NS)
    if t == "s":
        return sst[int(v.text)] if (v is not None and v.text is not None) else ""
    if t == "inlineStr":
        isel = c.find("m:is", NS)
        return "".join(x.text or "" for x in isel.iter("{%s}t" % M)) if isel is not None else ""
    return v.text if (v is not None and v.text) else ""


def process_sheet(xml, sst, fonts, wraps, fontids, name, changes):
    root = etree.fromstring(xml)

    colw, hidden_cols = {}, set()
    for c in root.findall(".//m:cols/m:col", NS):
        w = float(c.get("width") or 8.43)
        for i in range(int(c.get("min")), int(c.get("max")) + 1):
            colw[i] = w
            if c.get("hidden") == "1":
                hidden_cols.add(i)

    merged = {}
    for mc in root.findall(".//m:mergeCells/m:mergeCell", NS):
        ref = mc.get("ref")
        if ":" not in ref:
            continue
        a, b = ref.split(":")
        m1, m2 = re.match(r"([A-Z]+)(\d+)", a), re.match(r"([A-Z]+)(\d+)", b)
        c1, r1 = col_to_idx(m1.group(1)), int(m1.group(2))
        c2, r2 = col_to_idx(m2.group(1)), int(m2.group(2))
        merged[(r1, c1)] = (c2 - c1 + 1, r2 - r1 + 1)

    sd = root.find("m:sheetData", NS)
    if sd is None:
        return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

    for row in sd.findall("m:row", NS):
        if row.get("hidden") == "1":
            continue
        r = int(row.get("r"))
        need_pt = 0.0
        worst = ""
        for c in row.findall("m:c", NS):
            txt = cell_text(c, sst)
            if not txt.strip():
                continue
            idx = int(c.get("s")) if c.get("s") else 0
            # 未开自动换行的单元格，文字横向溢出，不影响行高
            if idx >= len(wraps) or not wraps[idx]:
                continue
            ci = col_to_idx(c.get("r"))
            span, rowspan = merged.get((r, ci), (1, 1))
            if rowspan > 1:
                continue
            width = sum(colw.get(k, 8.43) for k in range(ci, ci + span)
                        if k not in hidden_cols)
            if width <= 1.0:
                continue
            fname, fsize = "宋体", 11.0
            fid = fontids[idx]
            if fid < len(fonts):
                fname, fsize = fonts[fid]
            avail_px = width * MDW + COL_PAD_PX - CELL_PAD_PX
            lines = wrap_lines(txt, get_font(fname, fsize), avail_px)
            h = lines * round(fsize * LINE_RATIO, 1)
            if h > need_pt:
                need_pt, worst = h, c.get("r")

        old = float(row.get("ht")) if row.get("ht") else 14.25
        new = round(need_pt + PAD_PT + SLACK_PT, 1) if need_pt else old
        if new > old + 0.05:
            row.set("ht", "%.1f" % new)
            row.set("customHeight", "1")
            changes.append((name, r, old, new, worst))

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def unlock_autofit(xml):
    """清掉会让「自动调整行高」失效的固定行高标记，并解除相关保护限制。

    - <sheetProtection formatRows="0"> 表示禁止调行高（且缺 sheet="1" 时其实未启用，
      但 WPS 常写成这样，一并清理）
    - 用户手动拖过的行带 customHeight="1"，自动调整会跳过它
    """
    root = etree.fromstring(xml)
    sp = root.find("m:sheetProtection", NS)
    if sp is not None:
        for attr in ("formatRows", "formatColumns", "formatCells"):
            sp.attrib.pop(attr, None)
        if not sp.attrib:
            root.remove(sp)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def sheet_name_map(data):
    wb = etree.fromstring(data["xl/workbook.xml"])
    rels = etree.fromstring(data["xl/_rels/workbook.xml.rels"])
    rid2t = {x.get("Id"): x.get("Target") for x in rels}
    out = {}
    for s in wb.findall(".//m:sheets/m:sheet", NS):
        tgt = rid2t.get(s.get("{%s}id" % R), "").lstrip("/")
        if not tgt.startswith("xl/"):
            tgt = "xl/" + tgt
        out[tgt] = s.get("name")
    return out


def main():
    ap = argparse.ArgumentParser(description="修复 Excel 行高不足导致的打印截字")
    ap.add_argument("src", help="源 xlsx 文件")
    ap.add_argument("-o", "--output", help="输出文件（默认在源文件旁加 _行高修复）")
    ap.add_argument("--dry-run", action="store_true", help="只报告，不写文件")
    args = ap.parse_args()

    src = Path(args.src)
    if not src.exists():
        print("找不到文件: %s" % src, file=sys.stderr)
        return 1
    if src.suffix.lower() not in (".xlsx", ".xlsm"):
        print("只支持 .xlsx / .xlsm（.xls 请先另存为 .xlsx）", file=sys.stderr)
        return 1

    dst = Path(args.output) if args.output else src.with_name(src.stem + "_行高修复" + src.suffix)

    with zipfile.ZipFile(src) as z:
        sst = load_shared_strings(z)
        fonts, wraps, fontids = load_styles(z)
        names = z.namelist()
        data = {n: z.read(n) for n in names}
    smap = sheet_name_map(data)

    changes = []
    for n in names:
        if n.startswith("xl/worksheets/sheet") and n.endswith(".xml"):
            data[n] = process_sheet(data[n], sst, fonts, wraps, fontids,
                                    smap.get(n, n), changes)
            data[n] = unlock_autofit(data[n])

    # 报告
    from collections import defaultdict
    by = defaultdict(list)
    for s, r, o, nw, w in changes:
        by[s].append((r, o, nw, w))
    for s, items in by.items():
        print("== %s：%d 行需要加高" % (s, len(items)))
        for r, o, nw, w in items:
            print("   行%-4d %7.1f → %7.1f   (最长格 %s)" % (r, o, nw, w))
    if not changes:
        print("所有行高都够用，无需修改。")

    if args.dry_run:
        print("\n[dry-run] 未写入文件。")
        return 0

    dst.parent.mkdir(parents=True, exist_ok=True)
    tmp = dst.with_suffix(".tmp" + dst.suffix)
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
        for n in names:
            out.writestr(n, data[n])
    tmp.replace(dst)
    print("\n已保存: %s" % dst)
    print("共加高 %d 行。" % len(changes))
    return 0


if __name__ == "__main__":
    sys.exit(main())
