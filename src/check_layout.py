# -*- coding: utf-8 -*-
"""
PPT 布局自检：越界检测 + 重叠检测 + 文本框高度估算

python-pptx 的文本会在设定高度之外自动撑开，因此必须按字号估算真实高度后再判断
是否与下方元素重叠。
"""
import math
import sys

from pptx import Presentation

EMU = 914400.0
PAGE_W, PAGE_H = 13.333, 7.5


def est_text_height(shape):
    """估算文本框真实高度（inch）：字号行高 + 自动换行行数"""
    w = shape.width / EMU
    total = 0.0
    for p in shape.text_frame.paragraphs:
        txt = "".join(r.text for r in p.runs)
        size = None
        for r in p.runs:
            if r.font.size:
                size = r.font.size.pt
        size = size or 14
        cn = sum(1 for c in txt if ord(c) > 0x2E80)
        en = len(txt) - cn
        line_w_pt = (cn * size + en * size * 0.55)
        avail_pt = (w - 0.06) * 72
        n_lines = max(1, math.ceil(line_w_pt / max(avail_pt, 1)))
        ls = p.line_spacing if isinstance(p.line_spacing, float) else 1.2
        total += n_lines * (size * ls / 72.0) + 0.06
    return total + 0.06


def rects(slide):
    out = []
    for sh in slide.shapes:
        l, t = sh.left / EMU, sh.top / EMU
        w, h = sh.width / EMU, sh.height / EMU
        if sh.shape_type == 13:
            kind = "pic"
        elif sh.has_table:
            kind = "table"
        elif sh.has_text_frame:
            kind = "text"
        else:
            kind = "shape"
        if kind == "table":
            h = sum(r.height for r in sh.table.rows) / EMU
        if kind == "text":
            h = est_text_height(sh) if sh.text_frame.text.strip() else 0.0
        txt = sh.text_frame.text[:26].replace("\n", " ") if sh.has_text_frame else ""
        out.append({"kind": kind, "l": l, "t": t, "w": w, "h": h, "txt": txt})
    return out


def overlap(a, b):
    ox = max(0, min(a["l"] + a["w"], b["l"] + b["w"]) - max(a["l"], b["l"]))
    oy = max(0, min(a["t"] + a["h"], b["t"] + b["h"]) - max(a["t"], b["t"]))
    return ox * oy


def main(path):
    prs = Presentation(path)
    issues = 0
    for i, slide in enumerate(prs.slides, 1):
        rs = [r for r in rects(slide) if r["h"] > 0.01]
        for r in rs:
            if r["l"] < -0.01 or r["t"] < -0.01 \
                    or r["l"] + r["w"] > PAGE_W + 0.01 \
                    or r["t"] + r["h"] > PAGE_H + 0.01:
                print(f"  [越界] P{i:>2} {r['kind']:5s} "
                      f"x{r['l']:.2f}~{r['l']+r['w']:.2f} "
                      f"y{r['t']:.2f}~{r['t']+r['h']:.2f}  {r['txt']}")
                issues += 1
        for a in range(len(rs)):
            for b in range(a + 1, len(rs)):
                A, B = rs[a], rs[b]
                ov = overlap(A, B)
                if ov <= 0:
                    continue
                area = min(A["w"] * A["h"], B["w"] * B["h"])
                if area <= 0:
                    continue
                if ov / area > 0.22:
                    print(f"  [重叠{ov/area:.0%}] P{i:>2} "
                          f"{A['kind']}~{B['kind']}  {A['txt']} || {B['txt']}")
                    issues += 1
    print(f"\n共 {len(prs.slides._sldIdLst)} 页，发现 {issues} 处布局问题")
    return issues


if __name__ == "__main__":
    sys.exit(0 if main(sys.argv[1]) == 0 else 1)
