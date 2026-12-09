#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""fix_line_snap.py —— 修复存量 docx 的「1.5 倍行距被文档网格顶到 2 格」问题。

背景：交付文件曾带非法/过小的行网格（linePitch=360/312），1.5 倍行距（需求约 23pt）
超过一格，被 snapToGrid 吸附顶到 2 格（31~36pt），视觉行距 2~2.3 倍。
本脚本：
  1. 全部段落（含表格内）写入 snapToGrid=0 → 行距按字面 1.5 倍生效；
  2. sectPr 网格规范化为模板实测合法值 linesAndChars 579/-849（22 行 28 字）；
  3. 修复非法段落标记字号（w:sz 值为 EMU 数，如 304800）：按该段正文 run 字号回写；
  4. 正文段 spacing before/after 清零（规范：正文无空行）。
铁律：原件一字节不动，一律另存「（行距修复）」新文件，与原件同目录。

用法：python fix_line_snap.py 文件1.docx [文件2.docx ...]
"""
import os
import sys

sys.stdout.reconfigure(encoding="utf-8")

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

_MAX_HALF_PT = 32767  # w:sz 合法上限（半磅）


def snap_off(p):
    """段落不对齐网格（幂等）。snapToGrid 在 pPr 子元素序中位于 spacing 之前。"""
    pPr = p._p.get_or_add_pPr()
    s2g = pPr.find(qn("w:snapToGrid"))
    if s2g is None:
        s2g = OxmlElement("w:snapToGrid")
        pPr.insert_element_before(s2g, "w:spacing", "w:ind", "w:jc",
                                  "w:textAlignment", "w:outlineLvl", "w:rPr")
    s2g.set(qn("w:val"), "0")


def fix_para_mark_sz(p):
    """修复段落标记的非法字号（历史 bug：EMU 数当半磅写入，如 304800）。"""
    pPr = p._p.pPr
    if pPr is None:
        return False
    rPr = pPr.find(qn("w:rPr"))
    if rPr is None:
        return False
    # 参考字号：取该段第一个带合法字号的 run；没有则默认 24（小四）
    ref = "24"
    for r in p.runs:
        rpr = r._element.rPr
        if rpr is not None:
            sz = rpr.find(qn("w:sz"))
            if sz is not None and sz.get(qn("w:val")).isdigit():
                v = int(sz.get(qn("w:val")))
                if 2 <= v <= _MAX_HALF_PT:
                    ref = str(v)
                    break
    changed = False
    for tag in ("w:sz", "w:szCs"):
        el = rPr.find(qn(tag))
        if el is not None:
            raw = el.get(qn("w:val"))
            if raw and raw.isdigit() and not (2 <= int(raw) <= _MAX_HALF_PT):
                el.set(qn("w:val"), ref)
                changed = True
    return changed


def zero_spacing(p):
    """正文段 spacing before/after 清零（不动 line/lineRule）。"""
    pPr = p._p.get_or_add_pPr()
    sp = pPr.find(qn("w:spacing"))
    if sp is not None:
        for k in ("w:before", "w:after", "w:beforeAutospacing", "w:afterAutospacing"):
            v = sp.get(qn(k))
            if k.endswith("Autospacing"):
                if v not in (None, "0"):
                    sp.set(qn(k), "0")
            elif v not in (None, "0"):
                sp.set(qn(k), "0")


def fix_doc(path):
    doc = Document(path)
    n_para = n_sz = 0
    body = doc.element.body
    for p_el in body.iter(qn("w:p")):
        # 构造轻量代理以复用工具函数
        from docx.text.paragraph import Paragraph
        p = Paragraph(p_el, None)
        snap_off(p)
        n_para += 1
        if fix_para_mark_sz(p):
            n_sz += 1
        zero_spacing(p)
    # sectPr 网格规范化
    for sectPr in body.iter(qn("w:sectPr")):
        dg = sectPr.find(qn("w:docGrid"))
        if dg is None:
            dg = OxmlElement("w:docGrid")
            sectPr.append(dg)
        # 清掉全部属性重写（历史文件带非法 type="docGrid" / charsLine）
        for k in list(dg.attrib):
            del dg.attrib[k]
        dg.set(qn("w:type"), "linesAndChars")
        dg.set(qn("w:linePitch"), "579")   # 22 行/页
        dg.set(qn("w:charSpace"), "-849")   # 28 字/行
    base, ext = os.path.splitext(path)
    out = base + "（行距修复）" + ext
    doc.save(out)
    print(f"[fix] {os.path.basename(path)}: {n_para} 段 snapToGrid=0，{n_sz} 段修字号 -> {os.path.basename(out)}")
    return out


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    for a in sys.argv[1:]:
        fix_doc(a)
