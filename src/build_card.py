#!/usr/bin/env python3
"""构建 A4 双面招商顾问速查卡（PPTX 可编辑源文件）。

用法::

    python src/build_card.py            # 输出 dist/招商顾问速查卡-A4双面.pptx
    python src/build_card.py --out tmp.pptx

版式全部由本文件的厘米级坐标计算；业务文案在 src/content.py。
运行结束会打印每页内容底线坐标，超过可打印区则非零退出。
"""
from __future__ import annotations

import argparse
import math
import os
import sys

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Cm, Pt

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import content as C  # noqa: E402

# ---------------------------------------------------------------- 页面与配色
PAGE_W, PAGE_H = 21.0, 29.7          # A4 纵向（厘米）
M = 1.1                              # 左右边距
CW = PAGE_W - 2 * M                  # 内容宽度 18.8cm
BODY = 10.6                          # 正文磅值（硬约束：不小于 9pt）
TAB = 10.2                           # 表格正文磅值
SMALL = 9.0
FONT = "Microsoft YaHei"

INK = "1F2A30"
MUTED = "55636B"
ACCENT = "0E5E5E"
ACCENT_SOFT = "E7F0F0"
LINE = "CFDBDB"
BAND = "F4F8F8"
LEVEL_COLORS = {"A": "A3261E", "B": "A76000", "C": "54606A"}
APPROVAL_COLORS = ["1E6B3A", "0E5E5E", "A76000", "A3261E"]


def rgb(hex_str: str) -> RGBColor:
    return RGBColor.from_string(hex_str)


def _east_asian(run, typeface: str = FONT) -> None:
    """python-pptx 只写 a:latin；中日韩字形需要显式 a:ea。"""
    rpr = run._r.get_or_add_rPr()
    ea = rpr.find(qn("a:ea"))
    if ea is None:
        ea = etree.SubElement(rpr, qn("a:ea"))
    ea.set("typeface", typeface)


def style_run(run, size: float, bold: bool = False, color: str = INK,
              italic: bool = False) -> None:
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = FONT
    run.font.color.rgb = rgb(color)
    _east_asian(run)


def textbox(slide, x, y, w, h, lines, anchor=MSO_ANCHOR.TOP):
    """lines: dict(t=, size=, bold=, color=, before=, after=, align=, spacing=)。"""
    box = slide.shapes.add_textbox(Cm(x), Cm(y), Cm(w), Cm(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    first = True
    for spec in lines:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = spec.get("align", PP_ALIGN.LEFT)
        p.space_before = Pt(spec.get("before", 0))
        p.space_after = Pt(spec.get("after", 0))
        p.line_spacing = spec.get("spacing", 1.06)
        run = p.add_run()
        run.text = spec["t"]
        style_run(run, spec.get("size", BODY), spec.get("bold", False),
                  spec.get("color", INK), spec.get("italic", False))
    return box


def rule(slide, x, y, w, color: str = LINE, h: float = 0.028):
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(x), Cm(y), Cm(w), Cm(h))
    bar.fill.solid()
    bar.fill.fore_color.rgb = rgb(color)
    bar.line.fill.background()
    bar.shadow.inherit = False
    return bar


def box(slide, x, y, w, h, fill: str, border: str | None = None):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Cm(x), Cm(y), Cm(w), Cm(h))
    shape.adjustments[0] = 0.06
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(fill)
    if border:
        shape.line.color.rgb = rgb(border)
        shape.line.width = Pt(0.75)
    else:
        shape.line.fill.background()
    shape.shadow.inherit = False
    if shape.has_text_frame:
        shape.text_frame.word_wrap = True
    return shape


def heading(slide, y: float, num: str, title: str, height: float = 0.88) -> float:
    badge = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Cm(M), Cm(y + 0.02),
                                   Cm(0.66), Cm(0.62))
    badge.adjustments[0] = 0.16
    badge.fill.solid()
    badge.fill.fore_color.rgb = rgb(ACCENT)
    badge.line.fill.background()
    badge.shadow.inherit = False
    btf = badge.text_frame
    btf.margin_left = btf.margin_right = btf.margin_top = btf.margin_bottom = 0
    btf.vertical_anchor = MSO_ANCHOR.MIDDLE
    bp = btf.paragraphs[0]
    bp.alignment = PP_ALIGN.CENTER
    br = bp.add_run()
    br.text = num
    style_run(br, 12, True, "FFFFFF")
    textbox(slide, M + 0.82, y + 0.06, CW - 0.82, 0.62,
            [dict(t=title, size=13, bold=True, color=INK)])
    return y + height


# ---------------------------------------------------------------- 表格
def _est_lines(text: str, width_cm: float, size: float) -> int:
    """按字形宽度估算换行行数（中文 1 字宽，西文/数字约 0.55 字宽）。"""
    usable = max(1.0, width_cm - 0.34)
    per_line = max(1.0, usable / (size * 0.03528))
    units = sum(1.0 if ord(ch) > 0x2E80 else 0.55 for ch in str(text))
    return max(1, math.ceil(units / per_line))


def _cell_border(cell, color: str = LINE, width_emu: int = 6350) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnB", "a:lnT", "a:lnR", "a:lnL"):
        for old in tc_pr.findall(qn(tag)):
            tc_pr.remove(old)
        ln = etree.SubElement(tc_pr, qn(tag))
        ln.set("w", str(width_emu))
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        fill = etree.SubElement(ln, qn("a:solidFill"))
        clr = etree.SubElement(fill, qn("a:srgbClr"))
        clr.set("val", color)
        dash = etree.SubElement(ln, qn("a:prstDash"))
        dash.set("val", "solid")
        tc_pr.insert(0, ln)   # 逆序插入，得到 lnL/lnR/lnT/lnB 的合法顺序


def _fill_cell(cell, fill: str) -> None:
    cell.fill.solid()
    cell.fill.fore_color.rgb = rgb(fill)


def table(slide, y: float, cols: list[float], rows: list[list[tuple]],
          head: tuple[str, ...] | None, size: float = BODY,
          head_fill: str = ACCENT, cell_pad: float = 0.13,
          first_col_fill: list[str] | None = None,
          min_row_h: float = 0.62) -> float:
    """rows: 每行每列一个 (文本, 粗体, 颜色) 元组。返回表格底部 y。"""
    n_rows = len(rows) + (1 if head else 0)
    n_cols = len(cols)
    heights = []
    if head:
        heights.append(_est_lines("".join(head), sum(cols), size) * size * 1.34 * 0.03528 + 2 * cell_pad + 0.06)
    for row in rows:
        lines = max(_est_lines(txt, cols[i], size) for i, (txt, _b, _c) in enumerate(row))
        heights.append(max(min_row_h, lines * size * 1.34 * 0.03528 + 2 * cell_pad))
    total_h = sum(heights)
    shape = slide.shapes.add_table(n_rows, n_cols, Cm(M), Cm(y), Cm(sum(cols)), Cm(total_h))
    tbl = shape.table
    tbl.first_row = bool(head)
    tbl.horz_banding = False
    tbl.vert_banding = False
    for i, w in enumerate(cols):
        tbl.columns[i].width = Cm(w)
    for i, h in enumerate(heights):
        tbl.rows[i].height = Cm(h)

    body_font = size
    r0 = 0
    if head:
        for c, txt in enumerate(head):
            cell = tbl.cell(0, c)
            _fill_cell(cell, head_fill)
            _cell_border(cell)
            _write_cell(cell, txt, body_font, True, "FFFFFF", cell_pad)
        r0 = 1
    for ri, row in enumerate(rows):
        bg = "FFFFFF" if ri % 2 == 0 else BAND
        for ci, (txt, bold, color) in enumerate(row):
            cell = tbl.cell(r0 + ri, ci)
            fill = bg
            if first_col_fill and ci == 0 and first_col_fill[ri]:
                fill = bg
            _fill_cell(cell, fill)
            _cell_border(cell)
            _write_cell(cell, txt, body_font, bold, color, cell_pad)
    return y + total_h


def _write_cell(cell, txt, size, bold, color, pad=0.13) -> None:
    cell.margin_left = cell.margin_right = Cm(0.15)
    cell.margin_top = cell.margin_bottom = Cm(pad)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf = cell.text_frame
    tf.word_wrap = True
    tf.paragraphs[0].alignment = PP_ALIGN.LEFT
    tf.paragraphs[0].line_spacing = 1.08
    run = tf.paragraphs[0].add_run()
    run.text = txt
    style_run(run, size, bold, color)


def note(slide, y: float, text: str) -> float:
    """表下注释，返回注释块底部 y。"""
    h = _est_lines(text, CW, SMALL) * SMALL * 1.36 * 0.03528
    textbox(slide, M, y + 0.12, CW, h, [dict(t=text, size=SMALL, color=MUTED, spacing=1.1)])
    return y + 0.12 + h


def bullets(slide, y: float, w: float, items: list[str], size: float = BODY,
            marker: str = "•", gap: float = 0.16) -> float:
    """带项目符号的段落列表，返回底部 y。"""
    lines = []
    for it in items:
        lines.append(dict(t=f"{marker}  {it}", size=size, after=6))
    h = sum(_est_lines(it, w - 0.32, size) * size * 1.36 * 0.03528 + gap for it in items)
    textbox(slide, M + 0.02, y, w, h, lines)
    return y + h


def flow(slide, y: float, labels: list[str], h: float = 1.02, size: float = 9.2,
         arrow: str = "›") -> float:
    """等宽流程条：8 个状态 / 4 级审批在版面上走成一条链。"""
    n = len(labels)
    arrow_w = 0.40
    chip_w = (CW - arrow_w * (n - 1)) / n
    x = M
    for i, lab in enumerate(labels):
        chip = box(slide, x, y, chip_w, h, ACCENT_SOFT, ACCENT)
        tf = chip.text_frame
        tf.margin_left = tf.margin_right = Cm(0.04)
        tf.margin_top = tf.margin_bottom = Cm(0.02)
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        par = tf.paragraphs[0]
        par.alignment = PP_ALIGN.CENTER
        run = par.add_run()
        run.text = lab
        style_run(run, size, True, ACCENT)
        x += chip_w
        if i < n - 1:
            textbox(slide, x, y + h / 2 - 0.22, arrow_w, 0.44,
                    [dict(t=arrow, size=13, bold=True, color=ACCENT, align=PP_ALIGN.CENTER)])
            x += arrow_w
    return y + h


# ---------------------------------------------------------------- 页眉页脚
def page_head(slide, kicker: str, title: str, subtitle: str, page_no: str) -> float:
    rule(slide, 0, 0, PAGE_W, ACCENT, 0.30)
    textbox(slide, M, 0.52, CW - 2.4, 0.36,
            [dict(t=kicker, size=9.5, color=MUTED)])
    textbox(slide, PAGE_W - M - 2.4, 0.52, 2.4, 0.36,
            [dict(t=page_no, size=9.5, color=ACCENT, bold=True, align=PP_ALIGN.RIGHT)])
    textbox(slide, M, 0.86, CW, 1.02,
            [dict(t=title, size=26, bold=True, color=INK, spacing=1.0)])
    textbox(slide, M, 1.93, CW, 0.4,
            [dict(t=subtitle, size=12, bold=True, color=ACCENT)])
    rule(slide, M, 2.44, CW, LINE, 0.03)
    return 2.62


def page_foot(slide) -> None:
    rule(slide, M, 28.12, CW, LINE, 0.028)
    textbox(slide, M, 28.24, CW * 0.52, 0.5,
            [dict(t=C.FOOTER_LEFT, size=SMALL, color=MUTED)])
    textbox(slide, M + CW * 0.50, 28.24, CW * 0.50, 0.5,
            [dict(t=C.FOOTER_RIGHT, size=SMALL, color=MUTED, align=PP_ALIGN.RIGHT)])


# ---------------------------------------------------------------- 页 1 正面
def build_front(slide) -> float:
    y = page_head(slide, "会员空间平台 · 招商条线分岗培训材料 · A4 双面",
                  C.DOC_TITLE, C.FRONT_TITLE, "正面 · 1 / 2")

    y = heading(slide, y, "1", "线索分级：判断标准与跟进时限", 0.86)
    rows = [[(lvl, True, LEVEL_COLORS[lvl[0]]), (crit, False, INK), (sla, True, INK)]
            for lvl, crit, sla in C.LEVEL_ROWS]
    y = table(slide, y, [2.25, 9.35, 7.2], rows, C.LEVEL_HEAD, size=TAB, cell_pad=0.22,
              min_row_h=1.02)
    y = note(slide, y, "注：" + C.LEVEL_NOTE)

    y = heading(slide, y + 0.18, "2", "官网线索：首次联系时限", 0.84)
    box(slide, M, y, CW, 1.54, ACCENT_SOFT, ACCENT)
    textbox(slide, M + 0.26, y + 0.20, CW - 0.52, 1.2,
            [dict(t=C.WEB_BODY, size=10.5, bold=True, color=ACCENT, after=3),
             dict(t=C.WEB_DETAIL, size=9.4, color=INK, spacing=1.08)])
    y = y + 1.54

    y = heading(slide, y + 0.36, "3", "8 个线索状态的推进条件", 0.84)
    rows = [[(a, True, MUTED), (b, True, INK), (c, False, INK), (d, False, MUTED)]
            for a, b, c, d in C.STATUS_ROWS]
    y = table(slide, y, [0.85, 4.05, 8.55, 5.35], rows, C.STATUS_HEAD, size=TAB,
              cell_pad=0.18, min_row_h=0.92)
    y = note(slide, y, "注：" + C.STATUS_RULE)

    y = flow(slide, y + 0.22, [s[1].split(" ")[0] for s in C.STATUS_ROWS])

    tip_y = y + 0.26
    box(slide, M, tip_y, CW, 1.22, BAND, LINE)
    textbox(slide, M + 0.24, tip_y + 0.21, CW - 0.48, 0.84,
            [dict(t=C.USAGE_LINE, size=9.4, color=INK, spacing=1.12)])
    textbox(slide, M + 0.02, tip_y + 1.34, CW, 0.34,
            [dict(t=C.PRINT_LINE, size=SMALL, color=MUTED, spacing=1.1)])
    return tip_y + 1.68


# ---------------------------------------------------------------- 页 2 背面
def build_back(slide) -> float:
    y = page_head(slide, "会员空间平台 · 招商条线分岗培训材料 · A4 双面",
                  C.DOC_TITLE, C.BACK_TITLE, "背面 · 2 / 2")

    y = heading(slide, y, "4", "报价审批路径：4 级，逐级写明审批人岗位", 0.86)
    rows = []
    for i, (lvl, scene, who, trace) in enumerate(C.APPROVAL_ROWS):
        rows.append([(lvl, True, APPROVAL_COLORS[i]), (scene, False, INK),
                     (who, True, INK), (trace, False, MUTED)])
    y = table(slide, y, [3.15, 6.35, 5.15, 4.15], rows, C.APPROVAL_HEAD, size=TAB,
              cell_pad=0.20, min_row_h=1.06)
    y = note(slide, y, "注：" + C.APPROVAL_NOTE)

    y = flow(slide, y + 0.22,
             ["标准价 · 本人提交", "权限内 · 本人确认", "超权限 · 主管审批", "特殊条款 · 法务审核"])
    y = heading(slide, y + 0.34, "5", C.RESERVE_HEAD, 0.84)
    y = bullets(slide, y, CW, C.RESERVE_ITEMS, size=BODY)

    y = heading(slide, y + 0.34, "6", C.ESIGN_HEAD, 0.84)
    rows = [[(f"第 {i + 1} 步 · {name}", True, ACCENT), (desc, False, INK)]
            for i, (name, desc) in enumerate(C.ESIGN_STEPS)]
    y = table(slide, y, [4.75, 14.05], rows, None, size=TAB, cell_pad=0.20, min_row_h=0.94)

    y = heading(slide, y + 0.36, "7", C.AI_HEAD, 0.84)
    h = 3.35
    box(slide, M, y, CW, h, BAND, LINE)
    bullets(slide, y + 0.20, CW - 0.44, C.AI_ITEMS, size=BODY, marker="–")
    return y + h


def main() -> int:
    ap = argparse.ArgumentParser()
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    ap.add_argument("--out", default=os.path.join(root, "dist", "招商顾问速查卡-A4双面.pptx"))
    args = ap.parse_args()

    prs = Presentation()
    prs.slide_width = Cm(PAGE_W)
    prs.slide_height = Cm(PAGE_H)
    blank = prs.slide_layouts[6]

    bottoms = []
    for builder in (build_front, build_back):
        slide = prs.slides.add_slide(blank)
        bottoms.append(builder(slide))
        page_foot(slide)

    core = prs.core_properties
    core.title = f"{C.DOC_TITLE}（A4 双面）"
    core.subject = "会员空间平台 · 招商条线分岗培训材料"
    core.author = "Member Space Platform Training"
    core.keywords = "招商顾问,线索分级,跟进时限,报价审批,速查卡"
    core.comments = f"{C.VERSION}，示例数据均为虚构"

    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    prs.save(args.out)

    limit = PAGE_H - 1.45   # 页脚线以上留白
    for i, bottom in enumerate(bottoms, start=1):
        print(f"page {i}: content bottom = {bottom:.2f} cm  (printable limit {limit:.2f} cm)")
    print(f"slides = {len(prs.slides._sldIdLst)}, saved -> {args.out}")
    over = [i for i, b in enumerate(bottoms, start=1) if b > limit]
    if over:
        print(f"ERROR: content overflows printable area on page(s) {over}", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
