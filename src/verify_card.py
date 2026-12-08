#!/usr/bin/env python3
"""验收自检：直接对成品 PPTX 与 PDF 断言，而不是对文案字典断言。

用法::

    python src/verify_card.py
    python src/verify_card.py --pptx dist/x.pptx --pdf dist/x.pdf

覆盖 AC1 三级分级与时限、AC2 四级审批与岗位、AC3 无价格与折扣比例数字、
AC4 正文磅值不小于 9pt；另含 A4 双面、版面越界、8 个状态、电子签 5 步等结构断言。
全部通过退出码 0，任一失败退出码 1。
"""
from __future__ import annotations

import argparse
import os
import sys

from pptx import Presentation

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_PPTX = os.path.join(ROOT, "dist", "招商顾问速查卡-A4双面.pptx")
DEFAULT_PDF = os.path.join(ROOT, "dist", "招商顾问速查卡-A4双面.pdf")

MIN_PT = 9.0
PAGE_W_CM, PAGE_H_CM = 21.0, 29.7
NL = chr(10)
JOB_WORDS = ("招商顾问", "招商主管", "法务", "财务")
PCT_MARKS = ("折", "%", "％")
MONEY_MARKS = ("元", "块", "万")
CURRENCY = ("¥", "￥", "$", "＄")
PRICE_WORDS = ("报价", "价格", "单价")


class Report:
    def __init__(self) -> None:
        self.rows = []

    def check(self, cid: str, ok: bool, detail: str) -> bool:
        ok = bool(ok)
        self.rows.append((cid, ok, detail))
        print("[" + ("PASS" if ok else "FAIL") + "] " + cid + ": " + detail)
        return ok

    def summary(self) -> int:
        total = len(self.rows)
        failed = [r for r in self.rows if not r[1]]
        print("-" * 72)
        print("checks=" + str(total) + " passed=" + str(total - len(failed)) +
              " failed=" + str(len(failed)))
        for cid, _ok, detail in failed:
            print("  FAILED " + cid + ": " + detail)
        return 1 if failed else 0


def slide_strings(slide) -> list[str]:
    out = []
    for shape in slide.shapes:
        if shape.has_text_frame:
            out.append(shape.text_frame.text)
        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    out.append(cell.text)
    return out


def slide_text(slide) -> str:
    return NL.join(slide_strings(slide))


def table_rows(tbl) -> list[list[str]]:
    return [[cell.text.strip() for cell in row.cells] for row in tbl.rows]


def find_table(slide, *header_words):
    for shape in slide.shapes:
        if not shape.has_table:
            continue
        rows = table_rows(shape.table)
        if not rows:
            continue
        head = " ".join(rows[0])
        if all(word in head for word in header_words):
            return rows
    return None


def iter_runs(slide):
    for shape in slide.shapes:
        frames = []
        if shape.has_text_frame:
            frames.append(shape.text_frame)
        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    frames.append(cell.text_frame)
        for frame in frames:
            for para in frame.paragraphs:
                for run in para.runs:
                    if run.text.strip():
                        yield run


def price_hits(text: str) -> list[tuple[str, str]]:
    """逐字符扫描价格与折扣比例证据，返回 (类型, 上下文片段)。"""
    hits = []
    for i, ch in enumerate(text):
        if not ch.isdigit():
            continue
        after2 = text[i + 1:i + 3]
        before = text[max(0, i - 4):i]
        snippet = before + text[i:i + 3]
        for mark in PCT_MARKS:
            if mark in after2:
                hits.append(("discount-percent", snippet))
                break
        for mark in MONEY_MARKS:
            if mark in after2:
                hits.append(("money-unit", snippet))
                break
        for mark in CURRENCY:
            if mark in before:
                hits.append(("currency", snippet))
                break
        if "折扣" in before:
            hits.append(("discount-word", snippet))
        if before.rstrip().endswith("打") and "折" in after2:
            hits.append(("discount-dazhe", snippet))
        for word in PRICE_WORDS:
            if word in before:
                hits.append(("price-field", snippet))
                break
    return hits


def bounds_cm(shape):
    return (shape.left / 360000.0, shape.top / 360000.0,
            (shape.left + shape.width) / 360000.0,
            (shape.top + shape.height) / 360000.0)


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--pptx", default=DEFAULT_PPTX)
    ap.add_argument("--pdf", default=DEFAULT_PDF)
    args = ap.parse_args()
    rep = Report()

    prs = Presentation(args.pptx)
    slides = list(prs.slides)
    rep.check("S0-01 幻灯片数为双面 2 页", len(slides) == 2, "slides=" + str(len(slides)))
    w_cm = prs.slide_width / 360000.0
    h_cm = prs.slide_height / 360000.0
    rep.check("S0-02 页面为 A4 纵向 21.00 x 29.70 cm",
              abs(w_cm - PAGE_W_CM) < 0.05 and abs(h_cm - PAGE_H_CM) < 0.05,
              "size=" + format(w_cm, ".2f") + " x " + format(h_cm, ".2f") + " cm")

    front, back = slides[0], slides[1]
    ftxt, btxt = slide_text(front), slide_text(back)

    levels = find_table(front, "判断标准", "跟进时限")
    ok_levels = levels is not None and len(levels) == 4
    rep.check("AC1-01 正面分级表存在（表头含判断标准与跟进时限）且为表头加三级",
              ok_levels, "rows=" + str(0 if levels is None else len(levels)))
    if ok_levels:
        body = levels[1:]
        got = [row[0] for row in body]
        rep.check("AC1-02 三级依次为 A 级 / B 级 / C 级", got == ["A 级", "B 级", "C 级"],
                  "levels=" + str(got))
        rep.check("AC1-03 每级都写了判断标准，且每行不少于 12 个字",
                  all(len(row[1]) >= 12 for row in body),
                  "criteria_chars=" + ",".join(str(len(row[1])) for row in body))
        sla = {row[0]: row[2] for row in body}
        rep.check("AC1-04 A 级跟进时限为当天", "当天" in sla["A 级"],
                  "A 级=" + sla["A 级"])
        rep.check("AC1-05 B 级跟进时限为 3 个工作日内", "3 个工作日" in sla["B 级"],
                  "B 级=" + sla["B 级"])
        rep.check("AC1-06 C 级跟进时限为每月 1 次", "每月 1 次" in sla["C 级"],
                  "C 级=" + sla["C 级"])
    rep.check("AC1-07 正面写明官网线索首次联系时限为 1 个工作日内",
              "官网" in ftxt and "1 个工作日内" in ftxt,
              "count_1workday=" + str(ftxt.count("1 个工作日内")))

    status = find_table(front, "线索状态", "必须留痕")
    rep.check("AC1-08 正面列出 8 个线索状态及其推进条件",
              status is not None and len(status) == 9,
              "data_rows=" + str(0 if status is None else len(status) - 1))
    if status is not None:
        rep.check("AC1-09 已到访状态的推进条件为须有到访记录",
                  any("已到访" in row[1] and "到访记录" in row[2] for row in status[1:]),
                  "row=" + str([row[1] for row in status[1:] if "已到访" in row[1]]))
        rep.check("AC1-10 方案中状态的推进条件为方案已发出",
                  any("方案中" in row[1] and "方案已发出" in row[2] for row in status[1:]),
                  "row=" + str([row[1] for row in status[1:] if "方案中" in row[1]]))

    appr = find_table(back, "审批人岗位")
    ok_appr = appr is not None and len(appr) == 5
    rep.check("AC2-01 背面审批表为 4 级（表头加 4 行）", ok_appr,
              "rows=" + str(0 if appr is None else len(appr)))
    if ok_appr:
        body = appr[1:]
        rep.check("AC2-02 四级编号连续为 1 至 4",
                  [row[0][:2] for row in body] == ["1 ", "2 ", "3 ", "4 "],
                  "labels=" + str([row[0] for row in body]))
        rep.check("AC2-03 每级都写明审批人岗位（含岗位名）",
                  all(any(w in row[2] for w in JOB_WORDS) for row in body),
                  "posts=" + " / ".join(row[2] for row in body))
        cover = (("标准价", "无需审批"), ("权限内", "招商顾问本人"),
                 ("超权限", "招商主管"), ("特殊条款", "法务"))
        hits = [scene in (body[i][0] + body[i][1]) and who in body[i][2]
                for i, (scene, who) in enumerate(cover)]
        rep.check("AC2-04 四级情形与审批人岗位一一对应",
                  all(hits), "per_row=" + str(hits))
    rep.check("AC2-05 背面写明房态预留最长 7 天且到期自动释放",
              "7 天" in btxt and "自动释放" in btxt,
              "count_7day=" + str(btxt.count("7 天")))
    rep.check("AC2-06 背面写明电子签合同 5 步", btxt.count("第 ") >= 5,
              "step_marks=" + str(btxt.count("第 ")))
    rep.check("AC2-07 背面写明 AI 助理三条规则（复核队列 / 不得直接外发 / 不计算金额）",
              "复核队列" in btxt and "不得直接对外发送" in btxt and "不计算金额" in btxt,
              "three_rules=all matched")

    all_text = ftxt + NL + btxt
    hits = price_hits(all_text)
    kinds = {}
    for kind, _snip in hits:
        kinds[kind] = kinds.get(kind, 0) + 1
    rep.check("AC3-01 全卡不含具体价格与折扣比例数字", not hits,
              "hits=" + str(len(hits)) + " by_kind=" + str(kinds) +
              " sample=" + str([h[1] for h in hits[:3]]))
    rep.check("AC3-02 全卡不使用百分号字符",
              "%" not in all_text and "％" not in all_text,
              "percent=" + str(all_text.count("%")))
    rep.check("AC3-03 全卡统一以《当期价目表》指代价格",
              all_text.count("当期价目表") >= 3,
              "occurrences=" + str(all_text.count("当期价目表")))

    sizes = []
    missing = []
    for slide in slides:
        for run in iter_runs(slide):
            if run.font.size is None:
                missing.append(run.text[:16])
            else:
                sizes.append(run.font.size.pt)
    min_pt = min(sizes) if sizes else 0.0
    rep.check("AC4-01 全部文字 run 都显式设定了字号", not missing,
              "runs_without_size=" + str(len(missing)) + " runs=" + str(len(sizes)))
    rep.check("AC4-02 源文件最小字号不小于 9pt", min_pt >= MIN_PT - 0.001,
              "min_pt=" + format(min_pt, ".2f") + " runs=" + str(len(sizes)))
    rep.check("AC4-03 不存在小于 9pt 的文字", not [s for s in sizes if s < MIN_PT - 0.001],
              "below_9pt=" + str(len([s for s in sizes if s < MIN_PT - 0.001])))

    over = []
    for idx, slide in enumerate(slides, start=1):
        for shape in slide.shapes:
            left, top, right, bottom = bounds_cm(shape)
            if (left < -0.01 or top < -0.01 or right > PAGE_W_CM + 0.01
                    or bottom > PAGE_H_CM + 0.01):
                over.append((idx, round(left, 2), round(top, 2), round(right, 2),
                             round(bottom, 2)))
    rep.check("S0-03 所有形状都在页面范围内", not over, "overflow=" + str(over[:3]))

    if not os.path.exists(args.pdf):
        rep.check("PDF-01 PDF 打印稿存在", False, "missing=" + args.pdf)
        return rep.summary()
    try:
        import pypdf
    except ImportError:
        rep.check("PDF-01 pypdf 可用", False, "pypdf not installed")
        return rep.summary()
    reader = pypdf.PdfReader(args.pdf)
    rep.check("PDF-01 PDF 打印稿为 2 页", len(reader.pages) == 2,
              "pages=" + str(len(reader.pages)))
    boxes = [(round(float(page.mediabox.width), 1), round(float(page.mediabox.height), 1))
             for page in reader.pages]
    rep.check("PDF-02 每页为 A4 尺寸 595.3 x 841.9 pt",
              all(abs(w - 595.3) <= 1.0 and abs(h - 841.9) <= 1.0 for w, h in boxes),
              "boxes=" + str(boxes))
    texts = [page.extract_text() for page in reader.pages]
    rep.check("PDF-03 第 1 页渲染出正面内容（线索分级 / 线索状态）",
              "线索分级" in texts[0] and "线索状态" in texts[0],
              "chars=" + str(len(texts[0])))
    rep.check("PDF-04 第 2 页渲染出背面内容（报价审批 / 电子签）",
              "报价审批" in texts[1] and "电子签" in texts[1],
              "chars=" + str(len(texts[1])))
    pdf_hits = price_hits(NL.join(texts))
    rep.check("PDF-05 打印稿同样不含价格与折扣比例数字", not pdf_hits,
              "hits=" + str([h[1] for h in pdf_hits[:3]]))
    return rep.summary()


if __name__ == "__main__":
    raise SystemExit(main())
