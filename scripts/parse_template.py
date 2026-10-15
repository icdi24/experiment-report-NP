# -*- coding: utf-8 -*-
"""
parse_template.py — 诊断/解析老师下发的实验报告模板。
把模板的「块结构」（段落 / 表格 / 表格内段落）按顺序打印出来，
并自动标记出每一道题的题面位置，方便后续组装。

用法：
  python parse_template.py --src template.docx [--out structure.txt]
"""
import argparse
import re
import sys

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

Q_RE = re.compile(r"^\s*[（(]\s*(\d+\.\d+)\s*[)）]")
PART_RE = re.compile(r"^\s*(Part\s*\d+)")


def iter_blocks(parent_el, doc):
    for child in parent_el.iterchildren():
        if child.tag == qn("w:p"):
            yield ("p", Paragraph(child, doc))
        elif child.tag == qn("w:tbl"):
            yield ("tbl", Table(child, doc))


def dump(path, out_path=None):
    doc = Document(path)
    lines = []
    lines.append(f"# 模板结构：{path}")
    lines.append(f"# 顶层段落/表格数：见下\n")

    bi = 0
    for kind, obj in iter_blocks(doc.element.body, doc):
        if kind == "p":
            t = obj.text.strip()
            if t:
                lines.append(f"[P#{bi}] {t[:160]}")
            bi += 1
        else:
            rows = len(obj.rows)
            lines.append(f"\n===== TABLE (rows={rows}) =====")
            for ri, row in enumerate(obj.rows):
                for ci, cell in enumerate(row.cells):
                    for pi, p in enumerate(cell.paragraphs):
                        t = p.text.strip()
                        if not t:
                            continue
                        tag = ""
                        m = Q_RE.match(t)
                        if m:
                            tag = f" <<== 题面 {m.group(1)}"
                        elif PART_RE.match(t):
                            tag = " <<== 大节"
                        lines.append(f"  [T#{ri}.{ci}.{pi}] {t[:150]}{tag}")
            lines.append("===== /TABLE =====\n")

    text = "\n".join(lines)
    if out_path:
        open(out_path, "w", encoding="utf-8").write(text)
        print("OK ->", out_path)
    else:
        sys.stdout.write(text)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", required=True)
    ap.add_argument("--out", default=None)
    a = ap.parse_args()
    dump(a.src, a.out)
