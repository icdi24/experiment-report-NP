# -*- coding: utf-8 -*-
"""排版链路隔离冒烟：造文档 → 复制副本 → docx_scan → docx_format → docx_verify。

验证的是「排版工具链在副本上跑通且原件不动」，不依赖任何真实报告，
也不需要编辑器 SDK / Word COM。用法：

    python scripts/smoke_format.py            # 用临时目录
    python scripts/smoke_format.py --work D:/tmp/smoke

退出码 0 表示通过；非零表示链路断了（依赖缺失或脚本被改坏）。
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile

from docx import Document
from docx.shared import Pt

HERE = os.path.dirname(os.path.abspath(__file__))

# 一份"模板"：题干 + 图注 + 正文（都用 10.5pt，模拟中文实验报告正文）
SPEC = {
    "defaults": {"base_pt": 10.5},
    "rules": [
        {
            "name": "figure-caption",
            "match": {"text_regex": "^图\\s*\\d+-\\d+"},
            "format": {"size_pt": 9, "bold": False, "align": "center", "clear_indent": True},
        },
        {
            "name": "body",
            "match": {"size_pt": 10.5},
            "format": {"first_line_indent_chars": 2},
        },
    ],
}


def build_template(path: str) -> None:
    d = Document()
    for text in ("（1.1）完成下列程序的编写并运行结果。",
                 "图 1-1 测试类的代码",
                 "本次实验通过……掌握了……"):
        p = d.add_paragraph(text)
        for r in p.runs:
            r.font.size = Pt(10.5)
    d.save(path)


def run(py: str, args: list) -> subprocess.CompletedProcess:
    r = subprocess.run([py] + args, capture_output=True, text=True, encoding="utf-8")
    print("$ %s -> %d" % (os.path.basename(args[0]), r.returncode))
    if r.stdout.strip():
        print(r.stdout.strip()[:800])
    if r.returncode != 0:
        print(r.stderr[-1500:])
    return r


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", help="工作目录，默认临时目录")
    a = ap.parse_args()

    work = a.work or tempfile.mkdtemp(prefix="er2-smoke-")
    os.makedirs(work, exist_ok=True)
    py = sys.executable
    scripts = HERE

    tpl = os.path.join(work, "template.docx")
    build_template(tpl)
    before = open(tpl, "rb").read()

    copy = os.path.join(work, "template-工作稿.docx")
    shutil.copy(tpl, copy)

    spec = os.path.join(work, "rules.json")
    with open(spec, "w", encoding="utf-8") as f:
        json.dump(SPEC, f, ensure_ascii=False, indent=2)

    steps = [
        [os.path.join(scripts, "docx_scan.py"), copy],
        [os.path.join(scripts, "docx_format.py"), copy, "--spec", spec, "--dry-run"],
        [os.path.join(scripts, "docx_format.py"), copy, "--spec", spec,
         "--out", os.path.join(work, "clean.docx")],
        [os.path.join(scripts, "docx_verify.py"), os.path.join(work, "clean.docx"),
         "--spec", spec, "--strict-stray"],
    ]
    for args in steps:
        if run(py, args).returncode != 0:
            print("SMOKE FAIL")
            return 1

    if open(tpl, "rb").read() != before:
        print("SMOKE FAIL: 原件被改动")
        return 1

    print("SMOKE OK ->", work)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
