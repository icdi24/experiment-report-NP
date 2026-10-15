# -*- coding: utf-8 -*-
"""
shots.py — 一键产出某题的「代码图 + 运行结果图」。

代码图会按行数自动分块（默认每块不超过 max_lines 行），避免出现又瘦又高的长图
在 Word 里缩得看不清或跨页断裂。分块尽量均衡，并在标题里标注 (i/n)。

用法：
  python shots.py --files a.java b.java --outdir shot --prefix p1_1 --title "1.1 源代码" \
                  --run out/p1_1.txt --run-title "1.1 运行结果" [--max-lines 38] [--lang java]
"""
import argparse
import importlib.util
import os
import sys

_HERE = os.path.dirname(os.path.abspath(__file__))
_spec = importlib.util.spec_from_file_location("render", os.path.join(_HERE, "render.py"))
render = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(render)


def balanced_chunks(lines, max_lines):
    n = max(1, (len(lines) + max_lines - 1) // max_lines)
    size = (len(lines) + n - 1) // n
    return [lines[i:i + size] for i in range(0, len(lines), size)]


def make_code_shots(files, outdir, prefix, title, max_lines=38, lang="java"):
    buf = []
    for f in files:
        if len(files) > 1:
            buf.append(f"// ==================== {os.path.basename(f)} ====================")
        buf.extend(open(f, encoding="utf-8").read().rstrip("\n").split("\n"))
        buf.append("")
    chunks = balanced_chunks(buf, max_lines)
    outs = []
    for i, ch in enumerate(chunks, 1):
        name = f"{prefix}_code_{i}.png" if len(chunks) > 1 else f"{prefix}_code.png"
        t = f"{title}  ({i}/{len(chunks)})" if len(chunks) > 1 else title
        p = os.path.join(outdir, name)
        render.render_code("\n".join(ch), p, title=t, lang=lang)
        outs.append(os.path.abspath(p))
    return outs


def make_run_shot(out_txt, outdir, prefix, title, max_lines=18):
    try:
        text = open(out_txt, encoding="utf-8").read()
    except UnicodeDecodeError:
        text = open(out_txt, encoding="gbk", errors="replace").read()
    lines = text.rstrip("\n").split("\n")
    if len(lines) > max_lines:                      # 输出太长同样分块，避免瘦高条
        chunks = balanced_chunks(lines, max_lines)
        outs = []
        for i, ch in enumerate(chunks, 1):
            p = os.path.join(outdir, f"{prefix}_run_{i}.png")
            render.render_console("\n".join(ch), p, title=f"{title}  ({i}/{len(chunks)})")
            outs.append(os.path.abspath(p))
        return outs
    p = os.path.join(outdir, f"{prefix}_run.png")
    render.render_console(text, p, title=title)
    return [os.path.abspath(p)]


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--files", nargs="+", required=True)
    ap.add_argument("--outdir", required=True)
    ap.add_argument("--prefix", required=True)
    ap.add_argument("--title", default="源代码")
    ap.add_argument("--run", default=None)
    ap.add_argument("--run-title", default=None)
    ap.add_argument("--max-lines", type=int, default=38)
    ap.add_argument("--lang", default=None)
    a = ap.parse_args()

    os.makedirs(a.outdir, exist_ok=True)
    lang = a.lang or render.LANG_BY_EXT.get(a.files[0].rsplit(".", 1)[-1].lower(), "text")
    outs = make_code_shots(a.files, a.outdir, a.prefix, a.title, a.max_lines, lang)
    if a.run:
        outs += make_run_shot(a.run, a.outdir, a.prefix, a.run_title or f"Run: {a.title}")
    for o in outs:
        print("SHOT", o)
