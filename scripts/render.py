# -*- coding: utf-8 -*-
"""
render.py — 实验报告截图渲染器
把源码渲染成 IDE 风格代码图，把终端/程序输出渲染成控制台图。
不依赖真实 IDE / 真实屏幕，纯离屏生成。

用法：
  python render.py code    --src Cone.java --out cone.png [--title "Cone.java"] [--lang java] [--theme dark] [--scale 2]
  python render.py console --in out.txt --out run.png --title "Run: Cone" [--theme dark]
  python render.py text    --content "任意文本" --out t.png --title "标题"
"""
import argparse
import os
import sys

from PIL import Image, ImageDraw, ImageFont
from pygments import lex
from pygments.lexers import get_lexer_by_name
from pygments.token import Token

# ---- 字体探测（Windows / macOS / Linux 都试一遍）----
def _first_existing(paths, default=None):
    for p in paths:
        if os.path.exists(p):
            return p
    return default

FONT_ASCII = _first_existing([
    r"C:\Windows\Fonts\consola.ttf",
    "/System/Library/Fonts/Menlo.ttc",
    "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf",
], "mono")
FONT_ASCII_BD = _first_existing([
    r"C:\Windows\Fonts\consolab.ttf",
    "/System/Library/Fonts/Menlo.ttc",
    "/usr/share/fonts/truetype/dejavu/DejaVuSansMono-Bold.ttf",
], FONT_ASCII)
FONT_CJK = _first_existing([
    r"C:\Windows\Fonts\msyh.ttc",
    "/System/Library/Fonts/PingFang.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
], FONT_ASCII)

THEMES = {
    "dark": {
        "bg": (43, 43, 43), "gutter": (49, 51, 53), "gutter_fg": (96, 99, 102),
        "fg": (169, 183, 198), "bar": (60, 63, 65), "bar_fg": (187, 187, 187),
        "console_bg": (30, 30, 30), "console_fg": (187, 187, 187),
        "tok": {
            Token.Comment: (128, 128, 128),
            Token.Keyword: (204, 120, 50),
            Token.Keyword.Type: (204, 120, 50),
            Token.Name.Function: (255, 198, 109),
            Token.Name.Class: (169, 183, 198),
            Token.Literal.String: (106, 135, 89),
            Token.Literal.Number: (104, 151, 187),
            Token.Operator: (169, 183, 198),
            Token.Punctuation: (169, 183, 198),
        },
    },
    "light": {
        "bg": (255, 255, 255), "gutter": (240, 242, 245), "gutter_fg": (140, 145, 150),
        "fg": (36, 41, 46), "bar": (232, 235, 238), "bar_fg": (60, 63, 65),
        "console_bg": (250, 250, 250), "console_fg": (36, 41, 46),
        "tok": {
            Token.Comment: (106, 115, 125),
            Token.Keyword: (215, 58, 73),
            Token.Keyword.Type: (215, 58, 73),
            Token.Name.Function: (111, 66, 193),
            Token.Name.Class: (111, 66, 193),
            Token.Literal.String: (3, 47, 98),
            Token.Literal.Number: (0, 92, 197),
            Token.Operator: (215, 58, 73),
            Token.Punctuation: (36, 41, 46),
        },
    },
}


def _is_cjk(ch):
    o = ord(ch)
    return (0x2E80 <= o <= 0x9FFF) or (0xF900 <= o <= 0xFAFF) or (0xFF00 <= o <= 0xFFEF) or (0x3000 <= o <= 0x303F)


def _tok_color(theme, tok):
    while tok is not Token:
        if tok in theme["tok"]:
            return theme["tok"][tok]
        tok = tok.parent
    return theme["fg"]


def _split_lines(tokens):
    """把 pygments 的 token 流按行切开，保留每行的 token 列表。"""
    out, cur = [], []
    for t, v in tokens:
        parts = v.split("\n")
        for i, p in enumerate(parts):
            if i > 0:
                out.append(cur)
                cur = []
            if p:
                cur.append((t, p))
    out.append(cur)
    return out


def render_code(src_text, out_path, title=None, lang="text", theme_name="dark",
                font_size=26, pad=28, scale=2, max_cols=None):
    theme = THEMES[theme_name]
    code = src_text.replace("\t", "    ").rstrip("\n")
    lexer = get_lexer_by_name(lang, stripnl=False)
    line_toks = _split_lines(lex(code, lexer))

    fs = font_size * scale
    lh = int(fs * 1.55)
    f_ascii = ImageFont.truetype(FONT_ASCII, fs)
    f_cjk = ImageFont.truetype(FONT_CJK, fs)
    ch_w = f_ascii.getlength("M")

    n_digits = len(str(max(len(line_toks), 1)))
    gutter_w = int(ch_w * (n_digits + 2.4)) + 12

    max_px = 0
    for lt in line_toks:
        w = 0
        for t, s in lt:
            for ch in s:
                w += ch_w if not _is_cjk(ch) else f_cjk.getlength(ch)
        max_px = max(max_px, w)

    topbar = int(lh * 1.6) if title else 0
    width = int(gutter_w + max_px + pad * 2)
    height = int(topbar + pad + lh * len(line_toks) + pad)

    img = Image.new("RGB", (width, height), theme["bg"])
    d = ImageDraw.Draw(img)
    d.rectangle([0, 0, gutter_w, height], fill=theme["gutter"])
    if title:
        d.rectangle([0, 0, width, topbar - 6], fill=theme["bar"])
        d.text((16, topbar * 0.2), title,
               font=ImageFont.truetype(FONT_CJK, int(fs * 0.62)), fill=theme["bar_fg"])

    y = topbar + pad
    for idx, lt in enumerate(line_toks, 1):
        num = str(idx)
        d.text((gutter_w - 14 - f_ascii.getlength(num), y), num, font=f_ascii, fill=theme["gutter_fg"])
        x = gutter_w + pad
        for t, s in lt:
            col = _tok_color(theme, t)
            bold = t in Token.Keyword or t in Token.Keyword.Type
            fnt = ImageFont.truetype(FONT_ASCII_BD if bold else FONT_ASCII, fs)
            for ch in s:
                if _is_cjk(ch):
                    d.text((x, y), ch, font=f_cjk, fill=col)
                    x += f_cjk.getlength(ch)
                else:
                    d.text((x, y), ch, font=fnt, fill=col)
                    x += ch_w
        y += lh
    img.save(out_path)
    return out_path, (width, height)


def render_console(text, out_path, title=None, theme_name="dark",
                   font_size=26, pad=24, scale=2, max_cols=118):
    theme = THEMES[theme_name]
    fs = font_size * scale
    lh = int(fs * 1.5)
    f = ImageFont.truetype(FONT_ASCII, fs)
    fc = ImageFont.truetype(FONT_CJK, fs)
    ch_w = f.getlength("M")

    raw_lines = text.replace("\t", "    ").rstrip("\n").split("\n") or [""]
    # 软换行：过长的行折断，避免图片无限宽
    lines = []
    for ln in raw_lines:
        if not ln:
            lines.append("")
            continue
        cur, w = "", 0
        for ch in ln:
            cw = ch_w if not _is_cjk(ch) else fc.getlength(ch)
            if w + cw > ch_w * max_cols:
                lines.append(cur)
                cur, w = "", 0
            cur += ch
            w += cw
        lines.append(cur)

    max_px = 0
    for ln in lines:
        w = sum(ch_w if not _is_cjk(c) else fc.getlength(c) for c in ln)
        max_px = max(max_px, w)

    topbar = int(lh * 1.5) if title else 0
    width = int(max_px + pad * 2 + 24)
    height = int(topbar + pad + lh * len(lines) + pad)

    img = Image.new("RGB", (width, height), theme["console_bg"])
    d = ImageDraw.Draw(img)
    if title:
        d.rectangle([0, 0, width, topbar - 4], fill=theme["bar"])
        d.text((16, topbar * 0.2), title,
               font=ImageFont.truetype(FONT_CJK, int(fs * 0.6)), fill=theme["bar_fg"])
    y = topbar + pad
    for ln in lines:
        x = pad
        for c in ln:
            if _is_cjk(c):
                d.text((x, y), c, font=fc, fill=theme["console_fg"])
                x += fc.getlength(c)
            else:
                d.text((x, y), c, font=f, fill=theme["console_fg"])
                x += ch_w
        y += lh
    img.save(out_path)
    return out_path, (width, height)


LANG_BY_EXT = {
    "java": "java", "c": "c", "h": "c", "cpp": "cpp", "cc": "cpp", "cxx": "cpp",
    "py": "python", "go": "go", "js": "javascript", "ts": "typescript",
    "rs": "rust", "cs": "csharp", "kt": "kotlin", "sql": "sql", "sh": "bash",
}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("mode", choices=["code", "console", "text"])
    ap.add_argument("--src", help="源码文件路径 (code)")
    ap.add_argument("--in", dest="infile", help="输入文本文件 (console)")
    ap.add_argument("--content", help="直接给文本 (text)")
    ap.add_argument("--out", required=True)
    ap.add_argument("--title", default=None)
    ap.add_argument("--lang", default=None)
    ap.add_argument("--theme", default="dark", choices=["dark", "light"])
    ap.add_argument("--scale", type=int, default=2)
    ap.add_argument("--font-size", type=int, default=26)
    a = ap.parse_args()

    if a.mode == "code":
        text = open(a.src, encoding="utf-8").read()
        lang = a.lang or LANG_BY_EXT.get(a.src.rsplit(".", 1)[-1].lower(), "text")
        title = a.title if a.title is not None else os.path.basename(a.src)
        p, size = render_code(text, a.out, title, lang, a.theme, a.font_size, scale=a.scale)
    elif a.mode == "console":
        try:
            text = open(a.infile, encoding="utf-8").read()
        except UnicodeDecodeError:
            text = open(a.infile, encoding="gbk", errors="replace").read()
        p, size = render_console(text, a.out, a.title, a.theme, a.font_size, scale=a.scale)
    else:
        p, size = render_console(a.content, a.out, a.title, a.theme, a.font_size, scale=a.scale)

    print(f"OK {p} {size[0]}x{size[1]}")


if __name__ == "__main__":
    main()
