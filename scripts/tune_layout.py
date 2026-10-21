# -*- coding: utf-8 -*-
"""版面微调闭环：让每张图的图注都和图片落在同一页。

背景（见 references/section-structure.md 第 5、6 节）：
  教师模板常把答题区做成一个大表格，Word 在**跨页单元格里不执行** keepNext /
  keepLines / 分页符，所以「图注紧跟图片」没法靠属性保证，只能靠留空间。

做法（每轮）：
  1. 读 --src，把 shrink.json 里的缩放系数应用到对应序号的图片（wp:extent 与
     a:ext 同步缩放，保持纵横比），写到 --out（输入文件不动）；
  2. 用 scripts/docx2pdf.ps1 把 --out 导出成 --pdf；
  3. 按页统计 PDF 里的图片对象数与图注数：
       - 两者不等  -> 图注被挤到下一页，把那张图缩小 5% 后重来
       - 页末一行是标题/副标题（以「：」结尾的短行） -> 只报告，不自动改
         （自动方案是加大段前距，会在页面中间留下空白豁口，需人工权衡）

用法：
  python tune_layout.py --src 工作稿.docx --out 微调.docx --pdf tune.pdf \
      --shrink-json shrink.json --rounds 5
  python tune_layout.py --pdf tune.pdf --check-only      # 只检测已有 PDF

退出码：0 = 无问题（或已收敛），1 = 轮次用尽仍有「图注掉页」问题，
       2 = 参数/环境错误。标题孤行只报告，不影响退出码。
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

CAPTION_RE = re.compile(r"图\s*\d+-\d+")
DEFAULT_MIN_SCALE = 0.85
SHRINK_STEP = 0.95


def w(tag: str) -> str:
    return "{%s}%s" % (W, tag)


def die(msg: str, code: int = 2):
    print("ERROR: " + msg, file=sys.stderr)
    raise SystemExit(code)


# --------------------------------------------------------------------------
# docx 侧：定位图片段落并缩放
# --------------------------------------------------------------------------
def load_tree(path: str):
    from lxml import etree

    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml")
    return etree.fromstring(xml)


def image_paragraphs(root):
    """按文档顺序返回含图片的段落（含表格单元格内的段落）。"""
    out = []
    for p in root.iter(w("p")):
        if any(n.tag in (w("drawing"), w("pict")) for n in p.iter()):
            out.append(p)
    return out


def caption_owner(root):
    """返回 {图注文本(去空格): 图片序号(1 起)}。图注紧跟在图片段之后。"""
    owners = {}
    ordinal = 0
    for p in root.iter(w("p")):
        if any(n.tag in (w("drawing"), w("pict")) for n in p.iter()):
            ordinal += 1
            continue
        text = "".join(t.text or "" for t in p.iter(w("t")))
        m = CAPTION_RE.search(text)
        if m and ordinal:
            owners[m.group(0).replace(" ", "")] = ordinal
    return owners


def scale_paragraph(p, factor: float) -> int:
    """同步缩放 wp:extent 与 a:ext 的 cx / cy，返回改动的属性个数。"""
    n = 0
    for node in p.iter():
        if node.tag.split("}")[-1] in ("extent", "ext"):
            for attr in ("cx", "cy"):
                v = node.get(attr)
                if v and v.isdigit():
                    node.set(attr, str(int(int(v) * factor)))
                    n += 1
    return n


def apply_shrink(src: str, out: str, shrink: dict) -> int:
    """把 shrink {图片序号: 系数} 应用到 src，写到 out，返回实际缩放的图片数。"""
    from lxml import etree

    if not shrink:
        shutil.copyfile(src, out)
        return 0
    root = load_tree(src)
    imgs = image_paragraphs(root)
    done = 0
    for ordinal, factor in shrink.items():
        idx = int(ordinal) - 1
        if idx < 0 or idx >= len(imgs):
            print("   ! 图片序号 %s 越界（共 %d 张），跳过" % (ordinal, len(imgs)))
            continue
        if abs(float(factor) - 1.0) < 1e-6:
            continue
        if scale_paragraph(imgs[idx], float(factor)) >= 2:
            done += 1
    body = etree.tostring(root, xml_declaration=True, encoding="UTF-8",
                          standalone=True)
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(out, "w",
                                                      zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = body if item.filename == "word/document.xml" else zin.read(item.filename)
            zout.writestr(item, data)
    return done


# --------------------------------------------------------------------------
# PDF 侧：按页检测
# --------------------------------------------------------------------------
def norm(s: str) -> str:
    return s.replace(" ", "").replace("\r", "").replace("\n", "")


def page_lines(page, tol: float = 3.0):
    """按基线把页面字符聚成行，返回 [(文本, [left, right, top]), ...]。

    同一个 run 里混排中英文时各字符的基线会差 1~2pt，用固定分桶会把一行切碎，
    所以按「与本行首字符的基线差 <= tol」判断是否同一行。
    """
    tp = page.get_textpage()
    txt = tp.get_text_range()
    rows, cur, base, box = [], [], None, None
    for i in range(tp.count_chars()):
        ch = txt[i]
        if ch in "\r\n":
            continue
        l, b, r, t = tp.get_charbox(i)
        if base is None or abs(b - base) <= tol:
            cur.append(ch)
            if base is None:
                base = b
            box = [min(box[0], l), max(box[1], r), max(box[2], t)] if box else [l, r, t]
        else:
            rows.append(("".join(cur), box))
            cur, base, box = [ch], b, [l, r, t]
    if cur:
        rows.append(("".join(cur), box))
    return rows


def analyse(pdf_path: str, owners: dict, heading_max_len: int = 24):
    """返回 (页数, 问题列表)。

    问题类型：
      caption —— 本页图片对象数 != 图注数（图注掉到别页），target=下页首张图的序号
      heading —— 本页最后一行是标题/副标题（以「：」结尾的短行），只报告

    图注只认「行首」的 图 X-Y：正文里的「与图 2-13 拼在一起」这类引用不能算，
    否则图注数会被虚增，误判成图片与图注不在同一页。
    """
    import pypdfium2 as pdfium

    pdf = pdfium.PdfDocument(pdf_path)
    per_page = []
    for i in range(len(pdf)):
        page = pdf[i]
        imgs = [o for o in page.get_objects() if o.type == 3]
        lines = [t.strip() for t, _ in page_lines(page) if t.strip()]
        caps = [CAPTION_RE.match(s).group(0).replace(" ", "")
                for s in lines if CAPTION_RE.match(s)]
        per_page.append({
            "page": i + 1,
            "imgs": len(imgs),
            "caps": caps,
            "last": lines[-1] if lines else "",
        })

    issues = []
    for k, pp in enumerate(per_page):
        nxt = per_page[k + 1]["caps"] if k + 1 < len(per_page) else []
        target = owners.get(nxt[0]) if nxt else None
        if pp["imgs"] != len(pp["caps"]):
            issues.append({"page": pp["page"], "kind": "caption",
                           "imgs": pp["imgs"], "caps": len(pp["caps"]),
                           "target": target})
        elif (pp["last"].endswith("：")
              and 3 <= len(pp["last"]) <= heading_max_len):
            issues.append({"page": pp["page"], "kind": "heading",
                           "text": pp["last"], "target": target})
    return len(pdf), issues


def export_pdf(ps1: str, src: str, pdf: str):
    if not os.path.exists(ps1):
        die("找不到导出脚本：%s" % ps1)
    # PowerShell 在中文 Windows 上按 GBK 输出，必须容忍解码错误而不是让它抛异常
    r = subprocess.run(
        ["powershell", "-ExecutionPolicy", "Bypass", "-File", ps1,
         "-Src", os.path.abspath(src), "-Pdf", os.path.abspath(pdf)],
        capture_output=True, text=True, encoding="utf-8", errors="replace")
    out = (r.stdout or "") + (r.stderr or "")
    if "PDF OK" not in out:
        print(out)
        die("Word 导出 PDF 失败")
    return out.strip().splitlines()[-1]


# --------------------------------------------------------------------------
def main() -> int:
    ap = argparse.ArgumentParser(description="图注与图片同页的版面微调闭环")
    ap.add_argument("--src", help="输入 docx（不会被修改）")
    ap.add_argument("--out", help="输出 docx；缺省为 <src 去扩展名>-tuned.docx")
    ap.add_argument("--pdf", required=True, help="导出的 PDF（用于按页检测）")
    ap.add_argument("--shrink-json", help="缩放系数存档；缺省与 --pdf 同目录")
    ap.add_argument("--ps1", help="docx2pdf.ps1 路径；缺省取本脚本同目录")
    ap.add_argument("--rounds", type=int, default=5, help="最大轮次（默认 5）")
    ap.add_argument("--min-scale", type=float, default=DEFAULT_MIN_SCALE,
                    help="缩放下限（默认 0.85）")
    ap.add_argument("--check-only", action="store_true",
                    help="只检测已有 --pdf，不重建也不缩放")
    args = ap.parse_args()

    here = os.path.dirname(os.path.abspath(__file__))
    ps1 = args.ps1 or os.path.join(here, "docx2pdf.ps1")
    pdf = os.path.abspath(args.pdf)
    shrink_path = args.shrink_json or os.path.join(
        os.path.dirname(pdf) or ".", "shrink.json")

    if args.check_only:
        if not os.path.exists(pdf):
            die("找不到 PDF：%s" % pdf)
        pages, issues = analyse(pdf, load_owners(args.src) if args.src else {})
        print("check-only: %d 页，%d 处问题" % (pages, len(issues)))
        for it in issues:
            print("   ", it)
        return 0

    if not args.src or not os.path.exists(args.src):
        die("需要 --src 指向存在的 docx")
    src = os.path.abspath(args.src)
    out = os.path.abspath(args.out or (os.path.splitext(src)[0] + "-tuned.docx"))

    shrink = {}
    if os.path.exists(shrink_path):
        shrink = {int(k): float(v) for k, v in
                  json.load(open(shrink_path, encoding="utf-8")).items()}

    owners = caption_owner(load_tree(src))
    if not owners:
        print("! 没在文档里找到任何图注（正则 %s），只做图片数检测"
              % CAPTION_RE.pattern)

    remaining = 0
    for rnd in range(1, args.rounds + 1):
        json.dump({str(k): round(v, 4) for k, v in shrink.items()},
                  open(shrink_path, "w", encoding="utf-8"), ensure_ascii=False)
        applied = apply_shrink(src, out, shrink)
        info = export_pdf(ps1, out, pdf)
        pages, issues = analyse(pdf, owners)
        print("round %d: %s | %d 页，%d 处问题" % (rnd, info, pages, len(issues)))
        for it in issues:
            print("   ", it)
        bad = [it for it in issues if it["kind"] == "caption"]
        if not bad:
            print("无「图注掉页」问题，收敛。（标题孤行 %d 处，需人工权衡）"
                  % (len(issues) - len(bad)))
            return 0
        for it in bad:
            target = it.get("target")
            if target is None:
                print("    ! 第 %d 页无法定位目标图片，跳过" % it["page"])
                continue
            cur = shrink.get(target, 1.0)
            if cur <= args.min_scale:
                print("    ! 图 %d 已缩到 %.2f（下限 %.2f），不再缩"
                      % (target, cur, args.min_scale))
                continue
            shrink[target] = round(cur * SHRINK_STEP, 4)
            print("    shrink fig %d -> %.3f (p%d)" % (target, shrink[target], it["page"]))
        remaining = len(bad)

    json.dump({str(k): round(v, 4) for k, v in shrink.items()},
              open(shrink_path, "w", encoding="utf-8"), ensure_ascii=False)
    print("轮次用尽，仍有 %d 处「图注掉页」；缩放记录：%s" % (remaining, shrink_path))
    return 1


def load_owners(path: str) -> dict:
    return caption_owner(load_tree(path))


if __name__ == "__main__":
    raise SystemExit(main())
