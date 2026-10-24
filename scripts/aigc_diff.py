# -*- coding: utf-8 -*-
"""降 AI 前后对比：8 维指标 + 保护清单校验。

用法：
  python aigc_diff.py --before 旧稿.docx --after 新稿.docx
  python aigc_diff.py --before content_pre_aigc.py --after content.py   # 直接比内容模块

输出：8 维指标对比表 + 保护清单（标识符/数字/图表号）差异。
退出码：0 = 保护清单通过；1 = 保护清单有差异；2 = 参数错误。
"""
from __future__ import annotations

import argparse
import ast
import importlib.util
import os
import re
import statistics
import sys

HERE = os.path.dirname(os.path.abspath(__file__))

# ---------------------------------------------------------------- 指标词表
FUNC_WORDS = "的了是在和与及其此该等就都也很还要会能于把被对从到为"
CONJ = ["首先", "其次", "再次", "最后", "此外", "另外", "同时", "况且",
        "因此", "所以", "于是", "从而", "进而", "接着", "然后", "总之",
        "一方面", "另一方面", "综上"]
VAGUE = ["很多", "较多", "一些", "若干", "不少", "大量", "各种", "某些",
         "较为", "一定", "基本", "大概", "差不多", "相对", "一定程度上",
         "诸多", "一系列", "某种"]
TEMPLATE_OPEN = ["综上所述", "总而言之", "总的来说", "总结来说", "值得注意的是",
                 "需要注意的是", "可以看出", "不难看出", "由此可见", "通过本次",
                 "本文", "本实验旨在", "首先，", "其次，", "最后，", "一方面",
                 "另一方面", "可以说", "毫无疑问"]
VOICE_MARKS = ["我", "我们", "这次", "当时", "一开始", "说实话", "坦白",
               "没想到", "本来", "后来", "试了", "改了", "发现", "以为",
               "好在", "可惜", "看来", "算是", "印象最深", "回头看"]
SYNONYM_GROUPS = [
    ["方法", "策略", "方案", "技术", "手段", "途径"],
    ["算法", "逻辑", "思路"],
    ["测试", "试验", "检验", "验证"],
    ["输出", "打印", "显示"],
    ["错误", "异常", "问题", "bug"],
]
PATTERNS = {
    "C1 过度强调意义": ["具有重要意义", "发挥了关键作用", "不可忽视", "标志着",
                        "奠定了", "提供了重要支撑", "扮演着", "深刻影响"],
    "C2 虚假深度分析": ["充分彰显", "生动体现", "完美诠释", "深刻反映",
                         "系统揭示", "全面展现", "集中凸显", "充分体现"],
    "C3 四字格堆砌": ["日新月异", "突飞猛进", "与时俱进", "前所未有",
                       "举足轻重", "毋庸置疑", "源远流长", "博大精深"],
    "C4 否定式排比": ["不仅是", "不只是", "不是.*而是", "与其说",
                       "不仅仅", "更是一种"],
    "C7 空洞正面结尾": ["未来可期", "前景广阔", "意义深远", "开启新篇章",
                        "值得期待", "任重道远"],
    "C8 模糊归因": ["有学者指出", "研究表明", "业内专家", "相关文献",
                     "有关研究", "权威数据", "调查显示"],
    "C9 模板化挑战章节": ["仍面临诸多挑战", "未来需要进一步研究", "有待进一步",
                          "仍需进一步", "还有诸多不足"],
    "C11 句首模板": TEMPLATE_OPEN,
}
IDENT = re.compile(r"[A-Za-z_][A-Za-z0-9_]*")
NUM = re.compile(r"\d+(?:\.\d+)?%?")
FIGREF = re.compile(r"[图表]\s*\d+-\d+")
SENT_SPLIT = re.compile(r"[。！？；!?;]+")
TRIPLE = re.compile(r"([^，。；、（）()\s]{2,6})[、，]([^，。；、（）()\s]{2,6})[、，]([^，。；、（）()\s]{2,6})")
# 表格里填的答案值（NO）不是标识符
TABLE_VALUE = {"NO"}


def cv(values):
    if len(values) < 2:
        return 0.0
    m = statistics.fmean(values)
    return statistics.pstdev(values) / m if m else 0.0


# ---------------------------------------------------------------- 取文本
def from_docx(path):
    import zipfile
    from lxml import etree
    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    def w(tag):
        return "{%s}%s" % (W, tag)

    root = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
    out = []

    def walk(el):
        for child in el:
            if child.tag == w("p"):
                out.append("".join(t.text or "" for t in child.iter(w("t"))))
            elif child.tag == w("tbl"):
                for tr in child.findall(w("tr")):
                    for tc in tr.findall(w("tc")):
                        walk(tc)

    walk(root.find(w("body")))
    return out


def from_module(path):
    spec = importlib.util.spec_from_file_location("m_" + os.path.basename(path)[:-3], path)
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    out = []
    for idx in sorted(m.QTEXT):
        out.extend(m.QTEXT[idx])
    for fig in sorted(m.FIG):
        out.extend(m.FIG[fig][1])
    out.extend(m.TABLE_EXPL)
    out.extend(m.EXTRA)
    return out


def is_answer(t):
    t = t.strip()
    if len(t) < 40:
        return False
    if not re.search(r"[。；！？]", t):
        return False
    skip = [r"^图\s*\d+-\d+", r"^表\s*\d+-\d+",
            r"^(?:解题思路|程序截图|运行结果|文字说明)：$", r"^.{1,20}：$",
            r"^\(?\d+[\.、）)]", r"^Part\s*\d", r"（\s*\d+\s*分",
            r"在报告中附上|实验报告提交时间|教务部制"]
    return not any(re.search(p, t) for p in skip)


# ---------------------------------------------------------------- 诊断
def diagnose(texts):
    joined = "".join(texts)
    n = max(len(re.sub(r"\s", "", joined)), 1)
    per_k = 1000.0 / n
    slens = [len(s) for t in texts for s in SENT_SPLIT.split(t) if len(s.strip()) > 1]
    func = sum(joined.count(c) for c in FUNC_WORDS)
    vague = sum(len(re.findall(v, t)) for t in texts for v in VAGUE)
    conj = sum(len(re.findall(c, t)) for t in texts for c in CONJ)
    heads = [re.sub(r"[，。、：；]", "", t.strip()[:3]) for t in texts if t.strip()]
    repeat = 0
    if len(heads) > 1:
        seen = {}
        for h in heads:
            seen[h] = seen.get(h, 0) + 1
        repeat = sum(v - 1 for v in seen.values() if v > 1) / len(heads)
    voice = sum(1 for t in texts if any(m in t for m in VOICE_MARKS))
    tmpl = sum(1 for t in texts if any(t.lstrip().startswith(x) for x in TEMPLATE_OPEN))
    # AI 模式
    pat_hits = {}
    for name, pats in PATTERNS.items():
        c = sum(len(re.findall(p, t)) for t in texts for p in pats)
        if c:
            pat_hits[name] = c
    c5 = 0
    for t in texts:
        for m in TRIPLE.finditer(t):
            L = [len(m.group(i)) for i in (1, 2, 3)]
            if max(L) - min(L) <= 1 and not re.search(r"[A-Za-z0-9()]", m.group(0)):
                c5 += 1
    if c5:
        pat_hits["C5 三连排比"] = c5
    c6 = sum(1 for t in texts
              for g in SYNONYM_GROUPS if len([w for w in g if w in t]) >= 3)
    if c6:
        pat_hits["C6 同义反复"] = c6
    c12 = sum(1 for t in texts if sum(len(re.findall(c, t)) for c in CONJ) >= 2)
    if c12:
        pat_hits["C12 连词链条"] = c12
    return {
        "paras": len(texts),
        "chars": n,
        "sentences": len(slens),
        "sent_len_cv": round(cv([float(x) for x in slens]), 3),
        "func_density": round(func * per_k, 1),
        "vague": vague,
        "conj_per_200": round(conj * 200.0 / n, 2),
        "first_word_repeat": round(repeat, 3),
        "voice_ratio": round(voice / max(len(texts), 1), 3),
        "template_open_ratio": round(tmpl / max(len(texts), 1), 3),
        "pattern_total": sum(pat_hits.values()),
        "pattern_detail": pat_hits,
    }


def guard(before, after):
    """保护清单：标识符 / 数字 / 图表号 必须一致。"""
    problems = []
    if len(before) != len(after):
        problems.append("段落数变化：%d -> %d" % (len(before), len(after)))
    for i, (a, b) in enumerate(zip(before, after)):
        ia = [x for x in IDENT.findall(a) if x not in TABLE_VALUE]
        ib = [x for x in IDENT.findall(b) if x not in TABLE_VALUE]
        if ia != ib:
            problems.append("段%d 标识符变化：丢失 %s / 新增 %s" % (
                i, sorted(set(ia) - set(ib)), sorted(set(ib) - set(ia))))
        na, nb = NUM.findall(a), NUM.findall(b)
        if na != nb:
            problems.append("段%d 数字变化：丢失 %s / 新增 %s" % (
                i, sorted(set(na) - set(nb)), sorted(set(nb) - set(na))))
        fa, fb = FIGREF.findall(a), FIGREF.findall(b)
        if fa != fb:
            problems.append("段%d 图表号变化：%s -> %s" % (i, fa, fb))
    return problems


def main():
    ap = argparse.ArgumentParser(description="降 AI 前后对比（只读）")
    ap.add_argument("--before", required=True)
    ap.add_argument("--after", required=True)
    ap.add_argument("--out", help="写出 markdown 报告")
    args = ap.parse_args()

    for p in (args.before, args.after):
        if not os.path.exists(p):
            print("文件不存在：%s" % p, file=sys.stderr)
            return 2
    try:
        if args.before.endswith(".py"):
            b = from_module(args.before)
            a = from_module(args.after)
        else:
            b = [t for t in from_docx(args.before) if is_answer(t)]
            a = [t for t in from_docx(args.after) if is_answer(t)]
    except Exception as exc:  # noqa: BLE001
        print("读取失败：%s" % exc, file=sys.stderr)
        return 2

    db, da = diagnose(b), diagnose(a)
    problems = guard(b, a)

    L = ["# 降 AI 前后对比\n\n"]
    L.append("| 指标 | 改写前 | 改写后 | 判定 |\n|---|---|---|---|\n")
    rows = [
        ("句长 CV", "sent_len_cv", "≥ 0.50", "higher"),
        ("虚词密度 /千字", "func_density", "≤ 90", "lower"),
        ("模糊量化词", "vague", "= 0", "lower"),
        ("连词数 /200字", "conj_per_200", "< 2", "lower"),
        ("段首重复率", "first_word_repeat", "≤ 0.15", "lower"),
        ("模板套话开头占比", "template_open_ratio", "≤ 0.05", "lower"),
        ("个人声音占比", "voice_ratio", "≥ 0.20", "higher"),
        ("AI 模式命中总数", "pattern_total", "= 0", "lower"),
    ]
    for label, key, target, direction in rows:
        x, y = db[key], da[key]
        if direction == "higher":
            ok = y >= float(target.split()[1])
        else:
            ok = y <= float(target.split()[1])
        L.append("| %s | %s | %s | %s |\n" % (label, x, y, "OK" if ok else "未达标"))
    L.append("\n段落 %d → %d，字数 %d → %d，句数 %d → %d\n" %
             (db["paras"], da["paras"], db["chars"], da["chars"],
              db["sentences"], da["sentences"]))

    L.append("\n## AI 模式明细\n\n")
    keys = sorted(set(db["pattern_detail"]) | set(da["pattern_detail"]))
    if keys:
        L.append("| 模式 | 改写前 | 改写后 |\n|---|---|---|\n")
        for k in keys:
            L.append("| %s | %d | %d |\n" % (k, db["pattern_detail"].get(k, 0),
                                             da["pattern_detail"].get(k, 0)))
    else:
        L.append("无。\n")

    L.append("\n## 保护清单校验\n\n")
    if problems:
        L.append("**失败 %d 处**\n\n" % len(problems))
        for p in problems:
            L.append("- %s\n" % p)
    else:
        L.append("通过：段落数、英文标识符、数字、图表号全部一致。\n")

    md = "".join(L)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(md)
    print(md)
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
