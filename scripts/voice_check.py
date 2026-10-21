# -*- coding: utf-8 -*-
"""补写文字的"机器味"体检：让报告读起来像学生本人写的，而不是模型范文。

背景（见 references/student-voice.md）：
  实验报告最容易被老师一眼看穿的不是格式，而是**文风**——句长均匀、虚词密集、
  排比三连、通篇没有一句"我"。排版校验查不出这些，只能量化扫描。

做法：
  1. 从 docx（或 txt）里取出**补写的正文段落**（题干、图注、表注、标题、表格
     单元格一律排除，只体检我们自己写的说明/思路/感想）；
  2. 逐段 + 全文计算 9 项指标（句长 CV、虚词密度、AI 高频短语、句首重复、
     段落长度 CV、标点指纹、个人声音、具体性、排比三连）；
  3. 输出 markdown 报告，红黄绿三档；红色项让退出码为 1。

用法：
  python voice_check.py --src 工作稿.docx --out voice.md
  python voice_check.py --txt 段落.txt                 # 每行一段，便于单测
  python voice_check.py --src 报告.docx --json v.json  # 给管线消费

退出码：0 = 无红色项（或有黄项但可提交），1 = 存在红色项，2 = 参数/环境错误。
注意：本脚本**只读**，不改写任何文档；降 AI 改写交给 aigc-shed 技能（见 SKILL.md
「文风与降 AI 收口」），改写后必须重跑本脚本 + docx_verify.py + tune_layout.py。
"""
from __future__ import annotations

import argparse
import json
import os
import re
import statistics
import sys
import zipfile

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# ------------------------------------------------------------------ 阈值
# 阈值与 aigc-shed 的 8 维诊断同源，但按"课程实验报告"放宽：
# 报告里有大量类名/方法名/数字，句长天然短，CV 目标比论文低。
TH = {
    "sent_len_cv": (0.40, 0.30),     # (绿, 红) 越大越好
    "func_density": (95, 125),       # 每千字虚词数，越小越好
    "para_len_cv": (0.25, 0.15),     # 段落长度差异
    "first_word_repeat": (0.15, 0.3),  # 段首前 3 字相同的比例
    "ai_phrase": (0.0, 2.0),         # 每千字 AI 高频短语数
    "dash_density": (1.0, 3.0),      # 每千字破折号/感叹号
    "voice_missing": (0.20, 0.05),   # 含个人声音的段落占比（越大越好）
    "concrete": (3.0, 1.0),          # 每千字数字/标识符出现数（越大越好）
    "template_open": (0.05, 0.15),   # 模板套话开头的段落占比
}

AI_PHRASES = [
    "值得注意的是", "需要注意的是", "不容忽视", "综上所述", "总而言之", "总的来说",
    "首先", "其次", "再次", "最后，", "不仅.*?而且", "不仅.*?还",
    "体现了", "彰显了", "诠释了", "凸显了", "印证了", "充分说明", "充分体现",
    "进一步地", "进一步提升了", "有效地", "极大地", "显著地", "大幅度",
    "为.*?提供了有力支撑", "为.*?奠定了坚实基础", "具有重要的意义",
    "发挥了重要作用", "起到了关键作用", "深入浅出", "由此可见", "可以看出",
    "不难发现", "众所周知", "众所周知的是", "一言以蔽之", "总而言之",
    "一方面.*?另一方面", "与此同时", "在此基础上", "从某种意义上",
    "值得肯定的是", "需要强调的是", "不可否认", "归根结底", "简而言之",
]

FUNC_WORDS = "的了是在和与及其此该等就都也很还要会能"
VOICE_MARKS = ["我", "我们", "这次", "当时", "一开始", "说实话", "坦白",
               "没想到", "本来", "后来", "试了", "改了", "发现", "以为",
               "好在", "可惜", "看来", "算是"]

CONCRETE_RE = re.compile(r"\d+(?:\.\d+)?|[A-Za-z_][A-Za-z0-9_]*\s*\(")
SENT_SPLIT_RE = re.compile(r"[。！？；!?;]+")
DASH_RE = re.compile(r"[—～~!！]{1,}")
# 模板句首：AI 与"范文腔"最爱用的开头。中文并列排比没法可靠自动判定
# （"科学与技术系、软件工程系、人工智能系"是正当列举），所以只查这类硬信号。
TEMPLATE_OPEN = [
    "综上所述", "总而言之", "总的来说", "总结来说", "值得注意的是",
    "需要注意的是", "可以看出", "不难看出", "由此可见", "通过本次",
    "本文", "本实验旨在", "首先，", "其次，", "最后，", "一方面", "另一方面",
]


def w(tag: str) -> str:
    return "{%s}%s" % (W, tag)


# ------------------------------------------------------------------ 取段落


def paras_from_docx(path: str) -> list[str]:
    root = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
    out: list[str] = []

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


def paras_from_txt(path: str) -> list[str]:
    with open(path, encoding="utf-8") as f:
        return [ln.strip() for ln in f if ln.strip()]


SKIP_PATTERNS = [
    re.compile(r"^图\s*\d+-\d+"),                       # 图注
    re.compile(r"^表\s*\d+-\d+"),                       # 表注
    re.compile(r"^(?:解题思路|程序截图|运行结果|文字说明)：$"),  # 四节标题
    re.compile(r"^.{1,20}：$"),                          # 二级副标题
    re.compile(r"^\(?\d+[\.、）)]"),                     # 题号开头
    re.compile(r"^Part\s*\d", re.I),                    # Part 标题
    re.compile(r"（\s*\d+\s*分"),                        # 题干分值
    re.compile(r"在报告中附上|实验报告提交时间|教务部制"),   # 模板话术
]


def is_answer_para(t: str) -> bool:
    """只保留我们自己补写的说明性正文。"""
    t = t.strip()
    if len(t) < 40:                      # 太短多半是标签、表头或表格单元
        return False
    if not re.search(r"[。；！？]", t):   # 没有句读的多半是标题/表头
        return False
    for pat in SKIP_PATTERNS:
        if pat.search(t):
            return False
    return True


# ------------------------------------------------------------------ 指标


def sentences(t: str) -> list[str]:
    return [s for s in (x.strip() for x in SENT_SPLIT_RE.split(t)) if len(s) > 1]


def template_open_ratio(texts: list[str]) -> float:
    """以模板套话开头的段落占比。"""
    if not texts:
        return 0.0
    n = sum(1 for t in texts
            if any(t.lstrip().startswith(x) for x in TEMPLATE_OPEN))
    return n / len(texts)


def cv(values: list[float]) -> float:
    if len(values) < 2:
        return 0.0
    m = statistics.fmean(values)
    if m == 0:
        return 0.0
    return statistics.pstdev(values) / m


def scan(texts: list[str]) -> dict:
    joined = "\n".join(texts)
    n_char = max(len(re.sub(r"\s", "", joined)), 1)
    per_k = 1000.0 / n_char

    # 句长
    slens = [len(s) for t in texts for s in sentences(t)]
    sent_cv = cv([float(x) for x in slens]) if len(slens) >= 4 else 0.0

    # 虚词密度
    func = sum(joined.count(c) for c in FUNC_WORDS)
    func_d = func * per_k

    # AI 高频短语
    hits: list[tuple[str, int]] = []
    for p in AI_PHRASES:
        c = len(re.findall(p, joined))
        if c:
            hits.append((p, c))
    ai_total = sum(c for _, c in hits)

    # 段首重复
    heads = [re.sub(r"[，。、：；]", "", t.strip()[:3]) for t in texts if t.strip()]
    repeat = 0
    if len(heads) > 1:
        seen: dict[str, int] = {}
        for h in heads:
            seen[h] = seen.get(h, 0) + 1
        repeat = sum(v - 1 for v in seen.values() if v > 1) / len(heads)

    # 段落长度
    plen = [len(re.sub(r"\s", "", t)) for t in texts]
    para_cv = cv([float(x) for x in plen])

    dash = len(DASH_RE.findall(joined))
    tmpl = template_open_ratio(texts)

    voice_paras = sum(1 for t in texts if any(m in t for m in VOICE_MARKS))
    voice_ratio = voice_paras / max(len(texts), 1)

    concrete = len(CONCRETE_RE.findall(joined)) * per_k

    # 逐段"最像 AI"打分：AI 短语 + 排比 + 无个人声音 + 句长偏齐
    suspects = []
    for i, t in enumerate(texts):
        sl = [float(len(s)) for s in sentences(t)]
        score = 0.0
        for p in AI_PHRASES:
            score += 2.0 * len(re.findall(p, t))
        if any(t.lstrip().startswith(x) for x in TEMPLATE_OPEN):
            score += 1.5
        if not any(m in t for m in VOICE_MARKS):
            score += 0.5
        if len(sl) >= 3 and cv(sl) < 0.25:
            score += 1.0
        if score > 0:
            suspects.append({"score": round(score, 2), "text": t[:70]})
    suspects.sort(key=lambda x: -x["score"])

    return {
        "paras": len(texts),
        "chars": n_char,
        "sentences": len(slens),
        "metrics": {
            "sent_len_cv": round(sent_cv, 3),
            "func_density": round(func_d, 1),
            "para_len_cv": round(para_cv, 3),
            "first_word_repeat": round(repeat, 3),
            "ai_phrase": round(ai_total * per_k, 2),
            "dash_density": round(dash * per_k, 2),
            "voice_missing": round(voice_ratio, 3),
            "concrete": round(concrete, 2),
            "template_open": round(tmpl, 3),
        },
        "ai_hits": sorted(hits, key=lambda x: -x[1]),
        "suspects": suspects[:5],
    }


def grade(name: str, value: float) -> str:
    """绿 / 黄 / 红。higher_better 的指标用反向比较。"""
    green, red = TH[name]
    higher_better = name in ("sent_len_cv", "para_len_cv", "voice_missing", "concrete")
    if higher_better:
        if value >= green:
            return "绿"
        return "黄" if value >= red else "红"
    if value <= green:
        return "绿"
    return "黄" if value <= red else "红"


LABEL = {
    "sent_len_cv": "句长 CV（长句短句交错）",
    "func_density": "虚词密度（每千字）",
    "para_len_cv": "段落长度 CV",
    "first_word_repeat": "段首重复率",
    "ai_phrase": "AI 高频短语（每千字）",
    "dash_density": "破折号/感叹号（每千字）",
    "voice_missing": "含个人声音段落占比",
    "concrete": "具体数字/标识符（每千字）",
    "template_open": "模板套话开头占比",
}


def report(res: dict, src: str) -> str:
    m = res["metrics"]
    lines = ["# 文风体检报告\n", "\n对象：`%s`\n" % src]
    lines.append("\n补写段落 %d 段，共 %d 字，%d 句\n" %
                 (res["paras"], res["chars"], res["sentences"]))
    lines.append("\n| 指标 | 实测 | 目标 | 判定 |\n|---|---|---|---|\n")
    reds = []
    for k in ["sent_len_cv", "func_density", "para_len_cv", "first_word_repeat",
              "ai_phrase", "dash_density", "voice_missing", "concrete",
              "template_open"]:
        g = grade(k, m[k])
        if g == "红":
            reds.append(k)
        green, red = TH[k]
        higher = k in ("sent_len_cv", "para_len_cv", "voice_missing", "concrete")
        target = "≥ %.2f" % green if higher else "≤ %s" % green
        lines.append("| %s | %s | %s | %s |\n" % (LABEL[k], m[k], target, g))

    if res["ai_hits"]:
        lines.append("\n## AI 高频短语命中\n\n")
        lines.append("| 短语 | 次数 |\n|---|---|\n")
        for p, c in res["ai_hits"][:15]:
            lines.append("| %s | %d |\n" % (p, c))
    else:
        lines.append("\n## AI 高频短语命中\n\n无。\n")

    if res.get("suspects"):
        lines.append("\n## 最可疑的段落（优先改写）\n\n")
        lines.append("| 得分 | 开头 |\n|---|---|\n")
        for s in res["suspects"]:
            lines.append("| %s | %s… |\n" % (s["score"], s["text"].replace("|", "/")))

    lines.append("\n## 结论\n\n")
    lines.append("%s\n" % ("存在红色项，按 references/student-voice.md 改写后复检，"
                           "再交给 aigc-shed 收口" if reds else
                           "无红色项，可进入降 AI 收口阶段"))
    if reds:
        lines.append("\n红色项：" + "、".join(LABEL[k] for k in reds) + "\n")
    return "".join(lines)


def main() -> int:
    ap = argparse.ArgumentParser(description="补写文字的机器味体检（只读）")
    ap.add_argument("--src", help="要体检的 .docx")
    ap.add_argument("--txt", help="或：纯文本，每行一段")
    ap.add_argument("--out", help="写出 markdown 报告")
    ap.add_argument("--json", dest="json_out", help="写出 JSON 指标")
    ap.add_argument("--all-paras", action="store_true",
                    help="不过滤题干/图注，体检全文（不推荐）")
    ap.add_argument("--quiet", action="store_true", help="只输出退出码")
    args = ap.parse_args()

    if not args.src and not args.txt:
        print("需要 --src 或 --txt", file=sys.stderr)
        return 2
    try:
        raw = paras_from_docx(args.src) if args.src else paras_from_txt(args.txt)
    except (OSError, KeyError, etree.XMLSyntaxError) as exc:
        print("读取失败：%s" % exc, file=sys.stderr)
        return 2

    texts = raw if args.all_paras else [t for t in raw if is_answer_para(t)]
    if len(texts) < 3:
        print("可体检的补写段落不足 3 段（%d），跳过" % len(texts), file=sys.stderr)
        return 2

    res = scan(texts)
    md = report(res, args.src or args.txt)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(md)
    if args.json_out:
        with open(args.json_out, "w", encoding="utf-8") as f:
            json.dump(res, f, ensure_ascii=False, indent=2)
    if not args.quiet:
        print(md)

    reds = [k for k in res["metrics"] if grade(k, res["metrics"][k]) == "红"]
    return 1 if reds else 0


if __name__ == "__main__":
    sys.exit(main())
