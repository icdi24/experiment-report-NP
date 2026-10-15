# -*- coding: utf-8 -*-
"""
build_report.py — 把解答内容填进老师下发的模板，输出可提交的 docx。

输入：
  --template  老师下发的 docx（正文表格里已有题面）
  --content   解答内容 JSON
  --out       输出 docx

content JSON 结构：
{
  "cover": {"报告人": "示例学生", "学号": "0000000000", "班级": "03", ...},   # 可选，覆盖封面文字
  "answers": {
    "3.2": {
      "text": ["第一段说明", "第二段说明"],
      "images": [{"path": "shot/cone_code.png", "caption": "图3-2-1 Cone 类源代码", "width": 5.5}]
    }
  },
  "extra": {"text": ["感想第一段"], "images": []}   # 填到"其他（例如感想、建议等等）"
}

插入规则：每道题的内容插在该题「题面段落」之后、下一题题面之前。
"""
import argparse
import json
import os
import re

from docx import Document  # noqa
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from docx.table import Table
from docx.text.paragraph import Paragraph

Q_RE = re.compile(r"^\s*[（(]\s*(\d+\.\d+)\s*[)）]")
Q3_RE = re.compile(r"^\s*[（(]\s*([1-9])\s*[)）]")   # Part 3 用 (1)~(4) 编号
EXTRA_MARK = "其他（例如感想"


# ---------- 底层工具 ----------
def _set_run_font(run, cjk="宋体", ascii_font="Times New Roman", size=10.5, bold=False):
    run.font.size = Pt(size)
    run.font.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn("w:ascii"), ascii_font)
    rFonts.set(qn("w:hAnsi"), ascii_font)
    rFonts.set(qn("w:eastAsia"), cjk)


def _first_line_indent(para, chars=200):
    pPr = para._p.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    ind.set(qn("w:firstLineChars"), str(chars))
    ind.set(qn("w:firstLine"), str(int(chars * 2.1)))


def _center(para):
    pPr = para._p.get_or_add_pPr()
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "center")
    pPr.append(jc)


def _detach_and_place(doc, ref_el, build_fn):
    """在文档末尾造一个段落，配置好后摘下来插到 ref_el 之后。返回新元素。"""
    tmp = doc.add_paragraph()
    build_fn(tmp)
    el = tmp._p
    el.getparent().remove(el)
    ref_el.addnext(el)
    return el


def _add_text_para(doc, ref_el, text, size=10.5, indent=True, bold=False):
    def build(p):
        run = p.add_run(text)
        _set_run_font(run, size=size, bold=bold)
        if indent:
            _first_line_indent(p)
    return _detach_and_place(doc, ref_el, build)


def _add_image_para(doc, ref_el, img_path, width_in=5.5, max_height_in=9.0):
    from PIL import Image
    with Image.open(img_path) as img:
        w, h = img.size
    ratio = h / w
    width = width_in
    if width * ratio > max_height_in:
        width = max_height_in / ratio

    def build(p):
        run = p.add_run()
        run.add_picture(img_path, width=Inches(width))
        _center(p)
        p.paragraph_format.keep_with_next = True
    el = _detach_and_place(doc, ref_el, build)
    return el


def _add_caption(doc, ref_el, caption):
    # 长表格中 Word 可能忽略跨段落的 keep_with_next。
    # 图片与题注放在同一段落，再禁止段内分页，避免题注掉到下一页。
    p = Paragraph(ref_el, doc)
    p.add_run().add_break()
    run = p.add_run(caption)
    _set_run_font(run, size=9, cjk="宋体")
    _center(p)
    p.paragraph_format.keep_together = True
    p.paragraph_format.keep_with_next = False
    return ref_el


def _image_explanation(img):
    value = img.get("explanation", [])
    if isinstance(value, str):
        value = [value]
    if not isinstance(value, list) or any(not isinstance(t, str) or not t.strip() for t in value):
        raise ValueError("图片 explanation 必须为非空文本或非空段落列表")
    return value


def _add_figure(doc, cur, img):
    paragraphs = _image_explanation(img)
    cur = _add_image_para(doc, cur, img["path"], img.get("width", 5.5),
                          max_height_in=7.5 if paragraphs else 9.0)
    if img.get("caption"):
        cur = _add_caption(doc, cur, img["caption"])
    p = Paragraph(cur, doc)
    for text in paragraphs:
        p.add_run().add_break()
        run = p.add_run(text)
        _set_run_font(run, size=10.5)
    if paragraphs:
        p.alignment = 0
    p.paragraph_format.keep_together = True
    p.paragraph_format.keep_with_next = False
    return cur


# ---------- 封面替换 ----------
def replace_in_paragraph(p, old, new):
    if old not in p.text:
        return False
    # 尝试单 run 替换
    for r in p.runs:
        if old in r.text:
            r.text = r.text.replace(old, new)
            return True
    # 跨 run：合并到第一个 run
    if p.runs:
        full = p.text.replace(old, new)
        for r in p.runs[1:]:
            r.text = ""
        p.runs[0].text = full
        return True
    return False


COVER_KEYS = ["课程名称", "实验项目名称", "学院", "专业", "指导教师", "报告人", "学号",
              "班级", "实验时间", "实验报告提交时间"]


def _set_paragraph_text(p, text):
    """把段落文本整体替换，尽量保留首个 run 的格式。"""
    if p.runs:
        p.runs[0].text = text
        for r in p.runs[1:]:
            r.text = ""
    else:
        p.add_run(text)


def _fill_line(text, values):
    """按 '字段：值' 填充一行；值域到「下一个字段」或行尾，因此空值也能填。"""
    new = text
    changed = False
    for k, v in values.items():
        m = re.search(re.escape(k) + r"[：:]", new)
        if not m:
            continue
        vs = m.end()
        ve = len(new)
        for k2 in COVER_KEYS:                      # 值域终点 = 最近的下一个字段
            for sep in ("：", ":"):
                i = new.find(k2 + sep, vs)
                if i != -1 and i < ve:
                    ve = i
        if new[vs:ve].strip() == str(v):            # 已经是目标值，跳过
            continue
        tail = "    " if ve < len(new) else ""      # 多字段同行时补个间隔
        new = new[:vs] + str(v) + tail + new[ve:]
        changed = True
    return new, changed


def apply_cover(doc, cover: dict):
    hits = 0

    def handle(p):
        nonlocal hits
        t = p.text
        if not any((k + "：") in t or (k + ":") in t for k in COVER_KEYS):
            return
        new, ch = _fill_line(t, cover)
        if ch:
            _set_paragraph_text(p, new)
            hits += 1

    for p in doc.paragraphs:
        handle(p)
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    handle(p)
    return hits


# ---------- 表格填充 ----------
def iter_all_tables(parent_el, doc):
    """递归产出文档里所有表格（含嵌套表格）。"""
    for child in parent_el.iterchildren():
        if child.tag == qn("w:tbl"):
            t = Table(child, doc)
            yield t
            for row in t.rows:
                for c in row.cells:
                    yield from iter_all_tables(c._tc, doc)


def _set_cell_text(cell, text):
    p = cell.paragraphs[0]
    if p.runs:
        for r in p.runs[1:]:
            r.text = ""
        p.runs[0].text = text
    else:
        run = p.add_run(text)
        _set_run_font(run, size=10.5)
    _center(p)


def fill_tables(doc, specs, scope_el=None):
    """按 spec 往表格单元格写值（用于填空题的表格）。
    spec = {"locate": "能唯一确定表格的单元格文本", "start_row": 1, "start_col": 1,
            "matrix": [["NO", "", ...], ...]}   空串表示该格不填。
    scope_el：只在该元素范围内找表格（默认全文），用于避开「要求区」里的同名表格。
    """
    all_tables = list(iter_all_tables(scope_el if scope_el is not None else doc.element.body, doc))
    for spec in specs:
        locate = spec["locate"]
        matches = [t for t in all_tables if any(locate in c.text for row in t.rows for c in row.cells)]
        occurrence = spec.get("occurrence")
        if not matches or (len(matches) != 1 and occurrence is None):
            raise ValueError(f"表格定位不唯一或不存在：{locate}，匹配 {len(matches)} 张")
        index = (occurrence or 1) - 1
        if index < 0 or index >= len(matches):
            raise ValueError(f"表格 occurrence 越界：{locate}")
        target = matches[index]
        sr, sc = spec.get("start_row", 1), spec.get("start_col", 1)
        n = 0
        for i, rowvals in enumerate(spec["matrix"]):
            for j, v in enumerate(rowvals):
                if v in (None, ""):
                    continue
                if not (0 <= sr+i < len(target.rows) and 0 <= sc+j < len(target.columns)):
                    raise ValueError(f"单元格越界 r{sr+i} c{sc+j}")
                _set_cell_text(target.cell(sr + i, sc + j), str(v))
                n += 1
        print(f"表格「{locate}」填入 {n} 个单元格")


# ---------- 主流程 ----------
def find_body_table(doc):
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                if EXTRA_MARK in cell.text:
                    return tbl, cell
    raise SystemExit("找不到正文表格（未发现『其他（例如感想』标记）。请先用 parse_template.py 检查模板。")


def build(template, content, out):
    doc = Document(template)
    with open(content, encoding="utf-8") as stream:
        data = json.load(stream)
    if doc.core_properties.identifier == "experiment-report:generated":
        raise ValueError("输入是已生成报告，请用空白模板重建，避免重复填答")

    if data.get("cover"):
        n = apply_cover(doc, data["cover"])
        print(f"封面字段替换 {n} 处")

    body = data.get("body")
    if body and body.get("kind") == "document":
        scope_el = doc.element.body
        paras = doc.paragraphs
    elif body and "table_index" in body:
        cell = doc.tables[body["table_index"]].cell(body.get("row", 0), body.get("col", 0))
        scope_el, paras = cell._tc, cell.paragraphs
    else:
        tbl, cell = find_body_table(doc)
        scope_el, paras = cell._tc, cell.paragraphs

    def locate_paragraph(spec):
        matches = [p for p in scope_el.iter(qn("w:p"))
                   if Paragraph(p, doc).text.strip() == spec["after"].strip()]
        occurrence = spec.get("occurrence")
        if not matches or (len(matches) != 1 and occurrence is None):
            raise ValueError(f"段落定位不唯一或不存在：{spec['after']}")
        index = (occurrence or 1) - 1
        if not 0 <= index < len(matches):
            raise ValueError("段落 occurrence 越界")
        return matches[index]

    # Automatic numbering is scoped to the selected blank answer area.
    anchor = {}
    extra_el = None
    part_number = None
    current = None
    for p in paras:
        t = p.text.strip()
        if EXTRA_MARK in t:
            extra_el = p._p
            current = None
            part_number = None
            continue
        part = re.match(r"^Part\s*(\d+)", t, re.I)
        if part:
            part_number = part.group(1)
            current = None
            continue
        if t.startswith(("报告写作", "说明：", "说明:", "++++")):
            current = None
            part_number = None
            continue
        numbered = Q_RE.match(t)
        simple = Q3_RE.match(t) if part_number else None
        if numbered:
            current = numbered.group(1)
        elif simple:
            current = part_number + "." + simple.group(1)
        if current and t:
            anchor[current] = p._p
    answers = data.get("answers", {})
    if not answers:
        raise ValueError("answers 不能为空")
    for qid, payload in answers.items():
        if payload.get("anchor"):
            anchor[qid] = locate_paragraph(payload["anchor"])
        if not payload.get("text") and not payload.get("images"):
            raise ValueError(f"题目 {qid} 未提供答案")
    if data.get("extra", {}).get("anchor"):
        extra_el = locate_paragraph(data["extra"]["anchor"])
    if data.get("extra") and extra_el is None:
        raise ValueError("缺少感想填写位置，请提供 extra.anchor")
    if data.get("require_all", True) and set(anchor) - set(answers):
        raise ValueError("缺少答案：" + ", ".join(sorted(set(anchor) - set(answers))))
    missing = set(answers) - set(anchor)
    if missing:
        raise ValueError("模板缺少题号：" + ", ".join(sorted(missing)))
    for payload in list(answers.values()) + [data.get("extra", {})]:
        for img in payload.get("images", []):
            if not os.path.isfile(img["path"]):
                raise FileNotFoundError(img["path"])
            explanation = _image_explanation(img)
            if data.get("require_image_explanations", False) and not explanation:
                raise ValueError(f"图片缺少文字说明：{img.get('caption', img['path'])}")
    inserted = []
    for qid, payload in answers.items():
        if qid not in anchor:
            print(f"!! 模板里找不到题号 {qid}，跳过")
            continue
        cur = anchor[qid]
        for txt in payload.get("text", []):
            cur = _add_text_para(doc, cur, txt)
        for img in payload.get("images", []):
            if not os.path.exists(img["path"]):
                print(f"!! 图片不存在：{img['path']}")
                continue
            cur = _add_figure(doc, cur, img)
        inserted.append(qid)

    if data.get("extra") and extra_el is not None:
        cur = extra_el
        for txt in data["extra"].get("text", []):
            cur = _add_text_para(doc, cur, txt)
        for img in data["extra"].get("images", []):
            if os.path.exists(img["path"]):
                cur = _add_figure(doc, cur, img)

    if data.get("tables"):
        fill_tables(doc, data["tables"], scope_el=scope_el)

    doc.core_properties.identifier = "experiment-report:generated"
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    doc.save(out)
    print(f"OK -> {out}")
    print("已填题号：" + ", ".join(inserted))


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", required=True)
    ap.add_argument("--content", required=True)
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    build(a.template, a.content, a.out)
