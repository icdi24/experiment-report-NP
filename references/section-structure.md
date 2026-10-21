# 小节结构与层级（v3）

> 适用场景：题面反复出现「在报告中附上**程序截图**、**运行结果截图**和**详细的文字说明**」。
> 只把截图顺序堆进答题区，读者分不清哪张图属于哪道题、哪段文字解释哪张图。
> 本文件规定**每个小问固定四节**的骨架、截图上方的二级副标题、图片居中和
> 「图注必须与图片同页」的处理手段（含自动微调脚本）。
> 字号与缩进规格见 [layout-spec.md](layout-spec.md)，端到端流程见
> [formatting-workflow.md](formatting-workflow.md)，分页相关的坑见
> [pitfalls.md](pitfalls.md)。

## 1. 四节骨架

每个小问（含子项）按固定顺序分四节，标题文本带全角冒号：

| 顺序 | 标题 | 放什么 |
|---|---|---|
| 1 | `解题思路：` | 思路、关键 API / 数据结构、为什么这么设计 |
| 2 | `程序截图：` | 源码截图（多张时按类/文件顺序） |
| 3 | `运行结果：` | 控制台/输出截图 |
| 4 | `文字说明：` | **本节所有图**的说明，按图号顺序集中排列 |

- 规格：12pt（小四）加粗、左对齐、无缩进、**段前 10 磅**（`w:spacing w:before="200"`）。
- 某一节确实没有内容就不写该标题（不要留一个空的加粗标题占行）。
- 四节标题是**同一层**，不要再往上加「一、二、三」级编号，避免和教师模板的题号打架。

## 2. 二级副标题（截图上方）

同一节里有多张截图、且分属不同类 / 文件时，在每张**代码截图**上方加一行副标题：

- 规格：**10.5pt（五号）加粗**、首行缩进 2 字符、左对齐。
- 文本：`类名或文件名 + ：`，例如 `Item 抽象类：`、`MenSingle 子类：`、`MixedDouble 子类：`、
  `Main 主程序：`、`CourseTest 测试类：`、`Computable 接口：`。
- 只给**源码截图**加；运行结果截图通常不加（图注已经写了「XX 的运行结果」）。
- 一张截图对应一个副标题；连续两张属于同一个类时不重复加。

副标题让「程序截图：」这一节内部的层次也清晰：节标题 → 副标题 → 图 → 图注。

## 3. 图片段落一律居中

独占一行的图片段落必须居中，且**清掉原有的 `w:ind`**
（教师模板常给正文段落带首行缩进，图片继承后就不在版心中间）：

```json
{ "name": "figure-block",
  "match": { "has_image": true },
  "format": { "align": "center", "clear_indent": true } }
```

这条规则要放在规则表**最前面**：`docx_format.py` 按顺序取第一个命中的规则，
若先命中后面的正文规则，图片段落会被套上首行缩进。

## 4. 说明文字集中到本节末尾

v2 的做法是「每张图下面紧跟一段说明」，四节结构下会让「程序截图：」和
「运行结果：」被说明文字切碎。v3 改为：

- 图后只留**图注**（一行，9pt 居中）；
- 说明文字按图号顺序全部放到本节 `文字说明：` 下面；
- 因为说明不再紧贴图片，正文里**禁止写「上一图」「下图」「上图」**，
  一律写具体图号：「与图 2-13 拼在一起才是同一次完整运行」。

## 5. 图注必须与图片同页

图注被挤到下一页是最容易被教师一眼看出的版面缺陷。三层手段：

### 5.1 XML 层：keepNext + 断链空段

- 图片段落：`w:keepNext`（与下段同页）
- 图注段落：9pt 居中，也带 `w:keepNext`
- 图注之后**必须插一个 1pt 空段**掐断链：

```xml
<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>
<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr></w:p>
```

**为什么必须断链**：如果「图→注→说明→图→注→说明…」整节都带 keepNext，
Word 会把它当成一条不可断开的长链，一旦放不下就把**整块**推到下一页，
上一页留下三分之一到半页空白——比图注掉页更难看。断链后每一组
「图 + 图注」各自成链，可以逐组分页。

### 5.2 版面层：缩小图片

`wp:extent` 与 `a:ext` 的 `cx` / `cy` **同步乘以同一系数**即可保持纵横比。
经验值：先缩到 0.9，不要低于 0.85（再小就看不清代码）。

### 5.3 表格层：给表格让出空间

答题区表格（尤其 6×6 这类填空矩阵）本身跨页时：
加宽 `w:tblW` 到版心宽度、单元格字号降到 9pt、行高设固定值
（`w:trHeight w:valRule="exact"`），通常就能整张落在一页内。

## 6. 关键限制：单元格里 Word 不执行分页控制

教师模板常用「一个 1×1（或 1×N）表格」当作答题区。在这种**跨页单元格**里：

- `w:keepNext`（与下段同页）**不生效**
- `w:keepLines`（段中不分页）**不生效**
- `w:pageBreakBefore` 和 `<w:br w:type="page"/>` **不生效**

对照测试结论：正文级（body 直接子段落）的 keepNext 正常生效，
放进表格单元格后完全失效。所以「图注紧跟图片」在单元格里**只能靠留空间**，
不能靠属性保证。

优先级：

1. 缩小该组图片（5.2）
2. 压缩表格 / 让上一节的内容少占一行（5.3）
3. 给落在页底的标题加**段前距**，把它整行推到下一页顶部
   ——代价是上一页出现一段空白，**只在空白 < 40 磅时采用**
4. 都不划算就保留「页末标题」，并在交付说明里告诉用户

## 7. 自动微调脚本

`scripts/tune_layout.py` 把「导出 PDF → 检测 → 微调 → 重建」做成闭环：

```bash
$PY $S/tune_layout.py --src 工作稿.docx --pdf tune.pdf \
    --shrink-json shrink.json --rounds 5
```

每轮做两件检测：

1. **图片与图注是否同页**：按页统计 PDF 图片对象数与匹配 `^图\s*\d+-\d+` 的
   图注数，两者不等即为失败；
2. **页末标题孤行**：页面最后一行是四节标题或以「：`」结尾的短行（副标题）。

第 1 类会自动把该图缩小 5% 后重来（下限 0.85）；第 2 类**只报告不自动改**
——自动方案（加大段前距）会留下空白豁口，需要人工权衡。

脚本只改 `word/document.xml`（lxml，其余 zip 条目原样复制），
输出写到新的 `--out`，不动输入文件。

## 8. 常用 XML 片段（lxml）

```python
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
def w(t): return "{%s}%s" % (W, t)

def pPr(p):
    ppr = p.find(w("pPr"))
    if ppr is None:
        ppr = etree.Element(w("pPr")); p.insert(0, ppr)
    return ppr

def keep_next(p):                      # 与下段同页（仅正文级段落有效）
    ppr = pPr(p)
    if ppr.find(w("keepNext")) is None:
        ppr.insert(0, etree.Element(w("keepNext")))

def center(p, clear_indent=True):      # 图片/图注居中
    ppr = pPr(p)
    jc = ppr.find(w("jc"))
    if jc is None:
        jc = etree.SubElement(ppr, w("jc"))
    jc.set(w("val"), "center")
    if clear_indent:
        ind = ppr.find(w("ind"))
        if ind is not None:
            ppr.remove(ind)

def space_before_pt(p, pt):            # 段前距：12pt 标题给 10，推页时给 60~90
    ppr = pPr(p)
    sp = ppr.find(w("spacing"))
    if sp is None:
        sp = etree.SubElement(ppr, w("spacing"))
    sp.set(w("before"), str(int(pt * 20)))   # 半磅

def scale_extent(p, factor):            # 缩放图片，wp:extent 与 a:ext 必须同步改
    for node in p.iter():
        if node.tag.split("}")[-1] in ("extent", "ext"):
            for a in ("cx", "cy"):
                v = node.get(a)
                if v and v.isdigit():
                    node.set(a, str(int(int(v) * factor)))

def spacer_1pt():                       # 断链空段：掐断 keepNext 长链
    p = etree.Element(w("p"))
    ppr = etree.SubElement(p, w("pPr"))
    sp = etree.SubElement(ppr, w("spacing"))
    sp.set(w("before"), "0"); sp.set(w("after"), "0")
    sp.set(w("line"), "20"); sp.set(w("lineRule"), "exact")
    rpr = etree.SubElement(ppr, w("rPr"))
    for tag in ("sz", "szCs"):
        e = etree.SubElement(rpr, w(tag)); e.set(w("val"), "2")
    return p
```

写回时只替换 `word/document.xml`，其余 zip 条目原样复制（见 `pitfalls.md` 第 2 条）。

## 9. 配套校验规则

`rules.json` 里至少要含这几条（顺序即优先级，具体在前）：

| 规则名 | 匹配 | 格式 |
|---|---|---|
| `figure-block` | `has_image: true` | `align: center`, `clear_indent` |
| `figure-caption` | `^图\s*\d+-\d+` | 9pt、居中、清缩进 |
| `table-caption` | `^表\s*\d+-\d+` | 9pt、**加粗**、居中、清缩进 |
| `section-heading` | `^(?:解题思路\|程序截图\|运行结果\|文字说明)：$` | 12pt、加粗、左对齐、清缩进 |
| `figure-subheading` | 各副标题文本（用 `text_in`，或 `：$: 结尾且非四节标题` 的正则） | 10.5pt、加粗、**首行缩进 2 字符** |
| `body-inserted` | 本文档正文的 `style_id` / `size_pt` | 10.5pt、两端对齐、首行缩进 2 字符 |

写完跑 `docx_verify.py --spec rules.json --strict-stray`，退出码必须为 0；
再用 PDF 逐页核对「每页图片数 == 该页图注数」。
