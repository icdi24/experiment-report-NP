# 排版端到端流程

> 本文件是 experiment-report-v3 的**排版子流程**：在模板副本上完成填答后，用它做
> 图注/表注/小节标题/图片居中/正文缩进的规范化与双层校验。内容完整性与运行取证仍按
> SKILL.md 的「完成与核验」执行；四节骨架与副标题见
> [section-structure.md](section-structure.md)，排版硬规则与踩坑见
> [pitfalls.md](pitfalls.md)，字号与缩进规格见 [layout-spec.md](layout-spec.md)。

目标：把一份**已有图片与代码**的中文实验报告 / 课程报告，补全空缺文字与表格，
加图注表注，并规范化排版，且**不损坏原有内容**。

动手前确认操作对象是**副本**（`原始名-工作稿.docx`），教师原件保留不动。

## 阶段 0 — 勘察（只读）

```bash
PY=python                                  # 用隔离环境里的解释器
S=<本 skill 目录>/scripts                   # 例如 D:/实验报告skill/experiment-report-v2/scripts

# 段落模型：文本 + 字号 + 加粗 + 对齐 + 缩进 + 是否含图
$PY $S/docx_scan.py "D:/report.docx" > scan.tsv

# 只看图片段与标签段
$PY $S/docx_scan.py "D:/report.docx" --images
$PY $S/docx_scan.py "D:/report.docx" --only "文字说明"
```

先把结构摸清：大纲、表格数量、图片数量、空缺位置（`程序截图：` / `运行结果：` /
`文字说明：` 后面是否为空）。

**同时把截图内容看一遍**——图注必须按截图实际内容命名。从 `word/media/` 抽出图片
拼成 contact sheet 目视，比逐张看好得多：

```python
# 从 docx 里取图并拼图（Pillow）
import zipfile, math
from PIL import Image, ImageDraw, ImageFont
z = zipfile.ZipFile("D:/report.docx")
names = [n for n in z.namelist() if n.startswith("word/media/")]
# ...按网格 paste，并在每格左上角标注文件名，便于对号入座
```

同时读源码目录（如果报告配套有 `src/`）——补写的文字说明必须与真实代码一致，
不能凭空编造类名与方法名。

## 阶段 1 — 补内容（编辑器 SDK，插入）

用 `docx_insert.py`。**先 dry run 看顺序**，确认每个 `idx` 落在预期位置再执行。

```bash
# 1) 拿锚点坐标
$PY $S/docx_insert.py anchors "D:/report.docx" "文字说明：" "运行结果："
# 2) 拿图片坐标
$PY $S/docx_insert.py images  "D:/report.docx"
# 3) 写计划并干跑
$PY $S/docx_insert.py plan plan.json
# 4) 执行（脚本自动按 idx 降序）
$PY $S/docx_insert.py run  plan.json
```

计划里的两类操作：

* 图注：`{"after_image": <图片index>, "text": "图 3-14 xxx", ...}`
  —— 脚本会插到 `index + 1`，即图片正下方
* 补文字 / 补标签：`{"idx": <doc_find 的 begin>, "text": "...", ...}`

**补换行**（把粘在说明段末尾的「运行结果…」拆成独立段落）：
在粘连位置插一个空段落即可——`{"idx": <粘连位置>, "text": ""}`，
断点前的文本继承原段落属性，断点后成为新段落。

**补表格**：用 `doc_set_table_cells`，`cells: [{row, col, text}]`，
一次性写完整张表。表注另用插入操作放在表格上方。

**补小节骨架**：题面要求「程序截图 + 运行结果 + 文字说明」时，按
[section-structure.md](section-structure.md) 给每个小问插入四节标题，
并在分属不同类/文件的代码截图上方插入副标题。插入顺序（按 idx 降序执行）：

```
解题思路：  →  程序截图：  →  [副标题 → 图 → 图注]×N
          →  运行结果：  →  [图 → 图注]×N
          →  文字说明：  →  本节所有说明（按图号顺序）
```

说明文字不再跟在每张图下面，因此正文里不能写「上一图/下图」，必须写具体图号。

## 阶段 1.5 — 文风体检（只读）

补写文字按 [student-voice.md](student-voice.md) 写完后，先量化一遍再排版。
**顺序不能反**：文风改动会变行数，行数一变分页就变，先排版等于白排。

```bash
$PY $S/voice_check.py --src 工作稿.docx --out voice.md
# 退出 0 = 无红色项；1 = 有红色项（按报告里"最可疑的段落"改）；2 = 输入不足
```

9 项指标：句长 CV、虚词密度、段落长度 CV、段首重复率、AI 高频短语、
破折号/感叹号、个人声音占比、具体数字/标识符、模板套话开头。
脚本自动排除题干、图注、表注、四节标题、副标题与表格单元，只查补写文字。

> 中文并列排比无法可靠自动判定（"科学与技术系、软件工程系、人工智能系"是正当列举），
> 所以脚本只查**模板套话开头**这类硬信号；评价性三连排比靠人看。

## 阶段 2 — 规范排版（XML 直改，坐标无关）

复制一份起步规则文件再改：

```bash
cp <本 skill 目录>/assets/course-report.rules.json ./rules.json
# 改 match 里的 style_id / size_pt 以匹配本文档（先用 docx_scan.py 看真实值）
$PY $S/docx_format.py "D:/report.docx" --spec rules.json --dry-run
$PY $S/docx_format.py "D:/report.docx" --spec rules.json --out clean.docx
```

规则按**内容特征**匹配（正则 / 精确文本 / 样式 id / 当前字号 / 含图 / 空段），
不依赖坐标，因此可重复执行、幂等、不会误伤邻居。

**中文文档常见的"内容段"特征**：`pStyle` 为某个正文样式 id，且首个 run 的
`sz=21`（10.5pt）。用 `docx_scan.py` 先确认本文档的实际值，再写进 `match`。

**图片居中**必须单列一条规则，并放在规则表**最前**（规则按顺序取第一个命中）：

```json
{ "name": "figure-block",
  "match": { "has_image": true },
  "format": { "align": "center", "clear_indent": true } }
```

小节标题与副标题另需两条（副标题要带首行缩进，所以排在正文规则之前）：

```json
{ "name": "section-heading",
  "match": { "text_regex": "^(?:解题思路|程序截图|运行结果|文字说明)：$" },
  "format": { "size_pt": 12, "bold": true, "align": "left", "clear_indent": true } },
{ "name": "figure-subheading",
  "match": { "text_in": ["Item 抽象类：", "CourseTest 测试类："] },
  "format": { "size_pt": 10.5, "bold": true, "first_line_indent_chars": 2 } }
```

副标题文本随题目变化，`text_in` 写不下时改用 `text_regex`
（例如 `^(?!解题思路|程序截图|运行结果|文字说明).{1,20}：$`），
但要注意别把教师模板里原有的标签行也匹配进来。

## 阶段 2.5 — 版面微调（图注与图片同页）

XML 断言查不出分页，人工一页页数又容易漏。用 `tune_layout.py` 做闭环：

```bash
$PY $S/tune_layout.py --src 工作稿.docx --out 微调.docx --pdf tune.pdf \
    --shrink-json shrink.json --rounds 5
$PY $S/tune_layout.py --pdf tune.pdf --src 工作稿.docx --check-only   # 只检测
```

每轮：把 `shrink.json` 里的缩放系数应用到对应序号的图片（`wp:extent` 与 `a:ext`
同步缩放）→ 导出 PDF → 按页比对「PDF 图片对象数 == 行首 `图 X-Y` 的图注数」。
不相等就把下一页的第一张图缩小 5% 再重来（下限 0.85）。

只认**行首**的 `图 X-Y`：正文里「与图 2-13 拼在一起」这类引用不算，否则图注数虚增、
处处误报。页末标题孤行（页面最后一行是以「：`」结尾的短行）**只报告不自动改**——
自动方案是加大段前距，会在页面中间留下空白豁口，需要人工判断是否接受。

退出码：0 = 已收敛，1 = 轮次用尽仍有图注掉页。

## 阶段 3 — 校验（两层）

```bash
# XML 层断言
$PY $S/docx_verify.py clean.docx --spec rules.json --strict-stray
# 目视层：Word 导出 PDF → 逐页 PNG
#   powershell -ExecutionPolicy Bypass -File $S/docx2pdf.ps1 -Src clean.docx -Pdf clean.pdf
$PY $S/pdf2png.py clean.pdf pages/
```

XML 断言查：每条规则的段落数量与格式、`mc:Ignorable` 前缀完整性、
残留 `&#13;`、空 `w:rPr`。目视查：分页、图注位置、表格列宽、题干有没有被误改。

**必须看渲染结果。** 表格第一列变窄、题干三个字变大，XML 断言都发现不了。

## 阶段 3.5 — 降 AI 收口（可选，用户要求时）

调用本地 **aigc-shed** 技能（`~/.workbuddy/skills/aigcshed__skillhub`，
SKILL.md 的 name 为 `aigc-shed`）对补写文字做 AIGC 降重。保护清单见
[student-voice.md](student-voice.md) 末尾：英文标识符、数值、图号表号、
四节标题、副标题、题干与封面一律不动。

**改写完必须回到阶段 1.5、3、2.5 复检**：

```bash
$PY $S/voice_check.py --src 工作稿.docx --out voice.md
$PY $S/docx_verify.py 工作稿.docx --spec rules.json --strict-stray
$PY $S/tune_layout.py --pdf 工作稿.pdf --src 工作稿.docx --check-only
```

实测：39 页 53 图的报告里只加一句（+1 行）就让后面 3 页连锁换页、出现 2 处
图注跨页。不复检就是把调好的版面重新打乱。

## 阶段 4 — 落盘与复盘

* 写回前先备份（`doc_format.py --inplace` 会自动生成 `.bak`）
* 重新 `open_file` 刷新编辑器预览
* 记录：本次用到的样式 id、匹配正则、误伤与修复

## 交付前自查

- [ ] 每张图下面都有图注，编号连贯，内容描述准确
- [ ] **每页的图片数 == 该页的图注数**（`tune_layout.py --check-only` 退出 0）
- [ ] 独占一行的图片已居中，没有被套首行缩进
- [ ] 每个小问有四节标题（`解题思路：`/`程序截图：`/`运行结果：`/`文字说明：`），格式一致
- [ ] 多张代码截图上方有副标题，副标题文本与画面里的类/文件一致
- [ ] 说明文字集中在 `文字说明：` 下，正文里没有「上一图/下图」这类指代
- [ ] 页末标题孤行已知会用户，且没有为消除它留下大片空白
- [ ] 补写文字过了一遍 `voice_check.py`：句长有起伏、无 AI 高频短语、有个人声音
- [ ] 若跑过 aigc-shed：术语/数值/图号编号未被改写，且已复检 `tune_layout.py --check-only`
- [ ] 表注在表格上方，编号与正文引用一致
- [ ] `程序截图：`/`运行结果：`/`文字说明：` 三个标签格式统一
- [ ] 正文段落首行缩进 2 字符，题干**未**被改动
- [ ] 表格单元格没有被加缩进（第一列不换行）
- [ ] 补写的文字与真实代码/运行结果一致，没有杜撰的类名、输出值
- [ ] Word 能正常打开，PDF 分页正常
- [ ] 题目要求与代码不符之处（如题目说 3+9i，代码写 3+2i）**已向用户指出**，
      没有擅自替换用户的截图

## 一条重要纪律

如果发现**代码/截图与题目要求不符**，不要替用户改截图或改代码结果去"凑答案"。
把差异明确指出来（题目要什么、代码实际是什么、正确结果应该是多少），
由用户决定。这是唯一一处必须停下来问的地方。
