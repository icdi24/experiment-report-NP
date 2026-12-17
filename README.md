# Experiment Report Skill v3（NP 版）

> 本副本以 `experiment-report-v3-NP` 为技能名安装在 `~/.workbuddy/skills/experiment-report-v3-NP`，
> 已在 `references/subject-templates/Java程序设计/` 放入课程实验2的题面模板作为 Java 科目版式参考。

用于按教师题面与模板完成、修订、排版和核验实验报告的共享技能：包含Word填答、真实代码运行、日志排版、中文排版规范化（**分节小标题/截图副标题/图片居中**/图注/表注/首行缩进/字号/分段）与双层校验，以及隔离回归脚本。支持Java、Python、C/C++、Go及NLP/机器学习报告流程。默认在用户模板的副本上作答。图片分工：主要代码截图由用户提供（不打开IDE现场截图），程序运行结果、实验数据等可复现画面由技能真实运行后截图生成并如实标明。不会代为提交作业，也不能编造实测数据或操作截图。

v2 在 v1 基础上融合了中文教学文档的排版整理能力（原 `doc-sorting`）：插入走编辑器 SDK、格式一律走 lxml 直改 `word/document.xml`、规则按内容匹配而非字符偏移、PDF→PNG 逐页目视核验。

**v3 新增**：针对「附上程序截图、运行结果截图和详细的文字说明」这类题面的**小节结构规范**（每个小问四节 + 截图二级副标题 + 图片居中 + 说明集中到本节末尾），以及「图注必须与图片同页」的自动化处理（`tune_layout.py`）和为 Word 导出加的确定性重排（`docx2pdf.ps1` 先 `Repaginate`）。

**v3.1 新增**：文风与降 AI 收口。
- `references/student-voice.md`：补写文字按"学生本人写的"来写——有主语、长句短句交错、按做事顺序、承认取舍、带具体数值；禁用 AI 套话；三条底线（不编造经历、不润色掉术语与数值、不抒情夸大）。
- `scripts/voice_check.py`：只读文风体检，9 项指标（句长 CV、虚词密度、段落长度 CV、段首重复率、AI 高频短语、标点指纹、个人声音占比、具体数字、模板套话开头），自动排除题干/图注/表注/标题/表格单元，输出"最可疑的段落"排序。
- 收口阶段调用本地 **aigc-shed** 技能降 AIGC，并给出保护清单与"改写后必须复检 `aigc_diff.py` + `voice_check.py` + `docx_verify.py` + `tune_layout.py --check-only`"的要求（改文字会连锁换页）。

**v3.2 新增**：降 AI 的工程化做法（在 39 页 53 图的 Java 实验报告上实测通过，改写后页数与图注同页关系完全不变）。
- `scripts/aigc_diff.py`：降 AI 前后对比 + **保护清单双向校验**——段落数、英文标识符、数字、图表号既不能丢也不能多（多一个 `public` 同样算错）。可直接比对两个 `content.py` 内容模块，退出码 0 = 通过。
- 批量改写用 **AST 级精确改写**（`ast` 取字面量源码区间、按起点倒序替换），不用编辑器坐标；`col_offset` 是 UTF-8 字节偏移。
- **字数变化控制在 ±2% 以内**：只改标点与句序、不增删信息，避免行数变化引发分页连锁换页。提句长 CV 的手法是拆长句 + 段首补 5~9 字短句。

## 安装

接受仓库邀请后，先用自己的GitHub账号认证，再克隆到所用Agent的skills目录。以Codex为例：

```powershell
gh auth login
git clone https://github.com/leo2197/experiment-report-skill.git "$HOME/.codex/skills/experiment-report-v3-NP"
python -m pip install -r "$HOME/.codex/skills/experiment-report-v3-NP/requirements.txt"
```

若该目录已有自己的安装，先保留本地配置，并选择新的空目录检出；不要直接覆盖已有技能。也可先克隆到任意开发目录，再按Agent支持的方式安装或链接。WorkBuddy使用自己的skills目录。

Python建议3.10或更新版本；Java等代码另需对应工具链。排版链路另需 `lxml` 与 `pypdfium2`（`pip install -r requirements.txt`），分页检查用本机 Word COM 导出 PDF；截图渲染脚本不替代文档分页核验。

## 文件入口

- `SKILL.md`：技能入口和执行要求。
- `scripts/parse_template.py`：读取模板结构。
- `scripts/runner.py`：实际编译/运行并保存输出。
- `scripts/shots.py`、`scripts/render.py`：由真实源码/运行输出生成源码排版图与结果图（结果图等复现画面由技能负责生成并标明为复现图/排版图，主要代码截图由用户提供），不能冒充用户在 IDE 的现场截图。
- `scripts/build_report.py`：保留模板并按内容配置插入答案、表格、图及说明。
- `scripts/validate_workflow.py`：填答链路隔离回归。
- `scripts/smoke_format.py`：排版链路隔离冒烟（造文档→副本→scan→format→verify，断言原件未被改动）。
- `scripts/docx_scan.py`：只读段落模型（文本、字号、加粗、对齐、缩进、含图、近似偏移）。
- `scripts/docx_insert.py`：锚点/图片解析 + 按 idx 降序的安全插入。
- `scripts/docx_format.py`：规则驱动的 lxml 排版，`--dry-run`、`--inplace`（自动 `.bak`）、`--clear-stray-indent`。
- `scripts/docx_verify.py`：XML 层断言，退出码把关写回。
- `scripts/docx2pdf.ps1`、`scripts/pdf2png.py`：Word COM → PDF → 逐页 PNG 目视核验（导出前先 `Repaginate()`，保证分页可复现）。
- `scripts/tune_layout.py`：版面微调闭环——按页比对「图片数 == 图注数」，对掉页的图自动缩小重排；页末标题孤行只报告。
- `scripts/voice_check.py`：文风体检（只读）——9 项机器味指标 + 最可疑段落排序，退出码 0/1/2。
- `scripts/aigc_diff.py`：降 AI 前后对比（只读）+ 保护清单双向校验，退出码 0 = 保护清单通过。
- `scripts/edsdk_client.py`：定位并驱动本地 Office 编辑器 SDK。
- `assets/course-report.rules.json`：排版规则起步模板（按文档实际的 `style_id`/`size_pt` 调整）。
- `references/`：内容格式、目录规范、图文解释、NLP流程，用户提供图片与模板副本规则（`user-images.md`），中文排版规范（`layout-spec.md`）、**小节结构与层级（`section-structure.md`）**、端到端排版流程（`formatting-workflow.md`）、踩坑与恢复（`pitfalls.md`）、编辑器工具清单（`edsdk.md`）。
- `references/subject-templates/`：分科目存放本人在该科目下的报告材料，作为同科目新报告的版式与写法参考。可放两类：题面模板/工作稿（提供版式骨架）与已完成的优秀报告（额外提供答法参考）。当前 `Java程序设计/` 已放入课程实验2的题面模板，并在 `格式要点.md` 记录了实测版式。

共享版本不包含个人报告、数据、缓存或真实身份。个人资料可写入 `references/user-profile.local.md`，该文件不会进入Git；Agent在读共享说明后优先采用这个本地配置。本次用户提供的信息优先。

## 版本说明

- v2 = `experiment-report`（填答/运行取证/逐图说明/模板副本/用户提供图片/分科目参考模板）+ `doc-sorting`（中文教学文档排版整理）合并而成。
- 排版侧沿用 doc-sorting 的核心纪律：插入走编辑器 SDK、批量格式走 lxml 直改 `word/document.xml`、规则按内容匹配而非字符偏移、PDF→PNG 逐页目视。
- 合并时修正 `docx_scan.py` 在未指定 `--classify` 时打印 `rule` 列会 `KeyError` 的问题（改用 `r.get("rule", "")`）。
- v3 = v2 + 小节结构规范 + 版面闭环。新增内容：
  - `references/section-structure.md`：每个小问固定四节（`解题思路：`/`程序截图：`/`运行结果：`/`文字说明：`，12pt 加粗、段前 10 磅）；多张代码截图上方加二级副标题（`类名或文件名：`，10.5pt 加粗、首行缩进 2 字符）；说明文字集中到本节末尾，正文禁用「上一图/下图」。
  - **图片居中**：`has_image` 规则排最前，`align=center` + `clear_indent`（此前图片会继承正文的首行缩进而偏左）。
  - **图注与图片同页**：图片段与图注段各带 `keepNext`，图注后插 1pt 空段掐断链（不断链会把整节串成不可分页的长块，导致整页留白）。
  - 新坑两条（写入 `pitfalls.md`）：① 跨页表格单元格里 `keepNext`/`keepLines`/分页符**全都不生效**（对照测试确认），只能缩小图片、压缩表格或加段前距；② 同一 docx 连续两次导出页数不同，必须先 `Repaginate()` 再 `SaveAs`。
  - `scripts/tune_layout.py`：导出→检测→缩放的闭环；只认**行首**的 `图 X-Y`（避免正文引用虚增图注数），页末标题孤行只报告。
  - `scripts/docx2pdf.ps1`：改为非只读打开 + 两次 `Repaginate()`；脚本保持 ASCII（PS 5.1 把无 BOM 脚本按 ANSI 读，中文注释会破坏解析）。
  - `assets/course-report.rules.json`：补 `figure-block`/`section-heading`/`figure-subheading` 三条规则，并说明顺序要求。
- v3.1 = v3 + 文风学生化 + 降 AI 收口。新增内容：
  - `references/student-voice.md`：学生腔写法（六特征对照表、用词黑白名单、节奏规范、分区块写法、量化阈值），以及交给 aigc-shed 时的保护清单。
  - `scripts/voice_check.py`：只读体检脚本。中文并列排比无法可靠自动判定（实测误报率极高），故只保留"模板套话开头"等硬信号，评价性排比靠人看。
  - `SKILL.md`：操作顺序插入「阶段 3 文风体检」与「阶段 7 降 AI 收口」，并写明"先定文本再定版面"。
  - 新坑两条（写入 `pitfalls.md`）：① 排版定稿后再改文字（含降 AI）会连锁换页，必须复检；② 中文三连排比无法自动判定。
- v3.2 = v3.1 + 降 AI 的工程化做法（本次在 39 页 53 图的 Java 实验报告上实测通过）。新增内容：
  - `scripts/aigc_diff.py`：降 AI 前后对比 + **保护清单双向校验**（段落数 / 英文标识符 / 数字 / 图表号既不能丢也不能多），可直接比对两个 `content.py` 内容模块，退出码 0 = 通过。
  - `references/student-voice.md` 末节新增「批量改写的工程做法」：**AST 级精确改写**（`ast` 取字面量源码区间、倒序替换；`col_offset` 是 UTF-8 字节偏移）、**字数变化控制在 ±2%**（只改标点与句序）、提句长 CV 的手法（拆长句 + 段首补短句）。
  - `pitfalls.md` 新增第 9~11 条：AI 模式判定必须逐项排除正当用法（字段名/机构名/方法名列举、单次"所以"、动词"比较"、"类/类型/对象"、表格答案值 `NO`）；批量改写用 AST 而非编辑器坐标（含 `KeyError: <ast.Constant>` 的坑）；保护清单必须双向比对，且"具体化"不能新增原文没有的技术事实。

## 协作与验证

仓库为私有，所有者为`leo2197`，共同维护者为`icdi24`（需要接受邀请）。双方使用各自账号，不共享密码或令牌。通常在修改前先拉取远端，修改后运行回归再提交：

```powershell
git pull --ff-only
python scripts/validate_workflow.py
git add SKILL.md scripts assets references README.md requirements.txt .gitignore
git commit -m "Describe the skill change"
git push
```

两人同时修改时可使用各自分支与Pull Request。个人信息、报告、数据和临时日志留在本地，不加入仓库。NLP实测结果仍需在具体实验项目中验证，本技能的结构回归不代表任何模型实验已完成。
