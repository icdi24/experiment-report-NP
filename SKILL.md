---
name: experiment-report-v3-NP
description: v3.2 根据教师题面和模板完成或修订实验报告，真实运行取证，逐图解释代码与结果，规范化中文排版（分节小标题/副标题/图注/表注/图片居中/首行缩进/字号/分段），按学生本人语气写作并做机器味体检，收口阶段调用 aigc-shed 降 AIGC 后按保护清单双向校验并复检排版与分页，双层校验并保存唯一当前交付。用于 Java、Python、数据结构、NLP/机器学习及有真实数据的课程实验报告；不替用户提交作业。默认在用户模板的副本上作答，图片分工见 user-images.md（主要代码截图由用户提供；运行结果、实验数据等可复现画面由技能运行后截图生成），不打开 IDE 现场截图。触发语包括 补全实验报告、加图注、加表注、加小标题、加副标题、图片居中、字体调小、正文缩进、首行缩进、加粗、该有的换行、排版、美化报告、写得像学生写的、学生腔、文风、去AI味、降AIGC、降AI率、过查重。
---

# 实验报告 v3.2（NP 版）

> v3.1 相对 v3 增加：**文风学生化**（`references/student-voice.md` + `scripts/voice_check.py`）
> 与**降 AI 收口**（收尾调用本地 aigc-shed 技能，改写后必须复检排版与分页）。
>
> v3.2 相对 v3.1 增加：**降 AI 的工程化做法**——`scripts/aigc_diff.py` 做前后对比与
> **保护清单双向校验**（标识符/数字/图表号既不能丢也不能多），批量改写用 AST 级精确改写、
> 字数变化控制在 ±2% 以内以免连锁换页（详见 references/student-voice.md 末节与 pitfalls.md 第 9~11 条）。

保留老师的题面、分值、说明与版式，逐项填答并验证证据。图片分工：主要代码截图由用户提供；程序运行、实验数据等能复现的画面由本技能真实运行后截图生成（见 references/user-images.md）；先复制用户模板生成副本，所有填答都在副本上完成，原件保留；不打开 IDE 现场截图，也不用渲染图或排版图冒充真实运行画面。使用者信息与偏好见 references/user-profile.md；若存在 references/user-profile.local.md，优先读取本地配置。成绩由教师评定，不承诺满分。

## 开始时

- 先读相关项目的 AGENTS.md、索引、进度，找到最新题面、原始模板、已有报告、源码、真实数据和结果。不要把旧模板或缓存当作最新版。
- 按 [references/file-layout.md](references/file-layout.md) 登记代码、原始报告、工作稿、运行证据与最终报告的固定位置；先确认真实项目工作区，不能默认把聊天目录作为长期交付目录。
- 用户提供模板（常见是只含实验图片、不要求代码截图的模板）后，先复制一份副本放工作稿，后续解析、填答、插图都在副本上进行，原件保留不覆盖；主要代码截图由用户提供，程序运行/数据等能复现的画面由本技能真实运行后截图生成，见 [references/user-images.md](references/user-images.md)。
- 按本次科目查 [references/subject-templates/](references/subject-templates/README.md)。有对应科目文件夹且里面有往期优秀报告时，读取并参考其章节顺序、题注与图说明写法、代码与结果呈现、表格与感想格式；没有就不虚构，按题面与通用规则执行。参考只影响版式与表达，题面、代码、数据与结论仍按本次真实结果填写。
- 作者信息由当前用户提供；先读 [references/user-profile.md](references/user-profile.md)，若存在 references/user-profile.local.md，优先使用该本地配置；本次明确提供的信息优先。不得把 Java 的课程名、教师、时间沿用到其他报告。
- 按题面登记题号及子项、方法签名、测试输入、图表和字数要求、填写位置与验收证据；题面与答题区不一致时指出差异。
- 逐图说明与验收门槛见 [references/figure-analysis.md](references/figure-analysis.md)。NLP或机器学习报告另读 [references/nlp-report.md](references/nlp-report.md)，先确定数据划分、评价口径和真实运行产物。
- 区分代码题、分析题、过程题和实测数据题。不得编造实测数据、本人经历或操作截图；先完成独立部分，精确列出缺少的输入。示例数据不能冒充实测结果。
- 已有稿先核查再修订。构建脚本是插入器：用空白模板重建，或在副本中精确删除已识别的旧答案。不要批量删图、按“图”字开头删段落来清空未知文档；保留原文件。

## 代码风格

为本人编写 Java 实验时，先读 [references/code-style.md](references/code-style.md)，对照科目参考模板里的报告和最新偏好。区分题目强制标识符与自行设计的名字；注释按题目要求写到关键逻辑，避免重复模板说明。风格修改后必须重新运行并保存日志；图片若因此过期，请用户重新提供对应图。

## 环境与调用

脚本路径相对本 skill 目录，调用时解析为绝对路径，不能假定当前工作目录就是 skill 目录。

先探测可用的 Python 3（python、python3 或 Windows 的 py -3）及 `docx`、`PIL`、`pygments`、`lxml`、`pypdfium2`；Java 需同时找到 javac/java，可用 `--jdk` 指向使用者的 JDK 根目录。不得假定其他人的工具链路径与本机相同。

C/C++ 需 gcc/g++，Go 需 go；runner.py 的 C/C++ 分支只支持单源文件。复杂项目按项目自己的构建命令执行并保存日志，不宣称所有课程和语言已自动支持。

`$template` 指用户模板的**副本**。先复制一次，之后所有操作都用副本，不改动原件：

```powershell
Copy-Item $userTemplate "$taskWork/原始名-工作稿.docx"
$template = "$taskWork/原始名-工作稿.docx"
```

PowerShell 调用示例（先把变量设为实际路径）：

```powershell
& $reportPython "$reportSkill/scripts/parse_template.py" --src $template --out "$taskWork/structure.txt"
& $reportPython "$reportSkill/scripts/runner.py" --lang java --src "$taskWork/code/Test.java" --jdk $jdkRoot --main Test --out "$taskWork/runs/Test.txt"
& $reportPython "$reportSkill/scripts/build_report.py" --template $template --content "$taskWork/content.json" --out $reportOutput
```

`shots.py` / `render.py` 由真实源码或真实运行输出生成图片（程序运行结果、数据图表等可复现画面），生成的图要标明是复现图/排版图；主要代码截图仍由用户提供，图片路径写进 content.json：

```powershell
& $reportPython "$reportSkill/scripts/shots.py" --files "$taskWork/code/Test.java" --outdir "$taskWork/shots" --prefix q1 --title "题1 源代码" --run "$taskWork/runs/Test.txt" --run-title "题1 运行结果"
```

## 排版规范与工具链

核心架构规则（真实文档被改坏后总结出来的）：

> **插入走编辑器 SDK，格式一律走 XML 直改。**
> 不要用编辑器字符偏移做批量格式化，也不要把编辑器 `save_file` 当作权威写回。

| 任务 | 工具 | 理由 |
|---|---|---|
| 只读理解结构 | `scripts/docx_scan.py` | 只读，不需要编辑器 |
| 定位锚点 | 编辑器 `doc_find` | 返回精确 `begin`/`end`/`paragraph_id` |
| 插入段落、图注、标签 | `scripts/docx_insert.py` | 插入+格式一次完成，按 idx 降序执行 |
| 批量排版（字号/加粗/对齐/缩进） | `scripts/docx_format.py` | 按内容匹配、坐标无关、幂等 |
| XML 层断言 | `scripts/docx_verify.py` | 退出码把关写回 |
| 看真实分页 | `scripts/docx2pdf.ps1` → `scripts/pdf2png.py` | XML 看不出分页 |
| 图注与图片同页 | `scripts/tune_layout.py` | 导出→检测→缩放的闭环 |
| 文风体检（机器味） | `scripts/voice_check.py` | 只读扫描，量化"像不像学生写的" |
| 降 AI 前后对比 + 保护清单 | `scripts/aigc_diff.py` | 双向校验，退出码 0 = 通过 |

`docx2pdf.ps1` 必须先 `Repaginate()` 再导出：同一份 docx 连续两次导出页数都可能不同，不重排就没法判断版面。

### 排版基线（中文实验报告）

- 图注 9pt 居中、紧跟图片下方；表注 9pt 加粗居中、置于表格上方；`程序截图：`/`运行结果：`/`文字说明：` 等标签 12pt 加粗；正文 10.5pt 两端对齐、首行缩进 2 字符；题干继承模板、不改。完整对照见 [references/layout-spec.md](references/layout-spec.md)。
- 图注按截图**实际内容**命名（`图 3-14 InformationManager 的运行结果`），不写「图 1-1 截图」；编号 `图 部分号-序号`，表用 `表 X-Y`。
- 首行缩进必须同时写 `w:firstLineChars="200"` 和 `w:firstLine="420"`（10.5pt×2字符）；只写一个会在 WPS/LibreOffice 下退化成 0 缩进。
- 补写文字的语气见 [references/student-voice.md](references/student-voice.md)：像学生本人写的，先思路、再关键 API/数据结构、最后运行结果说明；每段 3~6 句，正文中文引号用 “ ”。写完用 `voice_check.py` 体检。

### 小节结构与层级

题面出现「附上程序截图、运行结果截图和详细的文字说明」时，每个小问按四节组织，
让读者一眼看清脉络（完整规格见 [references/section-structure.md](references/section-structure.md)）：

| 顺序 | 标题 | 规格 |
|---|---|---|
| 1 | `解题思路：` | 12pt 加粗、左对齐、段前 10 磅 |
| 2 | `程序截图：` | 同上 |
| 3 | `运行结果：` | 同上 |
| 4 | `文字说明：` | 同上，本节所有图的说明按图号集中排列 |

- **二级副标题**：代码截图上方加 `类名或文件名：`（10.5pt 加粗、首行缩进 2 字符），
  只在同节多张截图分属不同类/文件时使用。
- **图片居中**：独占一行的图片段落 `align=center` 且清缩进；`has_image` 规则要放在
  规则表**最前面**，否则会先被正文规则套上首行缩进。
- **图注与图片同页**：图注 9pt 居中紧跟图片，图注后插一个 1pt 空段掐断
  `keepNext` 链——不断链会把整节串成一条不可分页的长链，Word 会把整块推到下一页。
- 说明文字集中到本节末尾后，正文里**禁止**写「上一图/下图」，一律写具体图号。
- **硬限制**：教师模板用一个大表格当答题区时，`keepNext` / `keepLines` /
  分页符在跨页单元格里**全部不生效**（对照测试确认过），只能靠缩小图片、
  压缩表格或加段前距留空间；做不到的页末标题要如实告诉用户。

### 操作顺序

1. **勘察（只读）**：`docx_scan.py` 拿段落模型与真实 `style_id`、字号；把 `word/media/*` 拼成 contact sheet 逐张看图，图注必须与画面一致。
2. **填答/插入**：`docx_insert.py anchors / images / plan / run`，先 dry run 再执行；缺换行的粘连处插空段落；表格用 `doc_set_table_cells` 一次写完整张。**补写文字按 [references/student-voice.md](references/student-voice.md) 的学生腔写**——先定文本再定版面，顺序反了会白排版一次。
3. **文风体检**：`voice_check.py --src 工作稿.docx --out voice.md`，退出 1 表示有红色项，按报告里「最可疑的段落」改写后复检（只读脚本，不改写文档）。
4. **排版规范化**：复制 `assets/course-report.rules.json`，按勘察到的 `style_id`/`size_pt` 改 `match`，`docx_format.py --spec rules.json --dry-run` → `--out clean.docx`（`--inplace` 自动生成 `.bak`）。规则按内容特征匹配、幂等、不会误伤邻居。
5. **双层校验**：`docx_verify.py clean.docx --spec rules.json --strict-stray` 必须退出 0；再用 `docx2pdf.ps1` + `pdf2png.py` 导出逐页 PNG，目视分页、图注位置、表格列宽、题干是否被误放大。
6. **版面微调**：`tune_layout.py --src … --out … --pdf …` 自动按页核对「图片数 == 图注数」，对掉页的图自动缩小重排；页末标题孤行只报告、由人工权衡是否用段前距推走。
7. **降 AI 收口**：调用本地 `aigc-shed` 技能对补写文字做 AIGC 降重（细节见下节），**改完必须回到第 3、5、6 步复检**。
8. **写回与复盘**：备份后写回，重新打开刷新预览；记录本次样式 id、匹配正则、误伤与修复。

### 硬规则

- 不用编辑器偏移做批量格式：每写一次，后面的偏移全部失效。
- 不用 `range.end + 1`：跨过段落标记会注入字面量 `\r`（`&#13;`）并让后续坐标整体漂移。
- 不用 `xml.etree.ElementTree` 重序列化 `document.xml`：会丢掉 `mc:Ignorable` 引用的前缀，Word 判定文件损坏。一律用 **lxml**，且只替换 `word/document.xml` 这一个 zip 条目，其余原样复制。
- 不把编辑器 `save_file` 当作格式的最终写回：它会剪空段、丢段落标记 `rPr`、给表格单元格重套缩进。任何编辑器保存后都要重跑 `docx_verify.py`。
- 不擅自改写截图或代码结果去“凑”题面；题目与代码/截图不符时停下来指出差异，由用户决定。
- 题干与模板原文保持不动。
- 不要把「图→图注→说明」整节都设成 `keepNext`：跨页单元格里它不生效，正文里它会把整块推到下一页留下大片空白。只在「图 + 图注」这一组上用，并用 1pt 空段断链。
- 不为了消除页末标题而堆大段前距：会在页面中间留下空白豁口。先缩小图片/压缩表格，仍不行就保留并向用户说明。
- 不在版面定稿后改文字而不复检：加减一行都会连锁换页，改完必须重跑 `tune_layout.py --check-only`。
- 降 AI（aigc-shed）改写只动补写文字：英文标识符、数值、图号表号、四节标题、副标题、题干与封面一律保护，改完核对编号连续与数值一致。

动手前先读 [references/pitfalls.md](references/pitfalls.md)（真实踩过的坑与恢复次序）、[references/section-structure.md](references/section-structure.md)（四节骨架、副标题、图片居中与图注同页处理）与 [references/formatting-workflow.md](references/formatting-workflow.md)（端到端流程、交付前自查清单）；编辑器工具清单见 [references/edsdk.md](references/edsdk.md)。文件被 WPS/Word 占用会 `PermissionError`，先 `close_file --force` 关闭会话再写回。

## 完成与核验

1. **完整题面**：parse_template.py 的输出用于定位，截断的诊断文字不能代替完整题目。直接读取原 docx 的完整段落和嵌套表格，选择答题区，避开要求区的重复题面。
2. **真实运行**：按实际要求注释重点代码；仅在题面明确要求时逐行注释。每题独立目录，避免同名类冲突。编译/运行失败先修复，不生成成功结果图。保存输入、命令与真实输出；验证预期结果和边界，不只看退出成功。
3. **图与说明**：题注只标识图片，不能代替分析。每个有信息的截图或图表在下方说明具体功能/现象、关键逻辑/数值及支持的结论；连续分屏解释各自内容，避免重复整题概述。图注按画面实际内容命名、编号连贯，表注置于表格上方。使用图片的完整新报告默认设 `require_image_explanations:true`，在每图 `explanation` 填写说明；无图报告无需启用，教师要求统一图组分析时遵循其版式并记录映射。用户提供的代码截图和模板里已有的图片，都要逐张打开查看真实内容后再写说明，画面与代码版本不一致时请用户重新提供；运行结果、数据等复现画面用 shots.py / render.py 由真实输出生成并标明类型；核对中文、可读性和版本一致性。实测报告按真实数据计算单位、误差和结论，不强套代码截图结构。
4. **组装**：见 [references/content-schema.md](references/content-schema.md)。括号小数题号及 Part N 下的整数题号可自动识别；其他格式通过 `body` 和各题的 `anchor` 指定普通段落或表格位置。多段题面和子项完整保留，答案插在末段之后。
5. **排版规范化**：按上面「排版规范与工具链」跑 `docx_format.py`，确认图注/表注/标签/正文各自命中预期段落数；表格单元格不得被加缩进（否则第一列换行）。
6. **结构与证据检查**：检查所有题号、子项、填空表、封面、图片及感想；建立“题目要求→代码/数据→图片→说明→核验结论”的对应清单。逐图阅读说明，确认与画面相符，运行退出0不能代替结果正确，图片数量不能代替题目覆盖。默认必须填完识别出的题号；局部修订可设 `require_all:false`，不代表整份报告完成。缺少题号/答案/图片说明/定位、表格越界应中止。生成稿有标记，不能再当作插入器输入。
7. **视觉检查**：`docx_verify.py --strict-stray` 退出 0 只是 XML 层；再用 Word COM 导出 PDF（`docx2pdf.ps1`，先 `Repaginate`）并逐页 PNG（`pdf2png.py`）检查图文截断、图片过小、题注跨页、表格列宽、题干是否被误放大和异常空白；再用 `tune_layout.py` 按页核对「图片数 == 图注数」，并查看页末标题孤行。无法完成渲染要说明，不宣称版式验证通过。
8. **文风与降 AI**：`voice_check.py` 无红色项；若用户要求降 AIGC，调用 aigc-shed 后按保护清单核对术语/数值/编号，并复检 `docx_verify.py` 与 `tune_layout.py --check-only`。文风不合格不等于内容错误，但会影响评分观感，不能跳过。
9. **项目落盘**：将完成版、代码与真实证据保存到项目固定目录；保留原始报告，核对重要副本哈希，更新实验README和课程索引。工作稿引用改为项目内插图路径，避免依赖临时目录。最终链接优先指向项目正式交付，不能只交付Codex或WorkBuddy临时工作区文件。

## 写作与证据

- 官网现任人员、组织名单、版本和统计应核对来源并保存日期。空响应、验证脚本或搜索导航词不能证明具体名单；无法读取时说明未核实，不能把模型回忆当作官网内容。
- 若命令行访问受限，而用户已在浏览器打开官网，可从该已授权页面复制正文、查看源码并保留页面证据。导航后核对实际 URL 和正文标题，等待新内容加载，不能把上一页的内容记录为新页。图片中的名称和动态页面内容不能仅靠 HTML 文本判断；继续读取详情页或实际渲染正文。只保存与报告相关的公开资料，不导出浏览器登录信息。
- 职务按官网原文区分主任、副主任、编辑和主编；不要把普通工作人员写成负责人。分类数量、设施类别数量与房间数量不能混用。介绍页有发布日期时保留该日期，访问日期不代表资料更新日期。
- 遵守字数范围，默认接近下限，写具体理由和例子。正文中文引用用 “ ”，代码中的引号保持编程语法。
- 不写夸张抒情，不编造本人配置环境、调试失败或修复过程；感想只讨论设计、数据与观察到的结果。学生腔改写同样受此约束：只改语气与句式，不新增没发生过的经历（见 [references/student-voice.md](references/student-voice.md) 三条底线）。
- 提交日期优先按用户要求，默认当天并提醒实际提交日期变化时更新；教师评语、成绩和签字栏不得代填。
- 过程图可用用户已有真实图；缺少时给具体待补清单（哪道题、需要什么画面）。不得生成、渲染或合成图片冒充真实截图、运行过程或仪器证据。

## 文风与降 AI 收口

### 1. 写作阶段：学生腔

补写文字默认按 [references/student-voice.md](references/student-voice.md) 写：
有主语、长句短句交错、按做事顺序说、承认取舍与边界、带具体数值与类名，
禁用"值得注意的是/充分体现了/不仅…而且"这类套话。三条底线不能破：
**不编造本人经历、不润色掉术语与数值、不抒情夸大**。

写完用只读脚本量化体检（自动排除题干、图注、表注、标题与表格单元，只查补写文字）：

```powershell
& $reportPython "$reportSkill/scripts/voice_check.py" --src 工作稿.docx --out voice.md
# 退出码 0=无红色项，1=有红色项，2=参数/输入不足
```

报告给出句长 CV、虚词密度、AI 高频短语、段首重复率、个人声音占比等 9 项，
以及"最可疑的段落"排序——按排序改写，不要全文重刷。

### 2. 收口阶段：调用 aigc-shed

排版定稿后，若用户要求降 AIGC / 降 AI 率 / 过查重（或需要把补写文字再做一遍人味处理），
调用本地 **aigc-shed** 技能（技能库目录 `aigcshed__skillhub`，SKILL.md 里 name 为 `aigc-shed`）；
它会先读 `evolution/patterns.json` 取技法权重，再按 8 维诊断 + 7 招改写。
未安装时**不要**临时下载替代技能，如实说明并跳过这一步。

交给它改写前，必须明确**保护清单**（`student-voice.md` 末尾同样列出）：

- 类名、方法名、包名、字段名等英文标识符与括号
- 输出数值、计算结果、题号、`图 X-Y`/`表 X-Y` 编号
- 四节标题与二级副标题文字（`解题思路：`、`Complex 类：`）
- 题干原文、封面信息与提交时间

**改写后必须复检四件事**（这一步最容易漏）：

```powershell
& $reportPython "$reportSkill/scripts/aigc_diff.py" --before 改写前.py --after 改写后.py
& $reportPython "$reportSkill/scripts/voice_check.py" --src 工作稿.docx --out voice.md
& $reportPython "$reportSkill/scripts/docx_verify.py" 工作稿.docx --spec rules.json --strict-stray
& $reportPython "$reportSkill/scripts/tune_layout.py" --pdf 工作稿.pdf --src 工作稿.docx --check-only
```

第一项是**保护清单的双向校验**：段落数、英文标识符、数字、图表号既不能丢，
也不能多——多一个 `public` 同样算错（`aigc_diff.py` 退出 0 才算通过，
它也能直接比对两个 `content.py` 内容模块，比 docx 更精确）。

原因：改写必然改变段落行数，**行数一变分页就连锁变化**。实测在 39 页 53 图的报告里
只加一句（+1 行）就让后面 3 页连锁换页、出现 2 处图注跨页。改完不重跑
`tune_layout.py`，等于把已经调好的版面重新打乱。若复检出现新的掉页，
按第 6 步迭代；迭代不收敛就保留页末标题并如实说明（见 pitfalls.md 第 5 节）。

**改写工程要点**（实测有效，详见 [references/student-voice.md](references/student-voice.md) 末节）：

- 段落多时用 **AST 级精确改写**（`ast` 拿字面量源码区间、倒序替换），别用编辑器坐标
- **字数变化控制在 ±2% 以内**：只改标点与句序、不增删信息，避免行数变化引发换页
- 提句长 CV 的手法是**拆长句 + 段首补 5~9 字短句**，字数几乎不动
- 具体化**不能新增原文没有的技术事实**（如凭空写出字段名），保护清单校验会当场抓住

若用户没有提出降 AIGC，默认**不主动**跑 aigc-shed——它针对论文场景设计，
会引入口语插入语与"合理不完美"的痕迹，未必适合每份课程报告。

## 交付与复用

交付 DOCX，按需要附 PDF、源码、输入和运行记录。说明实际通过的检查、未核实数据及待补证据；有缺项时不要称为无条件可提交。未经明确授权不替用户提交作业。

修改脚本后运行隔离回归：

```powershell
& $reportPython "$reportSkill/scripts/validate_workflow.py"
```

排版链路的隔离冒烟（造文档→副本→scan→format→verify，并断言原件未被改动）：

```powershell
& $reportPython "$reportSkill/scripts/smoke_format.py"
```

回归覆盖普通段落、不同 Part 编号、多段题面、嵌套表格、重复定位/填答、缺答案、缺图片、逐图说明顺序与缺说明拦截、越界及真实 Python 输入/失败退出。Java 等工具链仍需在相应报告上真实运行；NLP专用规则需在真实NLP任务上验证，不把Java回归称为NLP实验验证。排版脚本（`docx_format.py`/`docx_verify.py`）的回归需在真实 docx **副本**上验证，禁止拿教师原件做破坏性试验。更新后打包 SKILL.md、scripts、assets 和 references，不含 __pycache__、个人报告和临时日志。

## 用户提供图片与模板副本

按 [references/user-images.md](references/user-images.md) 执行：复制用户模板成副本并在副本上完成报告；主要代码截图由用户提供、逐张核实后写说明，缺代码图留待办；程序运行输出、实验数据等可复现画面用 shots.py / render.py 真实运行后生成并标明类型。

按 [references/subject-templates/](references/subject-templates/README.md) 取用同科目的优秀往期报告作为版式与写法参考；没有对应科目模板时不虚构。
