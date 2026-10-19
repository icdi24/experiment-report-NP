---
name: experiment-report-skill2-0
description: 根据教师题面和模板完成或修订实验报告，真实运行取证，逐图解释代码与结果，补全已有 DOCX 空白、图表题注并规范字号、加粗、首行缩进与换行，核验排版并保存唯一当前交付。用于 Java、Python、数据结构、NLP/机器学习及有真实数据的课程实验报告；不替用户提交作业。
---

# experiment-report-skill2.0

保留老师的题面、分值、说明与版式，逐项填答并验证证据。截图方式遵循题面和用户要求；使用者信息与偏好见 references/user-profile.md；若存在 references/user-profile.local.md，优先读取本地配置。要求 IDE 实时截图时必须实际打开源码、在 IDE 内编译运行，再截取可见窗口，不能用离屏渲染替代。成绩由教师评定，不承诺满分。

## 开始时

- 先读相关项目的 AGENTS.md、索引、进度，找到最新题面、原始模板、已有报告、源码、真实数据和结果。不要把旧模板或缓存当作最新版。
- 按 [references/file-layout.md](references/file-layout.md) 登记代码、原始报告、工作稿、运行证据与最终报告的固定位置；先确认真实项目工作区，不能默认把聊天目录作为长期交付目录。
- 作者信息由当前用户提供；先读 [references/user-profile.md](references/user-profile.md)，若存在 references/user-profile.local.md，优先使用该本地配置；本次明确提供的信息优先。不得把 Java 的课程名、教师、时间沿用到其他报告。
- 按题面登记题号及子项、方法签名、测试输入、图表和字数要求、填写位置与验收证据；题面与答题区不一致时指出差异。
- 逐图说明与验收门槛见 [references/figure-analysis.md](references/figure-analysis.md)。NLP或机器学习报告另读 [references/nlp-report.md](references/nlp-report.md)，先确定数据划分、评价口径和真实运行产物。
- 区分代码题、分析题、过程题和实测数据题。不得编造实测数据、本人经历或操作截图；先完成独立部分，精确列出缺少的输入。示例数据不能冒充实测结果。
- 已有稿先核查再修订。构建脚本是插入器：用空白模板重建，或在副本中精确删除已识别的旧答案。不要批量删图、按“图”字开头删段落来清空未知文档；保留原文件。

## 代码风格

为本人编写 Java 实验时，先读 [references/code-style.md](references/code-style.md)，对照原报告截图和最新偏好。区分题目强制标识符与自行设计的名字；注释按题目要求写到关键逻辑，避免重复模板说明。风格修改后必须重新运行并取证。

## 环境与调用

脚本路径相对本 skill 目录，调用时解析为绝对路径，不能假定当前工作目录就是 skill 目录。

先探测可用的 Python 3（python、python3 或 Windows 的 py -3）及 `docx`、`PIL`、`pygments`；Java 需同时找到 javac/java，可用 `--jdk` 指向使用者的 JDK 根目录。不得假定其他人的工具链路径与本机相同。

C/C++ 需 gcc/g++，Go 需 go；runner.py 的 C/C++ 分支只支持单源文件。复杂项目按项目自己的构建命令执行并保存日志，不宣称所有课程和语言已自动支持。

PowerShell 调用示例（先把变量设为实际路径）：

```powershell
& $reportPython "$reportSkill/scripts/parse_template.py" --src $template --out "$taskWork/structure.txt"
& $reportPython "$reportSkill/scripts/runner.py" --lang java --src "$taskWork/code/Test.java" --jdk $jdkRoot --main Test --out "$taskWork/runs/Test.txt"
& $reportPython "$reportSkill/scripts/shots.py" --files "$taskWork/code/Test.java" --outdir "$taskWork/shots" --prefix q1 --title "题1 源代码" --run "$taskWork/runs/Test.txt" --run-title "题1 运行结果"
& $reportPython "$reportSkill/scripts/build_report.py" --template $template --content "$taskWork/content.json" --out $reportOutput
```

## 完成与核验

1. **完整题面**：parse_template.py 的输出用于定位，截断的诊断文字不能代替完整题目。直接读取原 docx 的完整段落和嵌套表格，选择答题区，避开要求区的重复题面。
2. **真实运行**：按实际要求注释重点代码；仅在题面明确要求时逐行注释。每题独立目录，避免同名类冲突。编译/运行失败先修复，不生成成功结果图。保存输入、命令与真实输出；验证预期结果和边界，不只看退出成功。
3. **图与说明**：题注只标识图片，不能代替分析。每个有信息的截图或图表在下方说明具体功能/现象、关键逻辑/数值及支持的结论；连续分屏解释各自内容，避免重复整题概述。使用图片的完整新报告默认设 `require_image_explanations:true`，在每图 `explanation` 填写说明；无图报告无需启用，教师要求统一图组分析时遵循其版式并记录映射。shots.py 仅在允许排版图时使用；核对中文、可读性和版本一致性。实测报告按真实数据计算单位、误差和结论，不强套代码截图结构。
4. **组装**：见 [references/content-schema.md](references/content-schema.md)。括号小数题号及 Part N 下的整数题号可自动识别；其他格式通过 `body` 和各题的 `anchor` 指定普通段落或表格位置。多段题面和子项完整保留，答案插在末段之后。
5. **结构与证据检查**：检查所有题号、子项、填空表、封面、图片及感想；建立“题目要求→代码/数据→图片→说明→核验结论”的对应清单。逐图阅读说明，确认与画面相符，运行退出0不能代替结果正确，图片数量不能代替题目覆盖。默认必须填完识别出的题号；局部修订可设 `require_all:false`，不代表整份报告完成。缺少题号/答案/图片说明/定位、表格越界应中止。生成稿有标记，不能再当作插入器输入。
6. **视觉检查**：导出 PDF 并逐页检查图文截断、图片过小、题注跨页和异常空白。可用环境提供的渲染器；本机 Word 可用时也可导出，只关闭自己新建的实例。无法完成渲染要说明，不宣称版式验证通过。
7. **项目落盘**：将完成版、代码与真实证据保存到项目固定目录；保留原始报告，核对重要副本哈希，更新实验README和课程索引。工作稿引用改为项目内插图路径，避免依赖临时目录。最终链接优先指向项目正式交付，不能只交付Codex或WorkBuddy临时工作区文件。

## 写作与证据

- 官网现任人员、组织名单、版本和统计应核对来源并保存日期。空响应、验证脚本或搜索导航词不能证明具体名单；无法读取时说明未核实，不能把模型回忆当作官网内容。
- 若命令行访问受限，而用户已在浏览器打开官网，可从该已授权页面复制正文、查看源码并保留页面证据。导航后核对实际 URL 和正文标题，等待新内容加载，不能把上一页的内容记录为新页。图片中的名称和动态页面内容不能仅靠 HTML 文本判断；继续读取详情页或实际渲染正文。只保存与报告相关的公开资料，不导出浏览器登录信息。
- 职务按官网原文区分主任、副主任、编辑和主编；不要把普通工作人员写成负责人。分类数量、设施类别数量与房间数量不能混用。介绍页有发布日期时保留该日期，访问日期不代表资料更新日期。
- 遵守字数范围，默认接近下限，写具体理由和例子。正文中文引用用 “ ”，代码中的引号保持编程语法。
- 不写夸张抒情，不编造本人配置环境、调试失败或修复过程；感想只讨论设计、数据与观察到的结果。
- 提交日期优先按用户要求，默认当天并提醒实际提交日期变化时更新；教师评语、成绩和签字栏不得代填。
- 过程图可用用户已有真实图；缺少时给具体待补清单。未经实际操作的图不能冒充 IDE 全屏、安装过程或仪器证据。

## 交付与复用

交付 DOCX，按需要附 PDF、源码、输入和运行记录。说明实际通过的检查、未核实数据及待补证据；有缺项时不要称为无条件可提交。未经明确授权不替用户提交作业。

修改脚本后运行隔离回归：

```powershell
& $reportPython "$reportSkill/scripts/validate_workflow.py"
```

回归覆盖普通段落、不同 Part 编号、多段题面、嵌套表格、重复定位/填答、缺答案、缺图片、逐图说明顺序与缺说明拦截、越界及真实 Python 输入/失败退出。Java 等工具链仍需在相应报告上真实运行；NLP专用规则需在真实NLP任务上验证，不把Java回归称为NLP实验验证。更新后打包 SKILL.md、scripts、references 和 assets，不含 __pycache__、个人报告和临时日志。

## IDE 实时截图

按 [references/live-ide.md](references/live-ide.md) 执行真实界面运行与取证；仅明确允许排版图片时使用 shots.py。

## doc-sorting 技巧：已有报告补全与排版

已有 DOCX 仅需补空、加图表题注、缩小字体、加粗标签、首行缩进或拆分连写段落时，走局部修订流程，不用 build_report.py 重建整篇。先读 [references/docx-editing.md](references/docx-editing.md)；涉及编辑器坐标、保存或 XML 修复时再读 [references/pitfalls.md](references/pitfalls.md)。

- scripts/docx_scan.py 只读扫描结构；截图必须实际查看，补写内容与源码、运行证据一致。保留题面、图片、表格和已有正确答案。
- 批量格式通过 scripts/docx_format.py 按内容规则修改 XML；使用 lxml 保留命名空间，不通过编辑器字符偏移批量改格式。规则第一条匹配生效，先特例后通用规则；题面不得落入正文通用规则。
- 本地编辑器 SDK 可用时，scripts/docx_insert.py 按实时锚点降序插入；SDK 不可用时沿用已有文档工具或在副本上精确修改 OOXML，不能把 WorkBuddy SDK 当作 Codex 必备能力。
- scripts/docx_verify.py 做结构与格式断言；PDF 逐页目视检查仍是交付门槛。编辑器保存后重新核验，不能假定保存往返保留 XML 格式。
- [assets/course-report.rules.json](assets/course-report.rules.json) 与 [references/layout-spec.md](references/layout-spec.md) 是可调整的排版起点，教师模板和本次要求优先。图注放图下、表注放表上；图文同页时给图片段设置与下段同页，而非仅给图注设置该属性。

打包同时包含 assets。新增 XML 格式工具需要 lxml；PDF 转 PNG 可选用 pypdfium2 或已安装的 Poppler。

### 作为报告收尾步骤使用

新建实验报告在 build_report.py 组装完成后，同样进入本节：扫描成稿 → 按需补图表题注和拆分连写段落 → 按模板规则规范字号、标签加粗及正文首行缩进 → XML 校验 → PDF 逐页核验 → 保存正式交付。无须修改的项目直接核验，不强套示例样式。图注不能替代逐图分析，补写必须依据真实代码、截图和运行记录。

本版本将 experiment-report 与 [doc-sorting](https://github.com/icdi24/doc-sorting) 整合为一个技能；脚本、规则模板与参考文档已内置，无须另外调用 doc-sorting。展示名称为 experiment-report-skill2.0；技能标识使用合法的 `experiment-report-skill2-0`。
