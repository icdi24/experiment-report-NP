# 已有 DOCX 的局部修订

所有命令中的脚本路径应解析为本 skill 的绝对路径。

1. 备份原文档，运行 `python scripts/docx_scan.py report.docx`，按需加 `--images` 或 `--only 文字说明`。记录正文真实 style_id 与字号，并查看每张截图及对应源码。
2. 需插入内容时，先探测 `python scripts/edsdk_client.py --where`。该适配器依赖本地 WorkBuddy 编辑器 SDK，并非通用 Codex API。可用时按 references/edsdk.md 使用 anchors/images/plan/run，锚点来自当前编辑器，插入降序执行；不可用时用现有工具在副本精确插入，保护图片关系与表格结构。
3. 复制 assets/course-report.rules.json 为任务规则。按模板调整正文 style_id、字号和匹配范围，避免误中题面。先运行 `python scripts/docx_format.py report.docx --spec rules.json --dry-run`，审核规则命中后用 `--out clean.docx` 生成工作稿。
4. 运行 `python scripts/docx_verify.py clean.docx --spec rules.json`；仅已确认没有合法字符缩进例外时增加 `--strict-stray`。比较原稿与成稿的题面、图片、表格、关系及规则命中数量，不能只以退出码判断内容完整。
5. Word 可用时运行 `powershell -File scripts/docx2pdf.ps1 -Src <绝对DOCX路径> -Pdf <绝对PDF路径>`，再用 `python scripts/pdf2png.py clean.pdf pages` 栅格化；也可使用可用的其他渲染器。逐页查看分页、列宽、题注与图片位置，无法渲染则如实记录。
6. 核验后保存到项目正式位置。编辑器保存会重序列化文档，保存后须重新结构及视觉核验；不要关闭用户正在编辑的窗口或强制丢弃其未保存内容。

细节按需读取 references/pitfalls.md、references/edsdk.md、references/layout-spec.md。原上游工作流示例见 references/workflow.md；其中机器专用路径需替换，不能据此假定 SDK、Word 或权限存在。题面与真实结果冲突时保留真实证据、标记差异，继续完成不依赖该决定的部分。
