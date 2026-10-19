# experiment-report-skill2.0

用于按教师题面与模板完成、修订和核验实验报告的共享技能，包含Word填答、真实代码运行、日志排版及隔离回归脚本。支持Java、Python、C/C++、Go及NLP/机器学习报告流程。不会代为提交作业，也不能编造实测数据或操作截图。

## 安装

接受仓库邀请后，先用自己的GitHub账号认证，再克隆到所用Agent的skills目录。以Codex为例：

```powershell
gh auth login
git clone https://github.com/leo2197/experiment-report-skill.git "$HOME/.codex/skills/experiment-report"
python -m pip install -r "$HOME/.codex/skills/experiment-report/requirements.txt"
```

若该目录已有自己的安装，先保留本地配置，并选择新的空目录检出；不要直接覆盖已有技能。也可先克隆到任意开发目录，再按Agent支持的方式安装或链接。WorkBuddy使用自己的skills目录。

Python建议3.10或更新版本；Java等代码另需对应工具链。最终Word必须通过可用的Word或LibreOffice导出并逐页检查，截图渲染脚本不替代文档分页核验。

## 文件入口

- `SKILL.md`：技能入口和执行要求。
- `scripts/parse_template.py`：读取模板结构。
- `scripts/runner.py`：实际编译/运行并保存输出。
- `scripts/shots.py`、`scripts/render.py`：在用户允许时排版源码/日志图片，不能冒充IDE现场截图。
- `scripts/build_report.py`：保留模板并按内容配置插入答案、表格、图及说明。
- `scripts/validate_workflow.py`：隔离回归。
- `references/`：内容格式、目录规范、图文解释、NLP流程与现场截图规则。

共享版本不包含个人报告、数据、缓存或真实身份。个人资料可写入 `references/user-profile.local.md`，该文件不会进入Git；Agent在读共享说明后优先采用这个本地配置。本次用户提供的信息优先。

## 协作与验证

仓库为私有，所有者为`leo2197`，共同维护者为`icdi24`（需要接受邀请）。双方使用各自账号，不共享密码或令牌。通常在修改前先拉取远端，修改后运行回归再提交：

```powershell
git pull --ff-only
python scripts/validate_workflow.py
git add SKILL.md scripts references README.md requirements.txt .gitignore
git commit -m "Describe the skill change"
git push
```

两人同时修改时可使用各自分支与Pull Request。个人信息、报告、数据和临时日志留在本地，不加入仓库。NLP实测结果仍需在具体实验项目中验证，本技能的结构回归不代表任何模型实验已完成。

已合并 icdi24/doc-sorting 的 DOCX 扫描、局部插入、XML 规则排版、结构校验与 Word/PDF 渲染工具。入口见 SKILL.md 的“已有报告补全与排版”；assets 为可调整规则模板。编辑器插入适配器需本地 WorkBuddy SDK，其他工具可独立使用。

2.0 将 doc-sorting 作为已有报告修订流程和新报告的最终排版核验步骤。安装目录建议命名为 experiment-report-skill2-0，与 SKILL.md 标识一致。
