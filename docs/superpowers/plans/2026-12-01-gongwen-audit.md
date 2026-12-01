# 公文调研信息写作 Agent 实施计划

> **For agentic workers:** REQUIRED SUB-SKILL: Use executing-plans to implement this plan task-by-task. Steps use checkbox (`- [x]`) syntax for tracking.

**Goal:** 交付一个 DSH 技能 `gongwen-audit`：从检索素材、人工确认、起草润色到公文化排版与质检，产出符合版式规范的人民银行内部审计调研信息稿。

**Architecture:** 单个 SKILL.md 编排七阶段流程，规则细节放 `references/` 按需加载；排版与校验由 `scripts/` 下的 Python 脚本直接操作 OOXML，避免依赖 Word 手工操作。

**Tech Stack:** Python 3.13、python-docx 1.1.2、PyYAML、PowerShell + Word COM（仅自检导 PDF）、PyMuPDF（目检渲染）、git + github-sync。

**Spec:** `docs/2026-12-01-设计说明.md`

## Global Constraints

- 页面 A4；页边距 上3.7 / 下3.5 / 左2.8 / 右2.6 cm。
- 标题：方正小标宋简体 2号（22pt），居中；缺字体回退华文中宋。
- 一级 黑体三号「一、」；二级 楷体三号「（一）」；三级 仿宋三号「1.」；四级 仿宋三号「（1）」。
- 正文 仿宋三号、首行缩进2字符、行距固定28.9磅。
- 页码 宋体4号，奇偶页不同，奇数右空一字、偶数左空一字，位于版心外。
- 素材未经人工确认不得进正文；正文数据句必须带 `[S#]` 标记，生成 docx 时剥离。
- `templates/`、`corpus/`、`tasks/`、`references/learned-style.md` 永不入库。

## Review Focus

- 标题含英文/数字时字体回退是否正确（应仍为方正小标宋，不跳宋体）。
- 只有一级标题、没有二三级时，编号计数器不得错乱。
- 空段落或只有图片/空格的段落不应被当成标题或正文报错。
- 页码域在 Word 中打开后必须显示实际页号（而非缓存值 1）。
- 素材清单被人工删除某行后，正文仍引用该编号时必须能报错。

---

### Task 1: 仓库骨架与配置

**Files:** Create `.gitignore`, `config.yaml`, `docs/`（已存在设计说明）

- [x] 写 `.gitignore`，覆盖 templates/、corpus/、tasks/、learned-style.md、`_*.txt`、`__pycache__/`、`*.tmp`
- [x] 写 `config.yaml`（版式、字体、字号、行距、页码开关、默认篇幅）
- [x] `git init` + 首次提交
- [x] 验证：`git check-ignore -v templates/x.docx` 命中、`git ls-files` 不含 templates

### Task 2: 共享模块与 docx 生成器

**Files:** Create `scripts/common.py`, `scripts/build_docx.py`

- [x] `common.py`：加载 config、cm→EMU、设置中英文字体、设置首行缩进字符数、中文数字转换、标题编号规范化
- [x] `build_docx.py`：解析 Markdown 五级标题与正文，生成 docx；页边距、行距、奇偶页脚、PAGE 域、`evenAndOddHeaders` 全部落地
- [x] 验证：用样例 md 生成 `tasks/_smoke/out.docx`，`python -c` 打开确认段落数、字体、页边距

### Task 3: 版式校验器

**Files:** Create `scripts/check_format.py`

- [x] 校验页边距/纸张、标题字体字号居中、四级标题字体与编号连续性、正文缩进与行距、奇偶页脚与页码域、`[S#]` 残留
- [x] 输出逐项 PASS/FAIL 表，失败退出码 1
- [x] 验证：对正确 docx 全 PASS；手工把页边距改成 3.0cm 后必须 FAIL

### Task 4: 文本质量检查

**Files:** Create `scripts/quality_lint.py`

- [x] 统计字数/段长/句长，口号词密度，数据句引用覆盖率，三段式结构完整性，建议句可操作性
- [x] 硬性项失败退出码 1，并给出可执行修改建议
- [x] 验证：带 `[S#]` 的样例通过；删除标记后报覆盖率不足

### Task 5: 任务工作区与范文学习

**Files:** Create `scripts/new_task.py`, `scripts/learn_templates.py`, `assets/task-template.md`

- [x] `new_task.py`：建 `tasks/YYYYMMDD-标题/`，写入任务卡
- [x] `learn_templates.py`：扫描 templates/ 的 docx/md/txt，输出字数、层级、段长、句长、高频词、首末段样本到 `corpus/template-stats.md`
- [x] 验证：无范文时给出明确提示；放一篇范文后统计正确

### Task 6: 技能文档与安装

**Files:** Create `SKILL.md`, `README.md`, `references/{workflow,format-spec,style-guide,audit-angles,quality-rubric}.md`

- [x] SKILL.md：触发条件、七阶段、三道闸门、硬约束、命令速查
- [x] references：流程细节、版式实现映射、公文语体与禁用词、人行内审写作角度、质检评分表
- [x] 建目录联接 `D:\DSH\skills\gongwen-audit` → 项目根
- [x] 验证：技能出现在会话技能列表；`python scripts/... -h` 均可用

### Task 7: 端到端验收

- [x] 选真实选题，检索公开素材，产出 `01-素材清单.md`
- [x] 起草→润色→排版→质检，全流程跑通
- [x] `check_format.py` 全 PASS；Word 导 PDF 后 PyMuPDF 渲染逐页目检
- [x] 输出质检报告，确认无未确认素材、无编造数据

### Task 8: GitHub 建库与推送

- [x] 用 gh.py 令牌调 API 创建 `weifanshi/gongwen-audit`
- [x] 添加 gh.py 仓库别名 `gongwen`，`push` 成功
- [x] 验证远端文件树不含 templates/tasks/corpus；README 在首页可见
