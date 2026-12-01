# 公文调研信息写作 Agent

面向**人民银行内部审计**的公文调研信息写作技能：检索素材 → 人工确认 → 起草润色 → 公文排版 → 质量把关，产出可直接使用的 `.docx`。

## 能力

| 能力 | 实现 |
|---|---|
| 检索并整理素材，列清单交人确认 | `references/material-protocol.md` + 对话闸门 |
| 按公文体润色 | `references/style-guide.md` |
| 按版式排版 | `scripts/build_docx.py`，字体字号页边距页码全部落地 |
| 版式机器校验 | `scripts/check_format.py`，60+ 项逐条检查 |
| 文本质量检查 | `scripts/quality_lint.py`，口号词、引用覆盖、结构完整性 |
| 仿照范文学习 | `scripts/learn_templates.py` + `references/learned-style.md` |
| 按大纲成文 | `scripts/outline_mode.py` + `quality_lint.py --outline` |
| 任务归档与 GitHub 同步 | `scripts/new_task.py` + `github-sync` |

## 安装

技能通过目录联接挂到 DSH 技能目录，改代码即时生效：

```bat
mklink /J "C:\Users\Administrator\.dsh\skills\gongwen-audit" "D:\公文调研信息写作Agent"
```

已安装时无需重复。验证：新开会话，技能列表中出现 `gongwen-audit`。

## 快速开始

```bat
cd /d D:\公文调研信息写作Agent

python scripts\new_task.py --title "内部控制视角下审计整改质效提升" --length 1800
python scripts\outline_mode.py --outline 大纲.md --length 1800   :: 已有大纲时用这个
python scripts\learn_templates.py          :: 有范文时先跑
python scripts\build_docx.py tasks\<目录>\04-定稿.md -o tasks\<目录>\05-调研信息.docx
python scripts\check_format.py tasks\<目录>\05-调研信息.docx
python scripts\quality_lint.py tasks\<目录>\04-定稿.md --materials tasks\<目录>\01-素材清单.md
```

## 目录

```
SKILL.md                 技能入口（Agent 读）
config.yaml              版式与默认参数
references/              规则库：流程、版式、文风、内审角度、质检、素材协议
scripts/                 生成与校验脚本
assets/task-template.md  任务卡模板
templates/               范文（不入库）
corpus/                  检索统计（不入库）
tasks/                   任务产物（不入库）
docs/                    设计说明与计划
```

## 版式参数

改 `config.yaml` 即可。默认：A4，上 3.7 / 下 3.5 / 左 2.8 / 右 2.6 cm；标题 2 号方正小标宋；正文仿宋 3 号、固定行距 28 磅；页码宋体 4 号、奇右偶左各空一字、位于版心外。

## GitHub 同步

仓库别名 `gongwen` 需在 `~/.dsh/skills/github-sync/repos.json` 中登记：

```json
"gongwen": {
  "path": "D:\\公文调研信息写作Agent",
  "remote": "weifanshi/gongwen-audit",
  "default_branch": "main"
}
```

拉取 / 推送：

```bat
python %USERPROFILE%\.dsh\skills\github-sync\scripts\gh.py pull gongwen
python %USERPROFILE%\.dsh\skills\github-sync\scripts\gh.py push gongwen --tag v1.0.0
```

**入库范围**：技能代码、任务稿（`tasks/`）、检索素材与统计（`corpus/`）都可以上传；**只有参考范文及其衍生内容不入库**——`templates/`、`references/learned-style.md`、`corpus/template-stats.md`。`.gitignore` 已覆盖，禁止 `git add -f`。

## 依赖

- Python 3.10+，`python-docx`、`PyYAML`
- 中文字体：方正小标宋简体（标题）、黑体、楷体_GB2312、仿宋_GB2312、宋体
- 可选：Microsoft Word（仅用于导出 PDF 目检）

## 已知限制

- 方正小标宋为商业字体，需自行取得授权；缺失时脚本回退华文中宋并提示。
- 页码域在部分阅读器中显示缓存值，用 Word 打开会自动更新。
- 素材确认是人工环节，脚本只能拦截「未确认」，不能判断事实真假。
