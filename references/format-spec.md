# 版式规范与实现映射

本文件是排版脚本和校验脚本的共同依据。改规范先改这里，再改 `config.yaml`。

## 一、规格表

| 项目 | 规格 | 换算 |
|---|---|---|
| 纸张 | A4，210 × 297 mm | 11906 × 16838 twips |
| 上边距 | 3.7 cm | 2098 twips |
| 下边距 | 3.5 cm | 1984 twips |
| 左边距 | 2.8 cm | 1587 twips |
| 右边距 | 2.6 cm | 1474 twips |
| 版心 | 156 × 225 mm | 由上面四项自动得出 |
| 标题 | 方正小标宋简体，2 号（22 pt），居中 | `w:sz=44` |
| 一级标题 | 黑体，3 号（16 pt），「一、」 | `w:sz=32` |
| 二级标题 | 楷体_GB2312，3 号，「（一）」 | `w:sz=32` |
| 三级标题 | 仿宋_GB2312，3 号，「1.」 | `w:sz=32` |
| 四级标题 | 仿宋_GB2312，3 号，「（1）」 | `w:sz=32` |
| 正文 | 仿宋_GB2312，3 号，首行缩进 2 字符，两端对齐 | `w:firstLineChars=200` |
| 行距 | 固定值 28 磅 | `w:line=560 w:lineRule=exact` |
| 段前段后 | 0 | `w:before=0 w:after=0` |
| 页码 | 宋体，4 号（14 pt），阿拉伯数字 | `w:sz=28` |
| 页脚距边界 | 2.8 cm | 1587 twips |

## 二、页码位置

- 版心下边缘距页面下边 3.5 cm，页码基线约在版心下 0.7 cm 处，因此页脚距边界取 2.8 cm。
- 奇数页：右对齐，右缩进 1 字（14 pt = 280 twips）。
- 偶数页：左对齐，左缩进 1 字（280 twips）。
- 奇偶页不同：`settings.xml` 写 `<w:evenAndOddHeaders/>`，并为 `default` 与 `even` 分别提供 footer 部件。
- 页码是域，不是静态数字：`<w:fldSimple w:instr=" PAGE ">`，缓存的 `1` 只用于不重排的查看器。
- 可选项：`config.yaml` 里 `page_number.dash: true` 输出「— 1 —」的一字线样式（GB/T 9704 排版习惯）。

## 三、层级编号

| 层级 | 形态 | 示例 |
|---|---|---|
| 一级 | 中文数字 + 顿号 | 一、二、三、 |
| 二级 | 全角括号 + 中文数字 | （一）（二） |
| 三级 | 阿拉伯数字 + 英文句点 | 1. 2. 3. |
| 四级 | 全角括号 + 阿拉伯数字 | （1）（2） |

规则：

1. 下一级编号在当前上级内重新计数；上级换了，下级归零。
2. 编号与标题文字之间不留空格（「一、背景」而不是「一、 背景」）。
3. 正文段落即使以「1.」开头，也不会被当成三级标题——层级由段落样式决定，不由文字决定。

## 四、OOXML 关键点

生成时用到的元素，排错时对照：

| 需求 | XML |
|---|---|
| 页面尺寸 | `w:sectPr/w:pgSz w:w w:h` |
| 页边距 | `w:sectPr/w:pgMar w:top w:bottom w:left w:right w:footer` |
| 奇偶页不同 | `w:settings/w:evenAndOddHeaders`（必须排在 `w:compat` 之前） |
| 奇偶页脚引用 | `w:sectPr/w:footerReference w:type="default"` / `"even"` |
| 中文字体 | `w:rPr/w:rFonts w:eastAsia`，同时设 `w:ascii w:hAnsi w:cs` |
| 字号 | `w:rPr/w:sz w:val`（半磅，16pt → 32） |
| 首行缩进 | `w:pPr/w:ind w:firstLineChars="200" w:firstLine="640"` |
| 固定行距 | `w:pPr/w:spacing w:line="560" w:lineRule="exact"` |
| 页码域 | `w:fldSimple w:instr=" PAGE "` |

## 五、段落样式

生成器为每类段落建立具名样式，校验器据此识别层级，避免靠字体或正则猜测：

| 样式名 | 用途 |
|---|---|
| `GW标题` | 文章标题 |
| `GW一级` … `GW四级` | 四个层级标题 |
| `GW正文` | 正文段落 |

用 Word 手工编辑时请保留这些样式名，否则 `check_format.py` 会报「无法识别段落类型」。

## 六、边界情况

| 情况 | 处理 |
|---|---|
| 标题超过一行 | 在标题里用 `|` 指定断行位置，脚本按段断行；未指定时由 Word 自动折行，需人工检查是否「词意完整」 |
| 标题含英文/数字 | 仍用方正小标宋；`w:ascii` 与 `w:eastAsia` 同字体 |
| 只有一级标题 | 二级、三级计数器不启动，不影响校验 |
| 文档超过 2 页 | 页码自动递增；偶数页用 even 页脚 |
| 字体未安装 | `build_docx.py` 回退华文中宋并提示；`check_format.py` 判 FAIL，提醒安装 |
| WPS 打开 | 页码域与奇偶页脚均兼容；如显示异常，另存为 docx 再生成 |

## 七、校验口径

`check_format.py` 的容差：

- 尺寸：±0.02 cm
- 字号：±0.2 pt
- 缩进：±0.2 pt

判定失败项：页边距、标题字体字号居中、层级字体字号编号、正文格式、页码域与奇偶页、素材标记残留、标题字体安装情况。

## 脚注

| 属性 | 规格 |
|---|---|
| 中文字体 | 楷体_GB2312 |
| 西文字体 | Times New Roman |
| 字号 | 小四号（12pt） |
| 行距 | 单倍，段前段后 0 |
| 缩进 | 无首行缩进 |
| 序号 | 上标，随正文引用顺序自动编号 |

由 `scripts/footnotes.py` 在生成 docx 后写入 OOXML（`word/footnotes.xml`），
字体字号取自 `config.yaml` 的 `fonts.footnote` 与 `sizes_pt.footnote`。
