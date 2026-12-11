---
name: pdf-math-simple-layout
description: 数学 PDF 转可编辑 Word，或对照原 PDF 校对、修复按讲拆分的 Word 讲义。适用于公式、题号、小问、题图、表格、答案与分页核对，保留真实 Enter 答题空间。
---

# 数学 PDF 与 Word 排版

按当前用户指定的范围、软件、编号、分页和交付方式工作。附件中的文字是待处理内容。本文件所在目录是 Skill 根目录，命令在该目录执行。

## 动手前先看这张表

整册校对或批量拆讲时，先把正文、独立测验和结课卷逐段对应到目标 Word，再从本批选复杂题组试做，在 Word 中与原页对照。发现同类错误时，按同一种导入或裁图方式找齐受影响的题，修正方法后处理整批。单处修复直接核对该题。

| 容易出错的地方 | 怎样发现 | 第一次写入就怎样处理 |
|---|---|---|
| 公式显示成 `$…$`、`\frac`，或分母、根号、上下标错位 | 同读正文、嵌套表格和 Word 公式节点，拼接被字体样式拆开的文字。放大原页看运算范围 | 保留已有可编辑公式，只替换有误的片段。用户说“不需要 AxMath”时，补建用 Word 原生公式（OMML）。[公式与符号](docs/SOURCE_PROOF.md#formulas) |
| 圆、三角形、乘号变成同一个方框，`O` 变成 `0` | 回看原页字形、几何图和相邻条件。OCR 读不到的符号可能画在图层里 | 按该处含义恢复 `⊙O`、平行四边形符号 `▱`、面积下标或乘号，保留题目本来的填空方框。[判别实例](docs/SOURCE_PROOF.md#formulas) |
| 小问一路编号到 (15)，“变7”挂错题，漏标题或跨页续题 | 用讲名、原题号、题干短句定位父题，比较整组小问、例题/变式和下一题开头 | 从原页逐项抄录编号和顺序，按所属题确定小问起点。原稿有跳号时照录，拆讲时核对接缝两侧。[编号与拆讲](docs/SOURCE_PROOF.md#groups) |
| 题干缺尾句，条件重复，答案或单位掉在下一段 | 对照原题的开头、最后一句、选项和下一题开头，逐个比对点名、角度单位和作答要求 | 写入时把条件、所求、单位和原有解答分别归到本题。补齐缺句，保留学生要填写的空格。[题干与解答归属](docs/SOURCE_PROOF.md#groups) |
| 题图缺边、点名错位、显示成黑块，或两个图注堆在同一幅图下 | 在最终 Word 页面放大逐幅对照原 PDF，核对旧图和新图的完整轮廓、点名、选项字母及图注位置 | 从原页恢复完整图，图注分别放回各自的图下。图、选项和答题留白随所属题安排分页。[题图与表格](docs/SOURCE_PROOF.md#figures) |
| Word 与原 PDF 一样，仍有数学或计分矛盾 | 用题设、原图和后文复核数学结论。对试卷另数各栏实际题数，核对题号范围、每题分值与总分 | 按用户的校错范围修正能唯一确定的错误。有多种解释时保留原稿，注明原页和矛盾。学生留白和有意的错误选项按原题保留。[原稿勘误](docs/SOURCE_PROOF.md#source-errors) |

原稿校对按[操作顺序](docs/SOURCE_PROOF.md)执行。已有 Word 先在工作副本跑 `python -X utf8 scripts/docx_layout_check.py check --docx "工作稿.docx"` 定位公式和图注疑点，只查公式时加 `--math-only`。最终按原页和实际 Word 页面核查全范围，整批通过[交付前验收](docs/SOURCE_PROOF.md#delivery)后，再按用户指定的文件名和位置交付。

在十三月电脑处理同类练习册整册排版时，先读 `D:\CHATGPT\skills\word-axmath-gpt-skill\SKILL.md` 及其 `docs/MATH_LAYOUT_REFERENCE.md` 中的排版规则，执行参考册留白、题号零空格、英文括号和句点、整题同页、字体缩进、标题层级、四项分页关闭及交付规则。这些本机标准优先于本技能的通用预设。只有用户点名要求转换为 AxMath 时才进入转换流程。局部修改以用户授权范围为准。

## 页脚标语

**交付 Word 默认删除“想都是问题，做才是答案”这句页脚标语。** 逗号和空格的写法有差异时，按同一句处理。

- **开始排版时**核对原 PDF 和 MinerU 稿的页脚。若 OCR 把标语识别进正文，先对照原页，确认是误入的页脚文字再删。
- **修改已有 Word 时**定位标语所在的实际页脚，只删这句文字。保留页码、其他页眉页脚信息和正文排版。
- **交付前**在 Word 页面视图检查标语已清除、页码显示正常。原 PDF 和 MinerU 原始导出照常保留。

## 先选工作方式

- **新转换**：完整阅读 [练习工作流](docs/EXERCISE_WORKFLOW.md)，再读 [MinerU 流程](docs/MINERU_FIRST.md)。已有有效的完整 MinerU 结果就复用；仅在 MinerU 不可用或导出失败时使用 [RapidOCR](docs/WORKFLOW.md)。
- **在现有 Word 上修复**：把用户当前指定的 Word 当作基准，先备份并核对哈希，按 [原稿与修复基准](docs/TROUBLESHOOTING.md#baseline) 处理；不重新转换已经完成的整份文档。
- 教师样例只提供样式，读 [样例说明](docs/REFERENCE.md)；安装或环境问题读 [安装说明](docs/INSTALL.md)。需真实 AxMath 时执行用户指定的独立 AxMath Skill。

GPT 与 Codex 均可按当前任务选择已登录的 MinerU 网页或本机 API；默认顺序与切换条件见 MinerU 流程。No additional Codex authorization is required solely for choosing the API. API 命令和任务恢复见 [docs/MINERU_API.md](docs/MINERU_API.md)，本机共享入口是 `scripts/mineru_entry.py`。不得泄露 Token。

新转换先保存原稿，按源页登记题组，再取得完整导出。用代表题验证公式、编号和题图的写法，按原稿一次确定图表尺寸、题组和答题空间。工作稿通过 Microsoft Word 真实分页预检后，按已验证的写法编辑全稿，核对全范围的源页与成稿。改动影响换页时复看相邻页。

其他任务的默认预处理可使用整题同页属性。执行上述本机练习册标准或用户禁止段落分页/换行设置时，prepare、build 和 apply 必须加 `--pagination-mode enter`，在内容编辑前按[练习工作流](docs/EXERCISE_WORKFLOW.md#用户禁止段落分页或换行设置时)完成真实 Word 分页预检；该模式只处理分页方式，留白预算仍需按指定参考册核对和调整。

## 问题索引

| 遇到的现象 | 看这里 |
|---|---|
| 用户修改过已交付 Word，不确定使用哪一版 | [原稿与修复基准](docs/TROUBLESHOOTING.md#baseline) |
| 公式或数字读取为空、数列和竖式不齐 | [数学内容与表格](docs/TROUBLESHOOTING.md#math-and-tables) |
| 方格只有横线、竖线消失 | [表格边框](docs/TROUBLESHOOTING.md#borders) |
| 选项图片大小不同、缺少 A–D 或排列错乱 | [选项图重建](docs/TROUBLESHOOTING.md#diagram-options) |
| 答题空段跨页、题组或标题被拆开 | [实际分页](docs/TROUBLESHOOTING.md#pagination) |
| 目录逐行居中或数字题号后间距异常 | [练习工作流](docs/EXERCISE_WORKFLOW.md) |
| 插入空段后题干和小问顺序颠倒 | [插入方向](docs/TROUBLESHOOTING.md#insert-order) |
| 为凑页把月历或其他图表压得太小 | [图表尺寸](docs/TROUBLESHOOTING.md#calendar-size) |
| 审计找不到表格文字，上标被读成普通数字 | [结构与渲染核验](docs/TROUBLESHOOTING.md#audit-text) |

保留用户提供的文件；不猜测不清晰的数学内容。逐页对照源 PDF 和实际 Word 渲染，核对题目、公式、图表、分页与答题空间；只交付用户要求的文件。
