# MathFlow

> 数模赛题分阶段工作流 Skill · 仓库名 `mathflow-skills` · skill 名 `mathflow`

数模赛题分阶段工作流 Skill —— 把一支数模队伍从读题到交稿的完整流程固化为 Agent 可执行的工作流。

拿到题目文件（PDF / Word / Excel / CSV）后，按 **S0 → S7** 八个阶段推进，每个阶段结尾停下等你确认，三份产物（建模文档、代码与结果、论文）分属三个角色，互不越界。

## 为什么需要它

直接对 Agent 说"帮我把这道题做完"，通常会得到一份建模、代码、论文混在一起的输出：论文里的数字和代码跑出来的对不上，图是按指标现画的，文献是编的。本 skill 把这些问题用流程和脚本堵死：

| 问题 | 本 skill 的做法 |
|---|---|
| 论文数字与代码结果对不上 | 正文数字一律写 `\res{键}` 宏，由 `freeze_numbers.py` 从 `results/*.json` 生成；门禁脚本扫描手打数字 |
| 图是按指标现画的 | 图只能来自 `figures/`，由 `code/` 跑出；论文手不许画图 |
| 没读过的文献被引用 | S2 必须给检索式 + 完整题录（作者、期刊、年卷期、DOI），没检索到就明说 |
| 建模没定稿就开跑代码 | 分叉点固定在 `建模-Qn.md` 定稿；定稿前严格串行 |
| 多问串线、跳问 | 每问关账三条判据（results + figures 存在、论文对应节已填、门禁 PASS），关账前不开下一问 |

## 阶段地图

```
S0 题目入库 → S1 背景解读 → ┌ S2 建模思路 → S3 建模.md → S4 编程手 → S5 可视化 → S6 论文手 ┐
                            └────── 每一问重复一遍，共 N 问 ──────────────────────┘
                                                                  ↓
                                                     S7 收尾统稿（最后一问结束后）
```

| 阶段 | 做什么 | 交付 | 停下等你 |
|---|---|---|---|
| S0 题目入库 | 题目文件转 Markdown，图片整体搬迁，数据附件出字段清单 | `题目/00-题目.md` + `data/字段说明.md` | 确认题目读全 |
| S1 背景解读 | 讲行业背景、工程问题、数据情况、各问逻辑；英文先译中 | 背景解读 | 说"分析问题一" |
| S2 建模思路 | 数据预处理思路 + 2–4 种模型对比 + 推荐 + 文献检索式与题录 | 思路对比 + 文献清单 | 选定方案或喂论文 |
| S3 建模.md | 提炼公式、假设、数据处理、验证方式，写成 8 节骨架 | `建模-Qn.md` | 说"交编程手" |
| S4 编程手 | 建模→代码映射 + 算法候选 + 算法文献 → 写代码真跑 | `code/qn.py` + `results/qn.json` | 看结果 |
| S5 可视化 | 按映射表选图，300dpi，配色统一，轴带单位 | `figures/qn_*.png` | 说"写论文" |
| S6 论文手 | 从"模型的建立与求解"写起，数字用 `\res{}`，图用 `\includegraphics` | `paper/sections/*.tex` | 说"下一问"或"收尾" |
| S7 收尾统稿 | 逐条过修订清单，跑门禁，出修订对照表 | 修订对照表 + 改后文件 | 交回 |

## 三个角色

| 角色 | 只产出 | 绝不做 |
|---|---|---|
| 建模手 | `建模-Qn.md` | 写代码、写论文 |
| 编程手 | `code/`、`results/*.json`、`figures/*` | 改建模结论、写论文正文 |
| 论文手 | `paper/` 章节 | 现算数字、编造结果 |

`建模-Qn.md` 定稿后三轨并行：编程手开始跑代码，论文手同时写只依赖建模文档的"思路概述 / 公式推导 / 算法步骤"三节，结果节等 `results/qn.json` 落地后再填。

## 目录结构

```
mathflow-skills/
├── SKILL.md                       主指令：阶段地图、门禁、各阶段要点、红旗清单
├── references/
│   ├── modeling-md-spec.md        建模.md 骨架 8 节 + 硬规则 + 反例
│   ├── algorithm-patterns.md      题型→算法对照表、智能算法七步法、参数表模板
│   ├── literature.md              知网 / Scholar / 万方 / arXiv 检索式、五项题录格式
│   ├── paper-writing.md           章节骨架、四段式、语言纪律、收尾修订清单
│   ├── visualization.md           选图映射表、图注标准
│   └── local-paths.md             安装配置：<SKILL_ROOT> 填法、可选依赖
├── scripts/
│   ├── to_md.py                   docx / xlsx / csv → Markdown（纯标准库，无第三方依赖）
│   └── gates.py                   一键门禁：数字冻结 → LaTeX 门禁 → 编译
├── templates/
│   ├── 建模-Qn.md                 建模文档起手模板
│   └── MM-进度.md                 进度看板模板（每题一行：定稿 / 编程中 / 待论文数字 / 关账）
└── evals/
    ├── evals.json                 触发用例
    └── run_regression.py          脚本自测 26 项（--compile 含真编译）
```

## 安装

### 方式一：放进 Agent 的 skills 目录

把整个 `mathflow-skills/` 文件夹复制到你的 Agent skills 目录下（不同 Agent 的默认位置不同，常见为用户目录下的 `skills/` 或 `~/.claude/skills/`），保持 `SKILL.md` 在文件夹根。

### 方式二：项目内就地使用

把文件夹复制到项目根目录任意位置，直接按 `SKILL.md` 里的指令引用即可。脚本用相对路径找到彼此，不依赖安装位置。

### 环境要求

- Python 3.9+，`to_md.py` 与 `gates.py` 的静态检查只依赖标准库
- 可选：TeX Live 或 MiKTeX（`gates.py --compile` 需要 `xelatex`）
- 可选：`writing-modeling-latex-paper` skill（提供 `freeze_numbers.py` / `latex_gate.py`；未安装时 `gates.py` 退出码为 3，`to_md.py` 与模板仍可单独使用）
- 可选：任意 PDF → Markdown 工具（推荐 MinerU，需自行申请 token）

## 快速开始

1. 把题目文件（PDF / docx / xlsx）放进项目目录
2. 对 Agent 说："按工作流做这道题" 或 "帮我分析问题一的建模思路"
3. 每个阶段结束会停下等你一句话确认，确认后进入下一阶段

单独使用转换脚本：

```bash
python scripts/to_md.py 题目.docx              # → 题目/题目.md + 字段说明.md
python scripts/to_md.py 附件.xlsx --out data   # → data/附件.md + data/字段说明.md
python scripts/to_md.py --help
```

跑门禁（需要 `paper/main.tex` 与 `results/`）：

```bash
python scripts/gates.py --root <项目根> --compile --anon --min-pages 20
```

退出码：`0` 全过 / `2` 有 FAIL / `3` 前置缺失（没 `.tex` 或没 `results/`）。

改过脚本后自测：

```bash
python evals/run_regression.py            # 26 项，不编译
python evals/run_regression.py --compile  # 加真编译
```

## to_md.py 能做什么

- docx：段落、标题、列表、表格（含合并单元格与纵向合并）、图片落地、公式转 `$...$`
- xlsx：多 sheet、合并单元格、日期还原、浮点清洗（不加千分位，程序可直接回读）、额外产出 `字段说明.md`（列名、类型、缺失、行数）
- csv：编码自动探测、分隔符识别
- 不处理 PDF，会提示改走 PDF→Markdown 工具
- 纯标准库实现，不需要 python-docx / openpyxl / pandoc

## 门禁脚本检查什么

1. `freeze_numbers.py --strict`：扫 `results/*.json` 生成 `\res{}` 宏文件；扫正文手打数字与不存在的 `\res{键}`
2. `latex_gate.py`：占位符残留、`\ref` / `\cite` / `\includegraphics` 闭包、图文件完整（截断的 PNG 会让 xelatex 硬崩）、匿名检查、页数范围
3. 真跑两遍 xelatex（`--compile`），看退出码 + 日志

## 适用场景

- 数学建模竞赛（国赛、美赛、华为杯、APMCM、MathorCup 等）的完整流程推进
- 课程建模作业、毕业设计中的建模章节
- 需要"建模 → 代码 → 论文"三角色分工的任何研究型任务
- docx / xlsx / csv 转 Markdown 并自动出字段说明

## 不适合的场景

- 想一句话拿到成品论文而不看中间结果 —— 本 skill 每阶段都停下等确认
- 纯理论推导、不需要数据的数学题
- 需要特定商业软件（MATLAB 工具箱、SPSS 等）才能跑的模型 —— 代码部分默认 Python

## License

MIT
