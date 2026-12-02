# 安装位置与外部依赖（换机器时只改这一个文件）

> 本 skill 的其他文档只写「相对 skill 根」这类抽象指代；
> 安装位置填法与可选外部依赖统一登记在这里，换电脑 / 分享给别人时只动本文件。

## 零、本 skill 位置

本 skill 可放在任意目录独立运行。下表用 `<SKILL_ROOT>` 代指 SKILL.md 所在目录（即本文件的上一级目录）：

| 用途 | 路径 |
|---|---|
| skill 根 | `<SKILL_ROOT>` |
| 一键盘门禁 | `<SKILL_ROOT>/scripts/gates.py` |
| docx/xlsx/csv → Markdown | `<SKILL_ROOT>/scripts/to_md.py` |
| 脚本自测 | `<SKILL_ROOT>/evals/run_regression.py` |
| 进度模板 | `<SKILL_ROOT>/templates/MM-进度.md` |
| 建模模板 | `<SKILL_ROOT>/templates/建模-Qn.md` |

填法：把 `<SKILL_ROOT>` 换成本机实际目录，例如用户目录下的 `skills/running-mathmodeling-workflow`。Windows 路径用正斜杠或双反斜杠都可以。

`gates.py` 会按以下顺序查找 `freeze_numbers.py` / `latex_gate.py`：先在本 skill 的 `scripts/`，再在同级 `../writing-modeling-latex-paper/scripts/`，最后在用户目录下的 skills 目录兜底。三处都没有时，`gates.py` 退出码为 3（前置缺失），此时仍可单独使用 `to_md.py` 与两个模板。

## 一、外部脚本依赖（可选）

| 用途 | 说明 |
|---|---|
| PDF → Markdown | 推荐 MinerU（需自行申请 token）或任意 PDF→MD 工具，产物须保留 `images/` 目录与相对路径 |
| 数字冻结 / 整篇门禁 | 由 `writing-modeling-latex-paper` skill 提供 `freeze_numbers.py` 与 `latex_gate.py`；未安装时门禁只能跑到静态检查 |
| LaTeX 编译 | 需安装 TeX Live 或 MiKTeX（含 `xelatex`、`latexmk`） |

Python 要求：3.9 及以上。`to_md.py` 与 `gates.py` 的静态检查只依赖标准库，不需要 pip 安装任何包。

## 二、写作母本（可选，只读参考）

`建模-Qn.md` 的格式与推导口径、论文章节骨架、绘图模板与配色均可由用户用自己的范文替换，本包不附带任何母本文件。

## 三、并行/可替代的数模 skill

以下 skill 与本包功能互补，按需选用，不是运行前提：

| skill | 何时借 |
|---|---|
| `writing-modeling-latex-paper` | 门禁脚本的实现方（`freeze_numbers.py` / `latex_gate.py`）；未安装时门禁只能跑到静态检查 |
| 任一 PDF→Markdown 工具 | 推荐 MinerU；产物须保留 `images/` 目录与相对路径，别自己写 PDF 解析 |
