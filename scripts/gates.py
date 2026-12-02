#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""数模工作流一键门禁：一个命令跑完全部检查，不用记 --project/--results 该指哪。

用法（在项目根下）：
    python gates.py                 # 只做静态检查（不编译，最快）
    python gates.py --compile       # 加上两遍 xelatex 编译
    python gates.py --anon --min-pages 20
    python gates.py --root D:/某项目

它做三件事：
  1. 自动识别工作目录布局（paper/main.tex、results/、figures/、code/）
  2. 依次调用 freeze_numbers.py（数字冻结 + 裸数字）和 latex_gate.py（编译/图表/引用/篇幅）
  3. 汇总成一张表，给出唯一 PASS/FAIL 和**可直接粘贴的修复命令**

退出码：0 = 全 PASS；2 = 有 FAIL；3 = 前置缺失（没结果/没主文件）。
"""
import argparse, json, os, re, subprocess, sys

try:
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    sys.stderr.reconfigure(encoding='utf-8', errors='replace')
except Exception:
    pass

HERE = os.path.dirname(os.path.abspath(__file__))
# 同目录优先（本 skill 自带），否则用 writing-modeling-latex-paper 的脚本
CANDIDATE_SCRIPTS = [
    os.path.join(HERE, 'freeze_numbers.py'),
    os.path.join(HERE, 'latex_gate.py'),
    os.path.join(HERE, '..', '..', 'writing-modeling-latex-paper', 'scripts', 'freeze_numbers.py'),
    os.path.join(HERE, '..', '..', 'writing-modeling-latex-paper', 'scripts', 'latex_gate.py'),
]


def find_tool(basename):
    """在已知位置里找脚本；都没有就返回 None。"""
    for c in CANDIDATE_SCRIPTS:
        if os.path.basename(c) == basename and os.path.isfile(os.path.normpath(c)):
            return os.path.normpath(c)
    # 兜底：常见 Agent 的 skills 目录（环境变量 SKILLS_DIR 优先，可用 os.pathsep 分隔多个）
    roots = []
    if os.environ.get('SKILLS_DIR'):
        roots += os.environ['SKILLS_DIR'].split(os.pathsep)
    roots.append(os.path.expanduser('~/.claude/skills'))
    # 用户目录下任何一层名为 skills 的目录（覆盖各家 Agent 的默认安装位置）
    home = os.path.expanduser('~')
    for base in (os.path.join(home, 'AppData', 'Local'), os.path.join(home, '.config'), home):
        if os.path.isdir(base):
            for name in sorted(os.listdir(base)):
                cand = os.path.join(base, name, 'skills')
                if os.path.isdir(cand):
                    roots.append(cand)
    for root in roots:
        p = os.path.join(root, 'writing-modeling-latex-paper', 'scripts', basename)
        if os.path.isfile(p):
            return p
    return None


def detect_layout(root):
    """返回布局字典：main、paper_dir、results、figures、code。"""
    main = None
    for cand in ('main.tex', 'paper/main.tex', 'tex/main.tex', 'latex/main.tex'):
        p = os.path.join(root, cand)
        if os.path.isfile(p):
            main = p
            break
    if not main:
        for dirpath, dirnames, fs in os.walk(root):
            dirnames[:] = [d for d in dirnames if not d.startswith('.') and d not in ('node_modules', 'qa')]
            for f in sorted(fs):
                if f.endswith('.tex') and 'generated' not in dirpath:
                    main = os.path.join(dirpath, f)
                    break
            if main:
                break
    paper_dir = os.path.dirname(main) if main else os.path.join(root, 'paper')
    out = {'main': main, 'paper_dir': paper_dir}
    for name in ('results', 'figures', 'code', '文献', '题目', 'data'):
        for base in (root, paper_dir):
            p = os.path.join(base, name)
            if os.path.isdir(p):
                out[name] = p
                break
        else:
            out[name] = None
    return out


def run(cmd, cwd):
    print('\n$ ' + ' '.join(f'"{c}"' if ' ' in c else c for c in cmd))
    r = subprocess.run(cmd, cwd=cwd, capture_output=True, text=True,
                       encoding='utf-8', errors='replace')
    out = (r.stdout or '') + (r.stderr or '')
    print(out.rstrip())
    return r.returncode, out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--root', default='.', help='项目根（默认当前目录）')
    ap.add_argument('--compile', action='store_true', help='跑两遍 xelatex（默认只静态检查）')
    ap.add_argument('--no-compile', action='store_true',
                    help='（兼容写法）显式声明不编译；与默认行为相同')
    ap.add_argument('--anon', action='store_true')
    ap.add_argument('--min-pages', type=int, default=0)
    ap.add_argument('--max-pages', type=int, default=0)
    ap.add_argument('--allow-many', action='store_true')
    a = ap.parse_args()

    root = os.path.abspath(a.root)
    if not os.path.isdir(root):
        print(f'\n[gates] FAIL：--root 指向的目录不存在：{root}')
        print('  检查路径拼写，或省略 --root 在项目根下运行。')
        return 3
    lay = detect_layout(root)

    print('=' * 62)
    print(f'项目根   : {root}')
    print(f'主文件   : {lay["main"] or "（未找到 .tex）"}')
    for k in ('results', 'figures', 'code'):
        print(f'{k:9}: {lay[k] or "（无）"}')
    print('=' * 62)

    if not lay['main']:
        print('\n[gates] FAIL：没有 .tex 主文件，先在 paper/ 下建 main.tex。')
        return 3
    if not lay['results']:
        print('\n[gates] FAIL：没有 results/，编程手还没跑出结果——不要开始写论文数字。')
        return 3

    freeze = find_tool('freeze_numbers.py')
    gate = find_tool('latex_gate.py')
    if not freeze or not gate:
        print(f'\n[gates] FAIL：找不到门禁脚本。期望 freeze_numbers.py / latex_gate.py 在：')
        print(f'  {os.path.normpath(os.path.join(HERE, "..", "..", "writing-modeling-latex-paper", "scripts"))}')
        return 3
    print(f'\n使用脚本：\n  freeze = {freeze}\n  gate   = {gate}')

    codes = {}
    # 1) 数字冻结 + 裸数字（strict）
    cmd = [sys.executable, freeze, '--project', root, '--strict']
    if a.allow_many:
        cmd.append('--allow-many')
    codes['freeze'], freeze_out = run(cmd, root)

    # 2) 整篇门禁
    cmd = [sys.executable, gate, '--project', root, '--anon' if a.anon else None,
           f'--min-pages={a.min_pages}' if a.min_pages else None,
           f'--max-pages={a.max_pages}' if a.max_pages else None,
           None if a.compile else '--no-compile']
    cmd = [c for c in cmd if c]
    codes['gate'], gate_out = run(cmd, root)

    # ---- 汇总 ----
    print('\n' + '=' * 62)
    print('汇总')
    print('=' * 62)
    names = {'freeze': '数字冻结 + 裸数字（G5）', 'gate': '整篇门禁（G7）'}
    for k, v in codes.items():
        print(f'  {"PASS" if v == 0 else "FAIL"}  {names[k]}')

    if all(v == 0 for v in codes.values()):
        print('\n[gates] ✅ 全部 PASS')
        print('\n建议下一步：')
        if not a.compile:
            print('  python gates.py --compile --anon --min-pages 20   # 交稿前跑一次真编译')
        return 0

    print('\n[gates] ❌ 有 FAIL。修复顺序（改完重跑本命令）：')
    # 按 gate 报告里的 check 名给对症的修法，顺序 = 从致命到次要
    def has(name):
        return re.search(r'FAIL\s+' + name + r'\b', gate_out) is not None

    tips = []
    if '疑似手打结果数字' in freeze_out or 'strict: FAIL' in freeze_out:
        tips.append('正文里的结果数字改成 \\res{键} 或 \\resXxx，键名见 freeze 输出的箭头提示')
    if has('res_key_syntax'):
        tips.append('\\res{...} 的键名里不能有反斜杠（常见是写成 q1.best\\_obj），改回 q1.best_obj')
    if has('res_keys_defined'):
        tips.append('正文用了 results 里没有的键：照抄 freeze 输出的 \\res{...}，或先在 results/*.json 里补这个字段')
    if has('no_placeholders'):
        tips.append('??占位符?? 还留在正文里：全部替换成真实内容或删掉')
    if has('compile_errors'):
        tips.append('编译报错：cd 到主文件目录跑 xelatex -interaction=nonstopmode 看第一条 ! ')
    if has('compile_undefined_refs'):
        tips.append('引用没闭合：\\ref/\\cite 指向的 label 没定义，或需要再跑一遍 xelatex（交叉引用要两遍）')
    if has('figures_intact'):
        tips.append('图片文件不完整（截断/下载中）：重新导出该图；PNG 必须是 PNG 结尾有 IEND 的完整文件')
    if has('figures_exist'):
        tips.append('图路径：主文件在 paper/ 时用 \\graphicspath{{../figures/}}，或把图放 paper/figures/')
    if has('res_macros_used'):
        tips.append('正文至少要引用一个数字宏：先跑 freeze_numbers.py（gates 已自动跑过），再把一个结果数字改成 \\res{键}')
    if not tips:
        tips.append('看上面各步骤的 FAIL 行，逐条改')
    seen = set()
    n = 0
    for t in tips:
        if t in seen:
            continue
        seen.add(t)
        n += 1
        print(f'  {n}. {t}')
    return 2


if __name__ == '__main__':
    sys.exit(main())