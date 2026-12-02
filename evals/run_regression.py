#!/usr/bin/env python3
# -*- coding: utf-8 -*-
r"""本 skill 的回归自测：一条命令复现全部"已修 bug"的验证。

    python evals/run_regression.py            # 只跑静态项（快，约 5 秒）
    python evals/run_regression.py --compile  # 加上三次真 xelatex 编译（约 40 秒）

覆盖：
  to_md.py   —— 多文件 / 递归 / --no-images / 不存在 / 旧格式 / PDF / .md 复制 /
                help / 无参 / 同 stem 不覆盖 / 数值非科学计数 / 日期还原 / 字段说明
  gates.py   —— PASS、4 类违规、缺 .tex、缺 results、root 不存在、--no-compile 兼容
  latex_gate —— -file-line-error 错误必 FAIL、坏 PNG 编译必 FAIL、--min-pages 生效、
                无扩展名 \includegraphics 不误报、\res 键带反斜杠给出对症提示

退出码：0 全过；1 有失败。
"""
import argparse
import json
import os
import shutil
import struct
import subprocess
import sys
import tempfile
import zlib
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

SKILL = Path(__file__).resolve().parent.parent
TO_MD = SKILL / "scripts" / "to_md.py"
GATES = SKILL / "scripts" / "gates.py"
PY = sys.executable

RESULTS: list[tuple[str, bool, str]] = []


def check(name: str, ok: bool, detail: str = "") -> None:
    RESULTS.append((name, ok, detail))
    print(f"  {'PASS' if ok else 'FAIL'}  {name}" + (f"   [{detail}]" if detail and not ok else ""))


def run(cmd: list[str], cwd: Path) -> tuple[int, str]:
    r = subprocess.run(cmd, cwd=str(cwd), capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    return r.returncode, (r.stdout or "") + (r.stderr or "")


# ---------------------------------------------------------------- fixtures
PNG_OK = bytes.fromhex(
    "89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c489"
    "0000000a49444154789c63000100000500010d0a2db40000000049454e44ae426082"
)


def broken_png() -> bytes:
    """尾部 IEND 正常但 IDAT 声明长度 > 实际长度：静态查不出来，xelatex 会 libpng Read Error。"""
    def chunk(t: bytes, d: bytes) -> bytes:
        return struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d) & 0xFFFFFFFF)
    sig = bytes.fromhex("89504e470d0a1a0a")
    ihdr = chunk(b"IHDR", struct.pack(">IIBBBBB", 8, 8, 8, 2, 0, 0, 0))
    bad_idat = struct.pack(">I", 64) + b"IDAT" + b"\x00" * 8 + b"\x00" * 4
    return sig + ihdr + bad_idat + chunk(b"IEND", b"")


def make_docx_with_image(path: Path) -> None:
    import zipfile
    doc = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
           ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
           ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
           ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><w:body>'
           '<w:p><w:r><w:t>第一段 含图与表</w:t></w:r></w:p>'
           '<w:p><w:r><w:drawing><wp:inline><a:graphic><a:graphicData>'
           '<a:blip r:embed="rId1"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
           '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>甲</w:t></w:r></w:p></w:tc>'
           '<w:tc><w:p><w:r><w:t>乙</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>')
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006'
            '/relationships/image" Target="media/image1.png"/></Relationships>')
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="png" ContentType="image/png"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-'
          'officedocument.wordprocessingml.document.main+xml"/></Types>')
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("word/document.xml", doc)
        z.writestr("word/_rels/document.xml.rels", rels)
        z.writestr("word/media/image1.png", PNG_OK)


def make_xlsx(path: Path) -> bool:
    try:
        import openpyxl
        import datetime
    except ImportError:
        return False
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "附件1"
    ws.append(["组合", "温度/℃", "转化率/%", "金额", "日期", "备注"])
    ws.append(["组合1", 350, 0.123456789, 1284000.5, datetime.date(2024, 9, 13), "含图/表"])
    ws.append(["组合2", 375, 0.30000000000000004, 98765.4321, datetime.date(2024, 9, 14), None])
    ws.append(["合并表头", None, None, None, None, None])
    ws.merge_cells("A4:B4")
    wb.save(path)
    return True


def make_project(root: Path, body: str, results: dict, figure: bytes | None = PNG_OK,
                 fig_name: str = "q1") -> None:
    (root / "paper").mkdir(parents=True, exist_ok=True)
    (root / "results").mkdir(exist_ok=True)
    (root / "figures").mkdir(exist_ok=True)
    tex = ("\\documentclass[UTF8,fontset=windows]{ctexart}\n"
           "\\usepackage{amsmath,graphicx}\n"
           "\\input{tex/generated/res_macros}\n"
           "\\graphicspath{{../figures/}}\n"
           "\\begin{document}\n" + body + "\n\\end{document}\n")
    (root / "paper" / "main.tex").write_text(tex, encoding="utf-8")
    (root / "results" / "q1.json").write_text(json.dumps(results, ensure_ascii=False), encoding="utf-8")
    if figure is not None:
        (root / "figures" / f"{fig_name}.png").write_bytes(figure)


# ---------------------------------------------------------------- suites
def suite_to_md(tmp: Path) -> None:
    print("\n[1/3] to_md.py")
    src = tmp / "src"
    (src / "sub").mkdir(parents=True)
    S = str(TO_MD)

    make_docx_with_image(src / "img.docx")
    has_xlsx = make_xlsx(src / "t.xlsx")
    (src / "t.csv").write_text("a,b\n1,2\n", encoding="utf-8-sig")
    (src / "sub" / "deep.csv").write_text("x,y\n3,4\n", encoding="utf-8")
    (src / "fake.pdf").write_bytes(b"%PDF-1.4\n")
    (src / "old.doc").write_bytes(b"\xd0\xcf\x11\xe0")
    (src / "keep.md").write_text("# 已存在\n", encoding="utf-8")

    q = tmp / "q"
    q.mkdir()

    # 1 默认抽图
    code, out = run([PY, S, str(src / "img.docx"), "-o", str(q / "images_on")], tmp)
    check("docx 默认抽图", code == 0 and (q / "images_on" / "images").is_dir(),
          out.strip()[-120:])

    # 2 --no-images 生效
    code, out = run([PY, S, str(src / "img.docx"), "-o", str(q / "images_off"), "--no-images"], tmp)
    md = (q / "images_off" / "img.md").read_text(encoding="utf-8") if (q / "images_off" / "img.md").exists() else ""
    check("--no-images 不落地图片",
          code == 0 and not (q / "images_off" / "images").exists() and "未抽取" in md,
          out.strip()[-120:])

    # 3 同 stem 不同扩展不互相覆盖
    if has_xlsx:
        code, out = run([PY, S, str(src / "t.xlsx"), str(src / "t.csv"), "-o", str(q / "same")], tmp)
        names = sorted(p.name for p in (q / "same").glob("*.md")) if (q / "same").exists() else []
        check("同 stem 不静默覆盖", code == 0 and "t.md" in names and any(n.startswith("t_") for n in names),
              f"{names} {out.strip()[-100:]}")
    else:
        check("同 stem 不静默覆盖", True, "跳过：未装 openpyxl")

    # 4 数值不转科学计数 + 日期还原
    if has_xlsx:
        body = (q / "same" / "t.md").read_text(encoding="utf-8") if (q / "same" / "t.md").exists() else ""
        check("大数不用科学计数法", "1284000.5" in body and "e+06" not in body, body[:200])
        check("Excel 日期还原", "2024-09-13" in body, body[:200])
        check("浮点清洗", "0.30000000000000004" not in body, body[:200])
        check("字段说明.md 生成", (q / "same" / "字段说明.md").is_file())
    else:
        for n in ("大数不用科学计数法", "Excel 日期还原", "浮点清洗", "字段说明.md 生成"):
            check(n, True, "跳过：未装 openpyxl")

    # 5 递归目录
    code, out = run([PY, S, str(src), "-o", str(q / "rec")], tmp)
    got = {p.name for p in (q / "rec").glob("*.md")}
    check("批量有跳过时给出汇总告警", "被跳过" in out, out[-120:])
    check("递归产出 deep.md", "deep.md" in got, str(got))
    check("旧格式 .doc 明确拒绝", "旧版二进制格式" in out, out[-120:])
    check("PDF 提示改走转换工具", "PDF→Markdown" in out or "MinerU" in out, out[-120:])

    # 6 不存在
    code, out = run([PY, S, str(src / "nope.docx")], tmp)
    check("不存在的路径非零退出", code != 0, f"exit={code}")

    # 7 .md 原样复制
    code, out = run([PY, S, str(src / "keep.md"), "-o", str(q / "cp")], tmp)
    check(".md 复制保留源文件", code == 0 and (q / "cp" / "keep.md").is_file() and (src / "keep.md").is_file())

    # 8/9 help 与无参
    code, out = run([PY, S, "--help"], tmp)
    check("--help 退出 0", code == 0 and "--no-images" in out)
    code, out = run([PY, S], tmp)
    check("无参数退出 2", code == 2)


def suite_gates(tmp: Path) -> None:
    print("\n[2/3] gates.py（静态）")
    g = tmp / "g"
    g.mkdir()
    ok_results = {"best_obj": 1.796}

    make_project(g / "A", "本文最优目标值为 \\res{q1.best_obj}。", ok_results)
    make_project(g / "B", "本文最优目标值为 1.796。", ok_results)
    make_project(g / "C", "本文最优目标值为 \\res{q2.nope}。", ok_results)
    make_project(g / "D", "值 \\res{q1.best_obj}，??待补实验??", ok_results)
    make_project(g / "E", "\\res{q1.best_obj}\\includegraphics[width=2cm]{q1}", ok_results,
                 figure=PNG_OK[:40])
    make_project(g / "O", "\\res{q1.best_obj}\\includegraphics[width=2cm]{q1}", ok_results)
    make_project(g / "P", "\\res{q1.best_\\_obj}", ok_results)
    (g / "G" / "results").mkdir(parents=True)
    (g / "G" / "results" / "q1.json").write_text(json.dumps(ok_results), encoding="utf-8")
    (g / "H" / "paper").mkdir(parents=True)
    (g / "H" / "paper" / "main.tex").write_text(
        "\\documentclass{ctexart}\\begin{document}x\\end{document}\n", encoding="utf-8")

    def gates(name: str, expect_zero: bool) -> str:
        code, out = run([PY, str(GATES), "--root", str(g / name), "--no-compile"], tmp)
        check(f"{name}", (code == 0) == expect_zero, f"exit={code} 期望{'0' if expect_zero else '非0'}")
        return out

    gates("A", True)
    gates("B", False)
    gates("C", False)
    gates("D", False)
    gates("E", False)          # 截断 PNG 静态即抓
    gates("O", True)           # 无扩展名 + 只有 .png 不误报
    out = gates("P", False)
    check("res 键带反斜杠给对症提示", "反斜杠" in out, out[-160:])
    code, _ = run([PY, str(GATES), "--root", str(g / "G"), "--no-compile"], tmp)
    check("缺 .tex 退出 3", code == 3, f"exit={code}")
    code, _ = run([PY, str(GATES), "--root", str(g / "H"), "--no-compile"], tmp)
    check("缺 results 退出 3", code == 3, f"exit={code}")
    code, _ = run([PY, str(GATES), "--root", str(g / "nope"), "--no-compile"], tmp)
    check("root 不存在退出 3", code == 3, f"exit={code}")


def suite_compile(tmp: Path) -> None:
    print("\n[3/3] latex_gate 真编译")
    g = tmp / "g"
    ok_results = {"best_obj": 1.796}

    code, out = run([PY, str(GATES), "--root", str(g / "A"), "--compile", "--min-pages", "1"], tmp)
    check("A 真编译 PASS 且页数可读", code == 0 and "pages=" in out, out[-200:])

    code, out = run([PY, str(GATES), "--root", str(g / "A"), "--compile", "--min-pages", "20"], tmp)
    check("--min-pages 20 对 1 页文档 FAIL", code != 0 and "min_pages" in out, out[-200:])

    make_project(g / "L", "\\res{q1.best_obj}\\undefinedcmd", ok_results)
    code, out = run([PY, str(GATES), "--root", str(g / "L"), "--compile"], tmp)
    check("-file-line-error 错误必判 FAIL", code != 0 and "main.tex:" in out, out[-200:])

    make_project(g / "M", "\\res{q1.best_obj}\n\\includegraphics[width=2cm]{q1}", ok_results,
                 figure=broken_png())
    code, out = run([PY, str(GATES), "--root", str(g / "M"), "--compile"], tmp)
    check("坏 PNG 编译硬崩必判 FAIL", code != 0 and ("libpng" in out or "损坏" in out), out[-200:])


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--compile", action="store_true", help="加上真 xelatex 编译（慢）")
    ap.add_argument("--keep", action="store_true", help="保留临时目录便于排查")
    a = ap.parse_args()

    tmp = Path(tempfile.mkdtemp(prefix="mm_regress_"))
    try:
        suite_to_md(tmp)
        suite_gates(tmp)
        if a.compile:
            suite_compile(tmp)
        else:
            print("\n[3/3] latex_gate 真编译  —— 跳过（加 --compile 运行）")
    finally:
        if a.keep:
            print(f"\n临时目录保留：{tmp}")
        else:
            shutil.rmtree(tmp, ignore_errors=True)

    total = len(RESULTS)
    bad = [r for r in RESULTS if not r[1]]
    print("\n" + "=" * 56)
    print(f"合计 {total} 项：PASS {total - len(bad)}，FAIL {len(bad)}")
    for name, _, detail in bad:
        print(f"  FAIL  {name}   {detail}")
    print("=" * 56)
    return 0 if not bad else 1


if __name__ == "__main__":
    sys.exit(main())
