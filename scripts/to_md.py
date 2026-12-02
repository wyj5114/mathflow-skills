#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""赛题/附件 → Markdown（纯标准库，无第三方依赖）

用法:
    python to_md.py <文件或目录> [-o 输出目录] [--no-images]

支持:
    .docx / .docm      → 标题+段落+表格；**OMML 公式转 $...$**；**图片抽到 images/ 并写 ![](...)**
    .xlsx / .xlsm      → 每个 sheet 一张 Markdown 表；日期还原、浮点清洗（不加千分位，便于程序回读）、合并单元格展开、公式保留
    .csv / .tsv / .txt → Markdown 表格 / 原样
    .pdf               → 不处理，提示改用 PDF→Markdown 工具（如 MinerU）

同时产出：<输出目录>/字段说明.md（每个数据文件的列名 / 非空数 / 缺失数 / 取值数 / 数值范围）

约定：
  * 源文件只读，绝不移动、绝不删除（-o 只是把产物另存一份）
  * 旧格式 .xls / .doc 明确报错并给出替代路径，不静默跳过
"""
from __future__ import annotations

import argparse
import csv
import datetime as _dt
import io
import os
import re
import shutil
import sys
import zipfile
from pathlib import Path
from urllib.parse import unquote
from xml.etree import ElementTree as ET

try:  # Windows 控制台若为 GBK，避免 print 中文报错
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
PR = "{http://schemas.openxmlformats.org/package/2006/relationships}"

IMG_EXT = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".emf", ".wmf", ".tif", ".tiff", ".svg"}

# 汇总所有数据文件的字段清单，最后写成 字段说明.md
FIELD_ROWS: list[dict] = []


def _q(tag: str) -> str:
    return "".join(tag)


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _md_cell(s: str) -> str:
    return (s or "").replace("|", "\\|").replace("\r", " ").replace("\n", " ").strip()


def _md_table(rows: list[list[str]]) -> list[str]:
    """二维数组 → Markdown pipe 表格（首行当表头）。"""
    if not rows:
        return []
    width = max(len(r) for r in rows)
    rows = [r + [""] * (width - len(r)) for r in rows]
    lines = ["| " + " | ".join(_md_cell(c) or f"col{i+1}" for i, c in enumerate(rows[0])) + " |",
             "| " + " | ".join("---" for _ in range(width)) + " |"]
    lines += ["| " + " | ".join(_md_cell(c) for c in r) + " |" for r in rows[1:]]
    return lines


# ================================================================ OMML → LaTeX
def _m_child(el, name: str):
    for c in el:
        if _local(c.tag) == name:
            return c
    return None


def _m_children(el, name: str) -> list:
    return [c for c in el if _local(c.tag) == name]


def omml_to_latex(el) -> str:
    """把 OMML 片段转成尽量可读的 LaTeX。

    只覆盖数模题里高频的结构（上下标、分式、根式、定界符、求和/积分、函数、矩阵），
    其余一律按子节点顺序拼接文本 —— 宁可粗糙，也绝不静默丢公式。
    """
    t = _local(el.tag)

    if t == "t":
        return el.text or ""
    if t == "r":
        return "".join(omml_to_latex(c) for c in el)
    if t == "f":  # 分式
        num = _m_child(el, "num")
        den = _m_child(el, "den")
        a = "".join(omml_to_latex(c) for c in num) if num is not None else ""
        b = "".join(omml_to_latex(c) for c in den) if den is not None else ""
        return r"\frac{%s}{%s}" % (a, b)
    if t in ("sSup", "sSub", "sSubSup"):
        base = _m_child(el, "e")
        b = "".join(omml_to_latex(c) for c in base) if base is not None else ""
        if t == "sSup":
            sup = _m_child(el, "sup")
            return "%s^{%s}" % (b, "".join(omml_to_latex(c) for c in sup) if sup is not None else "")
        if t == "sSub":
            sub = _m_child(el, "sub")
            return "%s_{%s}" % (b, "".join(omml_to_latex(c) for c in sub) if sub is not None else "")
        sub = _m_child(el, "sub")
        sup = _m_child(el, "sup")
        return "%s_{%s}^{%s}" % (
            b,
            "".join(omml_to_latex(c) for c in sub) if sub is not None else "",
            "".join(omml_to_latex(c) for c in sup) if sup is not None else "",
        )
    if t == "rad":  # 根式
        deg = _m_child(el, "deg")
        body = _m_child(el, "e")
        d = "".join(omml_to_latex(c) for c in deg) if deg is not None else ""
        b = "".join(omml_to_latex(c) for c in body) if body is not None else ""
        return (r"\sqrt[%s]{%s}" % (d, b)) if d.strip() else (r"\sqrt{%s}" % b)
    if t == "d":  # 定界符
        pr = _m_child(el, "dPr")
        beg, end = "(", ")"
        if pr is not None:
            for tag, default in (("begChr", "("), ("endChr", ")")):
                n = _m_child(pr, tag)
                v = n.get(f"{M}val") if n is not None else None
                if v is not None:
                    if tag == "begChr":
                        beg = v
                    else:
                        end = v
        inner = "".join(omml_to_latex(c) for c in _m_children(el, "e"))
        return r"\left%s %s \right%s" % (beg, inner, end)
    if t == "nary":  # 求和 / 积分
        pr = _m_child(el, "naryPr")
        chr_ = "\\sum"
        if pr is not None:
            n = _m_child(pr, "chr")
            v = n.get(f"{M}val") if n is not None else None
            if v:
                chr_ = {"∑": r"\sum", "∏": r"\prod", "∫": r"\int", "∬": r"\iint", "∮": r"\oint"}.get(v, v)
        sub = _m_child(el, "sub")
        sup = _m_child(el, "sup")
        body = _m_child(el, "e")
        s = chr_
        if sub is not None and len(sub):
            s += "_{%s}" % "".join(omml_to_latex(c) for c in sub)
        if sup is not None and len(sup):
            s += "^{%s}" % "".join(omml_to_latex(c) for c in sup)
        if body is not None:
            s += " " + "".join(omml_to_latex(c) for c in body)
        return s
    if t in ("m", "eqArr"):  # 矩阵 / 方程组：按行拼
        rows = []
        for c in el:
            ct = _local(c.tag)
            if ct in ("mr", "e"):
                rows.append(" & ".join(omml_to_latex(x) for x in c))
        if not rows:
            return "".join(omml_to_latex(c) for c in el)
        return r"\begin{matrix}" + r" \\ ".join(rows) + r"\end{matrix}"
    if t == "acc":  # 重音
        body = _m_child(el, "e")
        b = "".join(omml_to_latex(c) for c in body) if body is not None else ""
        return r"\hat{%s}" % b
    if t == "func":
        pass
    # 兜底：按子节点顺序拼接
    return "".join(omml_to_latex(c) for c in el)


# ================================================================ docx
class DocxCtx:
    """一次 docx 转换所需的上下文：zip、图片关系表、图片输出目录。"""

    def __init__(self, z: zipfile.ZipFile, stem: str, images_dir: Path, rel_prefix: str,
                 keep_images: bool = True):
        self.z = z
        self.stem = stem
        self.images_dir = images_dir
        self.rel_prefix = rel_prefix
        self.keep_images = keep_images
        self.n = 0
        self.saved: list[str] = []
        self.missing: list[str] = []
        self.rels: dict[str, str] = {}
        if "word/_rels/document.xml.rels" in set(z.namelist()):
            rroot = ET.fromstring(z.read("word/_rels/document.xml.rels"))
            for rel in rroot.findall(f"{PR}Relationship"):
                target = (rel.get("Target") or "").replace("\\", "/")
                if target.startswith("/"):
                    target = target.lstrip("/")
                elif not target.startswith("word/"):
                    target = "word/" + target
                self.rels[rel.get("Id") or ""] = target

    def image_marker(self, rid: str | None, fallback_name: str = "") -> str:
        if not rid or rid not in self.rels:
            self.missing.append(fallback_name or (rid or "?"))
            return "![图片缺失](images/MISSING.png)"
        target = unquote(self.rels[rid])
        if target not in set(self.z.namelist()):
            self.missing.append(target)
            return "![图片缺失](images/MISSING.png)"
        ext = Path(target).suffix.lower()
        if ext not in IMG_EXT:
            ext = ".bin"
        if not self.keep_images:
            self.n += 1
            return f"![{self.stem} 图{self.n}（--no-images 未抽取）]()"
        self.n += 1
        fname = f"{self.stem}_img{self.n:02d}{ext}"
        self.images_dir.mkdir(parents=True, exist_ok=True)
        out = self.images_dir / fname
        out.write_bytes(self.z.read(target))
        self.saved.append(fname)
        return f"![]({self.rel_prefix}/{fname})"


def _find_rid(el) -> str | None:
    for k, v in el.attrib.items():
        if k in (f"{R}embed", f"{R}id", f"{R}link"):
            return v
    # 老式 v:imagedata 用 r:id，已在上面覆盖；再兜底找子节点
    for c in el:
        r = _find_rid(c)
        if r:
            return r
    return None


def _walk_para(el, ctx: DocxCtx, out: list[str]) -> None:
    for c in el:
        t = _local(c.tag)
        if t in ("pPr", "rPr", "bookmarkStart", "bookmarkEnd", "proofErr"):
            continue
        if t in ("oMath", "oMathPara"):
            latex = omml_to_latex(c).strip()
            if latex:
                if t == "oMathPara":
                    out.append("\n$$\n" + latex + "\n$$\n")
                else:
                    out.append("$" + latex + "$")
            continue
        if t in ("drawing", "pict", "object"):
            out.append(ctx.image_marker(_find_rid(c)))
            continue
        if t == "t":
            out.append(c.text or "")
            continue
        if t == "tab":
            out.append(" ")
            continue
        if t in ("br", "cr"):
            out.append("\n")
            continue
        if t in ("delText", "instrText"):
            continue
        _walk_para(c, ctx, out)


def _para_text(p, ctx: DocxCtx) -> str:
    out: list[str] = []
    _walk_para(p, ctx, out)
    return "".join(out).strip()


def _para_style(p) -> str:
    ppr = p.find(f"{W}pPr")
    if ppr is None:
        return ""
    st = ppr.find(f"{W}pStyle")
    if st is None:
        return ""
    return (st.get(f"{W}val") or "").lower()


def _para_is_list(p) -> bool:
    ppr = p.find(f"{W}pPr")
    return ppr is not None and ppr.find(f"{W}numPr") is not None


def _docx_table(tbl, ctx: DocxCtx) -> list[str]:
    rows: list[list[str]] = []
    span_pending: dict[int, list[str]] = {}
    for tr in tbl.findall(f"{W}tr"):
        cells: list[str] = []
        col = 0
        for tc in tr.findall(f"{W}tc"):
            tcpr = tc.find(f"{W}tcPr")
            span = 1
            vmerge = None
            if tcpr is not None:
                gs = tcpr.find(f"{W}gridSpan")
                if gs is not None:
                    try:
                        span = max(1, int(gs.get(f"{W}val") or 1))
                    except ValueError:
                        span = 1
                vm = tcpr.find(f"{W}vMerge")
                if vm is not None:
                    vmerge = (vm.get(f"{W}val") or "continue").lower()
            text = " ".join(_para_text(p, ctx) for p in tc.findall(f"{W}p")).strip()
            if vmerge == "restart":
                span_pending[col] = [text] * span
            elif vmerge == "continue":
                prev = span_pending.get(col)
                if prev:
                    text = prev[0]
            cells.append(text)
            for k in range(1, span):
                cells.append("")
            col += span
        if any(cells) or cells:
            rows.append(cells)
    body = _md_table(rows)
    return (body + [""]) if body else []


def docx_to_md(path: Path, ctx_images: Path, rel_prefix: str,
               keep_images: bool = True) -> tuple[str, list[str], list[str]]:
    out: list[str] = []
    with zipfile.ZipFile(path) as z:
        try:
            xml = z.read("word/document.xml")
        except KeyError:
            raise SystemExit(f"[!] {path.name}: 不是有效的 docx（缺 word/document.xml）")
        ctx = DocxCtx(z, path.stem, ctx_images, rel_prefix, keep_images)
        root = ET.fromstring(xml)
        body = root.find(f"{W}body")
        if body is None:
            return "", [], []
        for child in body:
            tag = _local(child.tag)
            if tag == "p":
                text = _para_text(child, ctx)
                if not text:
                    continue
                style = _para_style(child)
                m = re.search(r"(\d+)", style or "")
                if style.startswith(("heading", "标题", "title")):
                    lvl = min(int(m.group(1)) if m else 1, 6)
                    out.append("#" * lvl + " " + text.replace("\n", " "))
                elif _para_is_list(child):
                    out.append("- " + text.replace("\n", " "))
                elif text.startswith("$$"):
                    out.append(text)
                else:
                    out.append(text)
                out.append("")
            elif tag == "tbl":
                out.extend(_docx_table(child, ctx))
    return "\n".join(out), ctx.saved, ctx.missing


# ================================================================ xlsx 工具
def _col_index(ref: str) -> int:
    letters = re.match(r"([A-Z]+)", (ref or "A").upper())
    n = 0
    for ch in (letters.group(1) if letters else "A"):
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def _col_letter(idx: int) -> str:
    s = ""
    idx += 1
    while idx:
        idx, r = divmod(idx - 1, 26)
        s = chr(65 + r) + s
    return s


def _fmt_number(raw: str) -> str:
    """Excel 数值 → 人类可读文本：去掉浮点毛刺、整数不带 .0。"""
    try:
        v = float(raw)
    except (TypeError, ValueError):
        return (raw or "").strip()
    if v != v or v in (float("inf"), float("-inf")):
        return (raw or "").strip()
    if abs(v - round(v)) < 1e-10 and abs(v) < 1e15:
        return str(int(round(v)))
    return f"{v:.10g}"


BUILTIN_DATE_FMT = set(range(14, 23)) | set(range(45, 48))


def _is_date_fmt(code: str) -> bool:
    if not code:
        return False
    lit = re.sub(r'"[^"]*"', "", code)      # 去掉引号里的字面量
    lit = re.sub(r"\[[^\]]*\]", "", lit)    # 去掉 [$-409] / [Red] 这类段
    lit = lit.lower()
    if not lit or lit == "general":
        return False
    if re.search(r"[ydhs]", lit):
        return True
    # 仅有 m（月）也要判成日期，但要排除 0.00 / #,##0 这类纯数字格式
    if re.search(r"(?<![a-z])m{1,4}(?![a-z])", lit) and not re.search(r"[0#]", lit.replace("m", "")):
        return True
    return False


def _serial_to_datetime(v: float) -> str:
    base = _dt.datetime(1899, 12, 30)
    try:
        dt = base + _dt.timedelta(days=float(v))
    except Exception:
        return _fmt_number(str(v))
    if abs(dt.hour) + abs(dt.minute) + abs(dt.second) == 0:
        return dt.strftime("%Y-%m-%d")
    return dt.strftime("%Y-%m-%d %H:%M:%S")


def _xlsx_styles(z: zipfile.ZipFile, names: set[str]) -> tuple[list[int], dict[int, str]]:
    """返回 (cellXfs 的 numFmtId 列表, 自定义 numFmtId→formatCode)。"""
    xf_ids: list[int] = []
    custom: dict[int, str] = {}
    if "xl/styles.xml" not in names:
        return xf_ids, custom
    try:
        sroot = ET.fromstring(z.read("xl/styles.xml"))
    except ET.ParseError:
        return xf_ids, custom
    nf = sroot.find(f"{S}numFmts")
    if nf is not None:
        for n in nf.findall(f"{S}numFmt"):
            try:
                custom[int(n.get("numFmtId") or -1)] = n.get("formatCode") or ""
            except ValueError:
                pass
    cx = sroot.find(f"{S}cellXfs")
    if cx is not None:
        for xf in cx.findall(f"{S}xf"):
            try:
                xf_ids.append(int(xf.get("numFmtId") or 0))
            except ValueError:
                xf_ids.append(0)
    return xf_ids, custom


def _apply_merges(grid: dict[tuple[int, int], str], merges: list[tuple[int, int, int, int]]) -> None:
    for r1, c1, r2, c2 in merges:
        val = grid.get((r1, c1), "")
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                if (r, c) not in grid or not grid[(r, c)]:
                    grid[(r, c)] = val


def xlsx_to_md(path: Path, max_rows: int = 200, manifest: list[dict] | None = None) -> str:
    out: list[str] = []
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        shared: list[str] = []
        if "xl/sharedStrings.xml" in names:
            sroot = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in sroot.findall(f"{S}si"):
                shared.append("".join(t.text or "" for t in si.iter(f"{S}t")))

        rels: dict[str, str] = {}
        if "xl/_rels/workbook.xml.rels" in names:
            rroot = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
            for rel in rroot.findall(f"{PR}Relationship"):
                target = (rel.get("Target") or "").replace("\\", "/")
                if not target.startswith("/"):
                    target = "xl/" + target
                rels[rel.get("Id") or ""] = target.lstrip("/")

        xf_ids, custom_fmt = _xlsx_styles(z, names)

        wb = ET.fromstring(z.read("xl/workbook.xml"))
        for sh in wb.iter(f"{S}sheet"):
            name = sh.get("name") or "Sheet"
            rid = sh.get(f"{R}id") or ""
            target = rels.get(rid, "")
            if target not in names:
                continue
            sroot = ET.fromstring(z.read(target))

            grid: dict[tuple[int, int], str] = {}
            row_idx = 0
            for row in sroot.iter(f"{S}row"):
                try:
                    row_idx = int(row.get("r") or row_idx + 1) - 1
                except ValueError:
                    row_idx += 1
                for c in row.findall(f"{S}c"):
                    ref = c.get("r") or "A1"
                    idx = _col_index(ref)
                    ctype = c.get("t")
                    val = ""
                    if ctype == "s":
                        v = c.find(f"{S}v")
                        if v is not None and v.text is not None:
                            try:
                                i = int(v.text)
                                val = shared[i] if i < len(shared) else ""
                            except ValueError:
                                val = ""
                    elif ctype == "inlineStr":
                        val = "".join(t.text or "" for t in c.iter(f"{S}t"))
                    elif ctype == "str":
                        v = c.find(f"{S}v")
                        val = (v.text or "") if v is not None else ""
                    elif ctype == "e":            # 错误值 #DIV/0!
                        v = c.find(f"{S}v")
                        val = (v.text or "#ERR") if v is not None else "#ERR"
                    elif ctype == "b":
                        v = c.find(f"{S}v")
                        val = "TRUE" if (v is not None and (v.text or "") == "1") else "FALSE"
                    else:
                        f = c.find(f"{S}f")
                        v = c.find(f"{S}v")
                        numeric = (v.text or "") if v is not None else ""
                        if f is not None and (f.text or "").strip():
                            val = "=" + (f.text or "").strip()
                        else:
                            # 日期还原
                            sidx = c.get("s")
                            fmt_id = 0
                            if sidx is not None:
                                try:
                                    fmt_id = xf_ids[int(sidx)]
                                except (ValueError, IndexError):
                                    fmt_id = 0
                            code = custom_fmt.get(fmt_id, "")
                            is_date = (fmt_id in BUILTIN_DATE_FMT) or _is_date_fmt(code)
                            if numeric and is_date:
                                val = _serial_to_datetime(float(numeric))
                            else:
                                val = _fmt_number(numeric)
                    grid[(row_idx, idx)] = _md_cell(val)

            # 合并单元格先展开，再裁掉整列/整行为空的
            merges: list[tuple[int, int, int, int]] = []
            mc = sroot.find(f"{S}mergeCells")
            if mc is not None:
                for m in mc.findall(f"{S}mergeCell"):
                    ref = m.get("ref") or ""
                    if ":" not in ref:
                        continue
                    a, b = ref.split(":", 1)
                    ma, mb = re.match(r"([A-Z]+)(\d+)", a.upper()), re.match(r"([A-Z]+)(\d+)", b.upper())
                    if not (ma and mb):
                        continue
                    merges.append((int(ma.group(2)) - 1, _col_index(ma.group(1)),
                                   int(mb.group(2)) - 1, _col_index(mb.group(1))))
            if not grid:
                continue
            _apply_merges(grid, merges)

            max_r = max(r for r, _ in grid)
            max_c = max(c for _, c in grid)
            keep_cols = [c for c in range(max_c + 1) if any(grid.get((r, c)) for r in range(max_r + 1))]
            keep_rows = [r for r in range(max_r + 1) if any(grid.get((r, c)) for c in keep_cols)]
            if not keep_cols or not keep_rows:
                continue
            rows = [[grid.get((r, c), "") for c in keep_cols] for r in keep_rows]

            out.append(f"## Sheet: {name}")
            out.append("")
            out.extend(_md_table(rows[: max_rows + 1]))
            if len(rows) - 1 > max_rows:
                out.append(f"\n（表体 {len(rows) - 1} 行，仅示前 {max_rows} 行；完整数据见 {path.name}）")
            notes = []
            if merges:
                notes.append(f"合并单元格已展开为重复值（{len(merges)} 处）")
            out.append("")
            out.append(f"- 行数（含表头）：{len(rows)}，列数：{len(keep_cols)}"
                       + ("；" + "；".join(notes) if notes else ""))
            out.append("")

            if manifest is not None:
                head = rows[0]
                for j, col in enumerate(keep_cols):
                    colname = (head[j] if j < len(head) and head[j] else f"col{col + 1}")
                    vals = [(rows[i][j] if j < len(rows[i]) else "") for i in range(1, len(rows))]
                    nonempty = [v for v in vals if v != ""]
                    nums = []
                    for v in nonempty:
                        try:
                            nums.append(float(v))
                        except ValueError:
                            pass
                    manifest.append({
                        "file": path.name, "sheet": name,
                        "col": _col_letter(col), "name": colname,
                        "rows": len(vals), "filled": len(nonempty), "missing": len(vals) - len(nonempty),
                        "distinct": len(set(nonempty)),
                        "range": (f"{_fmt_number(str(min(nums)))} ~ {_fmt_number(str(max(nums)))}" if nums else ""),
                        "sample": (nonempty[0][:24] if nonempty else ""),
                    })
    return "\n".join(out)


# ================================================================ csv
def _read_text(path: Path) -> str:
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "gbk", "utf-8", "latin-1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    raise SystemExit(f"[!] {path.name}: 无法判定编码（试过 utf-8-sig / gbk / utf-8 / latin-1）")


def csv_to_md(path: Path, max_rows: int = 200, manifest: list[dict] | None = None) -> str:
    text = _read_text(path)
    delim = "\t" if text.count("\t") > text.count(",") else ","
    rows = list(csv.reader(io.StringIO(text), delimiter=delim))
    if not rows:
        return ""
    width = max(len(r) for r in rows)
    rows = [r + [""] * (width - len(r)) for r in rows]
    lines = _md_table(rows[: max_rows + 1])
    if len(rows) - 1 > max_rows:
        lines.append(f"\n（共 {len(rows) - 1} 行，仅示前 {max_rows} 行）")
    if manifest is not None:
        head = rows[0]
        for j in range(width):
            vals = [r[j] for r in rows[1:]]
            nonempty = [v for v in vals if v.strip()]
            nums = []
            for v in nonempty:
                try:
                    nums.append(float(v))
                except ValueError:
                    pass
            manifest.append({
                "file": path.name, "sheet": "—",
                "col": _col_letter(j), "name": head[j] or f"col{j + 1}",
                "rows": len(vals), "filled": len(nonempty), "missing": len(vals) - len(nonempty),
                "distinct": len(set(nonempty)),
                "range": (f"{_fmt_number(str(min(nums)))} ~ {_fmt_number(str(max(nums)))}" if nums else ""),
                "sample": (nonempty[0][:24] if nonempty else ""),
            })
    return "\n".join(lines)


def field_manifest_md(rows: list[dict]) -> str:
    out = ["# 字段说明（自动生成，转换时抽取）", "",
           "> 缺失数 = 空单元格数量；取值数 = 去重后的非空取值个数；数值范围仅对纯数字列计算。",
           "> 单位/口径题目原文未给时需人工补齐，不要猜。", ""]
    by_file: dict[str, list[dict]] = {}
    for r in rows:
        by_file.setdefault(r["file"], []).append(r)
    for f, items in by_file.items():
        out.append(f"## {f}")
        out.append("")
        out.append("| Sheet | 列 | 列名 | 数据行数 | 非空 | 缺失 | 取值数 | 数值范围 | 样例 |")
        out.append("| --- | --- | --- | --- | --- | --- | --- | --- | --- |")
        for r in items:
            out.append("| {sheet} | {col} | {name} | {rows} | {filled} | {missing} | {distinct} | {range} | {sample} |".format(**r))
        out.append("")
    return "\n".join(out)


# ================================================================ driver
def _existing_source(dst: Path) -> str | None:
    """读已有 md 首行的 <!-- source: X -->，判断它是不是别的文件的产物。"""
    try:
        with dst.open("r", encoding="utf-8", errors="replace") as fh:
            first = fh.readline()
    except OSError:
        return None
    m = re.match(r"<!--\s*source:\s*(.+?)\s*-->", first or "")
    return m.group(1) if m else None


def _reserve_dst(target_dir: Path, src: Path, used: set[Path] | None) -> Path:
    """定目标文件名；重名（同批同名 / 磁盘上已属于别的源）就加扩展名后缀，绝不静默覆盖。"""
    stem, ext = src.stem, src.suffix.lower().lstrip(".")
    dst = target_dir / f"{stem}.md"
    owner = _existing_source(dst)
    taken = (used is not None and dst in used) or (owner is not None and owner != src.name)
    if taken:
        alt = target_dir / f"{stem}_{ext}.md"
        n = 2
        while (used is not None and alt in used) or (
            _existing_source(alt) not in (None, src.name)
        ):
            alt = target_dir / f"{stem}_{ext}_{n}.md"
            n += 1
        print(f"[i] {src.name}: {dst.name} 已被 {'同批同名文件' if owner is None else owner} 占用，改写到 {alt.name}",
              file=sys.stderr)
        dst = alt
    if used is not None:
        used.add(dst)
    return dst


def convert(src: Path, out_dir: Path | None, manifest: list[dict],
            keep_images: bool = True, used: set[Path] | None = None) -> tuple[Path | None, bool]:
    ext = src.suffix.lower()
    if ext == ".pdf":
        print(f"[!] {src.name}: PDF 不走本脚本，请用 PDF→Markdown 工具（如 MinerU，需 token）", file=sys.stderr)
        return None, False
    if ext in (".xls", ".doc", ".ppt", ".wps", ".et", ".dps"):
        print(f"[!] {src.name}: 旧版二进制格式 {ext} 不支持（纯标准库读不了）。"
              f"请用 Office/WPS 另存为 {'.xlsx' if ext in ('.xls', '.et') else '.docx'} 后重跑；"
              f"或先用 PDF→Markdown 工具转成 md。", file=sys.stderr)
        return None, False

    target_dir = out_dir if out_dir else src.parent
    target_dir.mkdir(parents=True, exist_ok=True)
    dst = _reserve_dst(target_dir, src, used)

    if ext == ".md":
        if src.resolve() != dst.resolve():
            shutil.copy2(src, dst)
            print(f"[ok] {src} -> {dst}  (原样复制，源文件保留)")
        else:
            print(f"[ok] {src}  (已在目标位置，未改动)")
        return dst, True

    images_dir = target_dir / "images"
    rel_prefix = "images"
    if ext in (".docx", ".docm"):
        md, saved, missing = docx_to_md(src, images_dir, rel_prefix, keep_images)
        if missing:
            print(f"[!] {src.name}: {len(missing)} 张图片无法抽取：{missing[:3]}", file=sys.stderr)
        if saved:
            print(f"[i] 图片已抽取：{len(saved)} 张 -> {images_dir}")
        header = f"<!-- source: {src.name} -->\n\n# {src.stem}\n\n"
        if saved:
            header += f"> 本文档含 {len(saved)} 张图片，已抽取到 `images/`，正文以 `![](images/…)` 引用。\n\n"
    elif ext in (".xlsx", ".xlsm"):
        md = xlsx_to_md(src, manifest=manifest)
        header = f"<!-- source: {src.name} -->\n\n# {src.stem}\n\n"
        header += f"> 数据附件：字段清单见同目录 `字段说明.md`。完整数据见原表 {src.name}。\n\n"
    elif ext in (".csv", ".tsv", ".txt"):
        if ext == ".txt":
            md = _read_text(src)
        else:
            md = csv_to_md(src, manifest=manifest)
        header = f"<!-- source: {src.name} -->\n\n# {src.stem}\n\n"
    else:
        print(f"[!] {src.name}: 不支持的扩展名 {ext}", file=sys.stderr)
        return None, False

    if not md.strip():
        print(f"[!] {src.name}: 抽取结果为空", file=sys.stderr)
        return None, False
    dst.write_text(header + md.strip() + "\n", encoding="utf-8")
    print(f"[ok] {src} -> {dst}  ({len(md)} chars)")
    return dst, True


def main() -> int:
    ap = argparse.ArgumentParser(description="docx/xlsx/csv -> Markdown（纯标准库）")
    ap.add_argument("paths", nargs="+", help="文件或目录")
    ap.add_argument("-o", "--out", default="", help="输出目录（默认与源文件同目录；源文件只读，不会被移动）")
    ap.add_argument("--no-images", action="store_true", help="docx 不抽取图片（默认抽取）")
    args = ap.parse_args()

    files: list[Path] = []
    exts = ("*.docx", "*.xlsx", "*.xlsm", "*.csv", "*.tsv", "*.txt", "*.pdf", "*.xls", "*.doc")
    for p in args.paths:
        path = Path(p)
        if path.is_dir():
            for ext in exts:
                files.extend(sorted(path.rglob(ext)))
        elif path.is_file():
            files.append(path)
        else:
            print(f"[!] 不存在: {p}", file=sys.stderr)

    out_dir = Path(args.out) if args.out else None
    if out_dir:
        out_dir.mkdir(parents=True, exist_ok=True)
    ok = fail = 0
    used: set[Path] = set()
    for f in files:
        dst, good = convert(f, out_dir, FIELD_ROWS, keep_images=not args.no_images, used=used)
        ok += good
        fail += (not good)

    if FIELD_ROWS:
        mdir = out_dir if out_dir else Path(files[0]).parent
        if mdir.exists():
            mp = mdir / "字段说明.md"
            mp.write_text(field_manifest_md(FIELD_ROWS), encoding="utf-8")
            print(f"[ok] 字段清单 -> {mp}  ({len(FIELD_ROWS)} 列)")

    print(f"\n完成: {ok} 成功, {fail} 跳过")
    if fail:
        print(f"[!] 有 {fail} 个文件被跳过（PDF 走 PDF→Markdown 工具、旧格式先另存为 xlsx/docx），"
              f"看上面的 [!] 行", file=sys.stderr)
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())