#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""按 report_spec.json 把模板填成多份 .docx。

设计原则：
- 只替换模板单元格里的文字；不改表格结构、列宽、边框、页面设置。
- 正文字体沿用模板默认（docDefaults：中文宋体 / 西文 Times New Roman）。
- 代码段用等宽字体（默认 Consolas 8pt），全部代码块用同一字号（保证对齐一致）。
- 支持 page_breaks.json 记录“文本#第几次出现”，在该段前插分页符段落。

用法: python build_reports.py --spec path/to/report_spec.json
"""
import os, re, json, sys, argparse
from collections import defaultdict

from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_BREAK

BODY_SIZE = 10.5
CODE_SIZE_DEFAULT = 8.0


def norm(s):
    return re.sub(r"\s+", "", s or "")


def resolve(spec, p):
    return p if os.path.isabs(p) else os.path.normpath(os.path.join(spec["_dir"], p))


def load_spec(path):
    with open(path, encoding="utf-8") as f:
        spec = json.load(f)
    spec["_path"] = os.path.abspath(path)
    spec["_dir"] = os.path.dirname(spec["_path"])
    return spec


# ---------------- docx 低层写入 ----------------
def _rfonts(run):
    rPr = run._element.get_or_add_rPr()
    rf = rPr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rPr.insert(0, rf)
    return rf


def set_run_font(run, size=BODY_SIZE, bold=False, mono=False, hint=True):
    run.font.size = Pt(size)
    run.bold = bold
    rf = _rfonts(run)
    if mono:
        rf.set(qn("w:ascii"), "Consolas")
        rf.set(qn("w:hAnsi"), "Consolas")
        rf.set(qn("w:eastAsia"), "宋体")
        rf.set(qn("w:cs"), "Consolas")
        rf.attrib.pop(qn("w:hint"), None)      # 关键：带 hint=eastAsia 会把 ASCII 也变宋体
    elif hint:
        rf.set(qn("w:hint"), "eastAsia")


def unique_cells(row):
    out = []
    for c in row.cells:
        if not out or c._tc is not out[-1]._tc:
            out.append(c)
    return out


def set_cell_text(cell, text):
    """整格只有一段：保留第一段和第一个 run 的字体，只换文字。"""
    p = cell.paragraphs[0]
    runs = p.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._element.getparent().remove(r._element)
    else:
        r = p.add_run(text)
        set_run_font(r)


def clear_after_heading(cell):
    for p in cell.paragraphs[1:]:
        p._element.getparent().remove(p._element)


def add_para(cell, label="", text="", indent=True):
    p = cell.add_paragraph()
    if indent:
        p.paragraph_format.first_line_indent = Pt(21)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    if label:
        r = p.add_run(label)
        set_run_font(r, bold=True)
    if text:
        r = p.add_run(text)
        set_run_font(r)
    return p


def add_subhead(cell, text):
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    set_run_font(r, bold=True)
    return p


def add_lines(cell, prefix, lines):
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    if prefix:
        r = p.add_run(prefix)
        set_run_font(r, bold=True)
    for i, ln in enumerate(lines):
        r = p.add_run(str(ln))
        set_run_font(r)
        if i != len(lines) - 1:
            r.add_break()
    return p


def add_code(cell, code, size=CODE_SIZE_DEFAULT):
    """整段代码放一个段落，行间用软换行；段落内留白与缩进由 run 文本保留。"""
    lines = code.rstrip("\n").split("\n")
    p = cell.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(2)
    pf.space_after = Pt(2)
    pf.line_spacing = 1.0
    for i, ln in enumerate(lines):
        r = p.add_run(ln)
        set_run_font(r, size=size, mono=True)
        if i != len(lines) - 1:
            r.add_break()
    return p


# ---------------- 模板定位 ----------------
def find_section_cell(table, match):
    m = norm(match)
    for row in table.rows:
        for c in unique_cells(row):
            ps = c.paragraphs
            if ps and m in norm(ps[0].text):
                return c
    return None


def locate_cover_cell(table, key, cells_spec=None):
    """返回字段对应的值单元格。
    1) 显式 cells_spec[key] = [row, col]（python-docx 逻辑坐标，合并格任意列均指向同一格）
    2) 自动：同行找文字等于 key 的格，取其右侧下一个“独立”格
    3) 自动：找不到标签但某格文本包含 key（如“学院”写在值格里，如“计算机与信息学院”）→ 该格即值格
    """
    if cells_spec and key in cells_spec:
        r, c = cells_spec[key]
        return table.cell(int(r), int(c))
    k = norm(key)
    for row in table.rows:
        cs = unique_cells(row)
        for i, c in enumerate(cs):
            if norm(c.text) == k and i + 1 < len(cs):
                return cs[i + 1]
    for row in table.rows:
        for c in unique_cells(row):
            t = norm(c.text)
            if k and k in t and len(t) <= len(k) + 8:
                return c
    return None


# ---------------- 主流程 ----------------
def build_one(spec, rep, template_doc):
    import copy as _copy
    doc = Document(template_doc)
    table = doc.tables[0]

    # 封面/表头字段：全局 values + 本讲覆盖
    values = dict(spec.get("cover", {}).get("values", {}))
    values.update(rep.get("cover", {}))
    cells_spec = spec.get("cover", {}).get("cells", {})
    for k, v in values.items():
        c = locate_cover_cell(table, k, cells_spec)
        if c is None:
            print("  [warn] 找不到字段格:", k)
            continue
        set_cell_text(c, str(v))

    code_size = float(spec.get("code_size", CODE_SIZE_DEFAULT))
    candidates = []

    for sec in rep.get("sections", []):
        cell = find_section_cell(table, sec["match"])
        if cell is None:
            raise RuntimeError("模板中找不到栏目: %r" % sec["match"])
        clear_after_heading(cell)
        for b in sec.get("blocks", []):
            kind = b.get("kind", "p")
            if kind == "subhead":
                add_subhead(cell, b["text"])
                candidates.append(norm(b["text"]))
            elif kind == "lines":
                add_lines(cell, b.get("prefix", ""), b.get("lines", []))
            elif kind == "code":
                add_code(cell, b["code"], size=code_size)
            elif kind == "p":
                p = add_para(cell, b.get("label", ""), b.get("text", ""),
                             indent=b.get("indent", True))
                t = norm(p.text)
                if t and t.endswith("：") and len(t) <= 16:
                    candidates.append(t)       # 只有标签的短段也算标题
            else:
                raise RuntimeError("未知 block kind: %r" % kind)

    # 分页修正：page_breaks.json = {report_no: ["规范化文本#第几次出现"]}
    pb = spec.get("page_breaks_map") or {}
    keys = pb.get(str(rep.get("no")), [])
    if keys:
        want = defaultdict(set)
        for x in keys:
            k, occ = x.rsplit("#", 1)
            want[k].add(int(occ))
        seen = defaultdict(int)
        for row in table.rows:
            for c in unique_cells(row):
                for p in list(c.paragraphs):
                    k = norm(p.text)
                    if k in want:
                        seen[k] += 1
                        if seen[k] in want[k]:
                            np_ = p.insert_paragraph_before()
                            np_.paragraph_format.space_before = Pt(0)
                            np_.paragraph_format.space_after = Pt(0)
                            np_.add_run().add_break(WD_BREAK.PAGE)

    return doc, candidates


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--spec", required=True)
    args = ap.parse_args()
    spec = load_spec(args.spec)

    # page_breaks.json（若存在则并入 spec）
    pbf = spec.get("page_breaks_file", "page_breaks.json")
    pbf = resolve(spec, pbf)
    if os.path.exists(pbf):
        spec["page_breaks_map"] = json.load(open(pbf, encoding="utf-8"))

    template = resolve(spec, spec["template"])
    if template.lower().endswith(".doc"):
        # 自动转 .docx（需要本机 Word）
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        from template_to_docx import convert_doc
        tgt = os.path.splitext(template)[0] + ".converted.docx"
        template = convert_doc(template, tgt)

    out_dir = resolve(spec, spec.get("out_dir", "."))
    os.makedirs(out_dir, exist_ok=True)
    stem = spec.get("file_stem", "实验报告")

    meta = {"candidates": {}}
    for rep in spec.get("reports", []):
        doc, cands = build_one(spec, rep, template)
        name = rep.get("file_name") or ("%s %s" % (stem, rep.get("no", "")))
        path = os.path.join(out_dir, name + ".docx")
        doc.save(path)
        meta["candidates"][str(rep.get("no"))] = cands
        print("saved", path)

    meta_path = resolve(spec, spec.get("meta_file", "_layout_meta.json"))
    json.dump(meta, open(meta_path, "w", encoding="utf-8"), ensure_ascii=False, indent=1)


if __name__ == "__main__":
    main()
