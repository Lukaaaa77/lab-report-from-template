#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""打印模板结构（表、行、格、首段、字段候选位置），帮助填 report_spec.json 的 cover.cells。

用法: python inspect_template.py <template.docx|doc> [--max-text 30]
"""
import os, re, sys, argparse

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from build_reports import norm, unique_cells  # noqa
from template_to_docx import ensure_docx        # noqa
from docx import Document


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("template")
    ap.add_argument("--max-text", type=int, default=30)
    a = ap.parse_args()

    p = a.template
    if p.lower().endswith(".doc"):
        p = ensure_docx(p)
    doc = Document(p)
    print("文件:", os.path.abspath(p))
    print("段落数(表格外):", len(doc.paragraphs), " 表格数:", len(doc.tables))

    for ti, t in enumerate(doc.tables):
        print("\n=== 表 %d: %d 行 ===" % (ti, len(t.rows)))
        for ri, row in enumerate(t.rows):
            cs = unique_cells(row)
            print("  行%d 独立格数=%d" % (ri, len(cs)))
            for ci, c in enumerate(cs):
                txts = [x.text.strip() for x in c.paragraphs if x.text.strip()]
                head = txts[0] if txts else ""
                bold = bool(c.paragraphs and c.paragraphs[0].runs and c.paragraphs[0].runs[0].bold)
                print("    [%2d]%s %-6s %r%s" % (
                    ci, "B" if bold else " ", "段%d" % len(c.paragraphs),
                    head[:a.max_text], ("  …(%d字)" % len(head)) if len(head) > a.max_text else ""))

    # 字段自动探测提示
    print("\n=== 字段候选（自动探测） ===")
    keys = ["实验名称", "姓    名", "姓名", "学号", "班    级", "班级", "学院",
            "实验日期", "指导教师", "成    绩", "成绩"]
    t = doc.tables[0]
    seen = set()
    for row in t.rows:
        cs = unique_cells(row)
        for i, c in enumerate(cs):
            t0 = norm(c.text)
            for k in keys:
                if norm(k) == t0 and i + 1 < len(cs):
                    nxt = cs[i + 1]
                    sig = (norm(k), id(nxt))
                    if norm(k) not in seen:
                        seen.add(norm(k))
                        print("  %s -> 右侧格: %r" % (k, nxt.text.strip()[:30]))
                elif k in ("学院",) and norm(k) in t0 and len(t0) <= len(norm(k)) + 8:
                    if k not in seen:
                        seen.add(k)
                        print("  学院(值格内含) -> 当前格: %r" % c.text.strip()[:30])


if __name__ == "__main__":
    main()
