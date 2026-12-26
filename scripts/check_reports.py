#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""体检报告：字段是否都填上、旧占位文字是否残留、代码规则、PDF 页尾孤行与越界。

用法: python check_reports.py --spec report_spec.json [--no-pdf]
读取 report_spec.json 的 checks 节点（都可选）：
  forbid_texts: ["走迷宫", ...]           # 模板旧示例文字残留
  code_must_contain: ["cin", "cout", "endl"]
  code_must_not_contain: ["scanf", "printf"]
  code_return_indent: 4                  # main 级 return 0; 前应有的空格数（0 关闭）
  min_right_margin: 20                   # PDF 文字最右 ≤ 页宽 - 该值
"""
import os, sys, json, argparse

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from build_reports import load_spec, resolve, norm   # noqa
from export_pdf import docx_path, pdf_path           # noqa
from docx import Document

try:
    import pymupdf
except Exception:
    pymupdf = None


def all_text(doc):
    parts = [p.text for p in doc.paragraphs]
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    parts.append(p.text)
    return "\n".join(parts)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--spec", required=True)
    ap.add_argument("--no-pdf", action="store_true")
    a = ap.parse_args()
    spec = load_spec(a.spec)
    checks = spec.get("checks", {})
    forbid = [norm(x) for x in checks.get("forbid_texts", [])]
    c_in = checks.get("code_must_contain", [])
    c_out = checks.get("code_must_not_contain", [])
    ret_ind = checks.get("code_return_indent", 4)
    margin = checks.get("min_right_margin", 20)

    fails = []
    pages_total = 0
    meta = {}
    mf = resolve(spec, spec.get("meta_file", "_layout_meta.json"))
    if os.path.exists(mf):
        meta = json.load(open(mf, encoding="utf-8"))
    cands = {k: set(v) for k, v in meta.get("candidates", {}).items()}

    for rep in spec.get("reports", []):
        no = str(rep.get("no"))
        label = "报告%s" % no
        dx = docx_path(spec, rep)
        if not os.path.exists(dx):
            fails.append("%s 缺 docx: %s" % (label, dx))
            continue
        doc = Document(dx)
        text_n = norm(all_text(doc))
        vals = dict(spec.get("cover", {}).get("values", {}))
        vals.update(rep.get("cover", {}))
        for k, v in vals.items():
            if norm(str(v)) not in text_n:
                fails.append("%s 缺封面字段 %s=%s" % (label, k, v))
        for t in forbid:
            if t and t in text_n:
                fails.append("%s 残留旧占位文字 %r" % (label, t))
        for sec in rep.get("sections", []):
            for b in sec.get("blocks", []):
                if b.get("kind") != "code":
                    continue
                code = b["code"]
                for tok in c_in:
                    if tok not in code:
                        fails.append("%s 代码缺 %r" % (label, tok))
                for tok in c_out:
                    if tok in code:
                        fails.append("%s 代码含 %r" % (label, tok))
                if ret_ind:
                    for ln in code.split("\n"):
                        if ln.strip() == "return 0;" and not ln.startswith(" " * ret_ind):
                            fails.append("%s return 0 缩进不足: %r" % (label, ln[:20]))
        px = pdf_path(spec, rep)
        if not a.no_pdf and pymupdf:
            if not os.path.exists(px):
                print("  %s: 尚无 PDF" % label)
                continue
            d = pymupdf.open(px)
            npg = len(d)
            pages_total += npg
            pw = d[0].rect.width
            max_x = 0.0
            lines_map = []
            for i in range(npg):
                txt = d[i].get_text()
                lines_map.append([x.strip() for x in txt.split("\n") if x.strip()])
                for w in d[i].get_text("words"):
                    if w[2] > max_x:
                        max_x = w[2]
            for i in range(npg - 1):
                pg = lines_map[i]
                if pg and norm(pg[-1]) in cands.get(no, set()):
                    fails.append("%s PDF p%d 页尾孤行: %r" % (label, i + 1, pg[-1][:20]))
            if max_x > pw - margin:
                fails.append("%s PDF 越界: max_x=%.1f > %.1f" % (label, max_x, pw - margin))
            print("  %s: %d 页, 最右 %.1f / 页宽 %.0f" % (label, npg, max_x, pw))
            d.close()

    print("总页数:", pages_total)
    if fails:
        print("发现 %d 个问题：" % len(fails))
        for x in fails:
            print("  ✗", x)
        sys.exit(1)
    print("✓ 全部检查通过")


if __name__ == "__main__":
    main()
