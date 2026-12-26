#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""迭代修版：生成 docx → 导出 PDF → 检测“标题孤在页底” → 在对应段落前插分页 → 重建。

Word 的“段前分页”属性在表格单元格内不生效，因此在标题前插入一个只含
<w:br w:type="page"/> 的段落；用“规范化文本#第几次出现”精确定位。

用法: python fix_layout.py --spec report_spec.json [--rounds 4]
"""
import os, sys, json, argparse, subprocess
from collections import defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from build_reports import load_spec, resolve, norm   # noqa
from export_pdf import export_spec, pdf_path         # noqa
import pymupdf


def read_pdf_lines(path):
    d = pymupdf.open(path)
    pages = []
    for i in range(len(d)):
        pages.append([l.strip() for l in d[i].get_text().split("\n") if l.strip()])
    n = len(d)
    d.close()
    return pages, n


def detect_orphans(spec, meta):
    cands = {k: set(v) for k, v in meta.get("candidates", {}).items()}
    found = defaultdict(set)
    for rep in spec.get("reports", []):
        no = str(rep.get("no"))
        pages, n = read_pdf_lines(pdf_path(spec, rep))
        if n < 2:
            continue
        all_lines = [x for pg in pages for x in pg]
        stop = []
        acc = -1
        for pg in pages:
            acc += len(pg)
            stop.append(acc)
        for pi in range(n - 1):
            pg = pages[pi]
            if not pg:
                continue
            tail = pg[-1]
            if norm(tail) not in cands.get(no, set()):
                continue
            occ = sum(1 for i, x in enumerate(all_lines)
                      if i <= stop[pi] and norm(x) == norm(tail))
            found[no].add(norm(tail) + "#" + str(occ))
    return found


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--spec", required=True)
    ap.add_argument("--rounds", type=int, default=4)
    a = ap.parse_args()
    spec_path = os.path.abspath(a.spec)

    s0 = load_spec(spec_path)
    breaks_file = resolve(s0, s0.get("page_breaks_file", "page_breaks.json"))
    breaks = json.load(open(breaks_file, encoding="utf-8")) if os.path.exists(breaks_file) else {}

    for rnd in range(1, a.rounds + 1):
        subprocess.run([sys.executable, os.path.join(HERE, "build_reports.py"),
                        "--spec", spec_path], check=True)
        spec = load_spec(spec_path)
        export_spec(spec)
        meta_file = resolve(spec, spec.get("meta_file", "_layout_meta.json"))
        meta = json.load(open(meta_file, encoding="utf-8"))
        found = detect_orphans(spec, meta)

        changed = False
        for no, keys in found.items():
            cur = set(breaks.get(no, []))
            new = keys - cur
            if new:
                breaks.setdefault(no, [])
                breaks[no].extend(sorted(new))
                changed = True
                print("[round %d] 实验%s 新增孤行修正: %s" % (rnd, no, sorted(new)))
        json.dump(breaks, open(breaks_file, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        if not changed:
            print("round %d: 无新增孤行，完成" % rnd)
            break
    print("page_breaks:", breaks)


if __name__ == "__main__":
    main()
