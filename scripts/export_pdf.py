#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""按 report_spec.json 把 out_dir 下的 docx 批量导出 PDF（Microsoft Word）。

用法: python export_pdf.py --spec report_spec.json [--only 1,3]
"""
import os, sys, argparse

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from build_reports import load_spec, resolve   # noqa


def docx_path(spec, rep):
    stem = spec.get("file_stem", "实验报告")
    name = rep.get("file_name") or ("%s %s" % (stem, rep.get("no", "")))
    return os.path.join(resolve(spec, spec.get("out_dir", ".")), name + ".docx")


def pdf_path(spec, rep):
    return os.path.splitext(docx_path(spec, rep))[0] + ".pdf"


def export_spec(spec, only=None):
    import win32com.client as win32
    out = []
    word = win32.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        for rep in spec.get("reports", []):
            if only and str(rep.get("no")) not in only:
                continue
            src = docx_path(spec, rep)
            dst = pdf_path(spec, rep)
            if not os.path.exists(src):
                raise FileNotFoundError(src)
            doc = word.Documents.Open(src, False, True)
            doc.ExportAsFixedFormat(dst, 17)      # 17 = wdFormatPDF
            doc.Close(False)
            out.append(dst)
            print("pdf:", dst)
    finally:
        word.Quit()
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--spec", required=True)
    ap.add_argument("--only", default="")
    a = ap.parse_args()
    only = set(x.strip() for x in a.only.split(",") if x.strip()) if a.only else None
    export_spec(load_spec(a.spec), only)
