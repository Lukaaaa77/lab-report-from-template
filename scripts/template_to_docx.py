#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""旧版 .doc 模板 → .docx（调用本机 Microsoft Word）。.docx 直接复制。

用法: python template_to_docx.py <input.doc|input.docx> <output.docx>
"""
import os, shutil, sys


def convert_doc(src, dst):
    import win32com.client as win32
    src = os.path.abspath(src)
    dst = os.path.abspath(dst)
    word = win32.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        doc = word.Documents.Open(src, False, True)
        doc.SaveAs2(dst, 16)          # 16 = wdFormatDocumentDefault (.docx)
        doc.Close(False)
    finally:
        word.Quit()
    return dst


def ensure_docx(src, dst=None):
    src = os.path.abspath(src)
    if src.lower().endswith(".docx"):
        if dst and os.path.abspath(dst) != src:
            shutil.copyfile(src, dst)
            return dst
        return src
    dst = dst or (os.path.splitext(src)[0] + ".converted.docx")
    return convert_doc(src, dst)


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("usage: python template_to_docx.py <input .doc/.docx> <output .docx>")
        sys.exit(2)
    print(ensure_docx(sys.argv[1], sys.argv[2]))
