#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把“学号-姓名”文件夹压成同名 zip（默认只收 PDF，文件夹内 docx 不进包）。

用法:
  python pack_zip.py <folder> [--out zip路径] [--include-docx]
说明：zip 内顶层目录名 = 文件夹名，与提交要求的“压缩包名与文件夹名一致”一致。
"""
import os, sys, zipfile, argparse


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("folder")
    ap.add_argument("--out", default=None)
    ap.add_argument("--include-docx", action="store_true")
    a = ap.parse_args()
    folder = os.path.abspath(a.folder)
    name = os.path.basename(folder)
    out = a.out or os.path.join(os.path.dirname(folder), name + ".zip")
    exts = (".pdf",) if not a.include_docx else (".pdf", ".docx")
    files = sorted(f for f in os.listdir(folder)
                   if f.lower().endswith(exts) and os.path.isfile(os.path.join(folder, f)))
    if not files:
        print("没有可打包文件:", folder); sys.exit(1)
    if os.path.exists(out):
        os.remove(out)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for f in files:
            z.write(os.path.join(folder, f), arcname=name + "/" + f)
    with zipfile.ZipFile(out) as z:
        bad = z.testzip()
        print("zip:", out, "%.0f KB" % (os.path.getsize(out) / 1024), "| testzip:", bad)
        for x in z.infolist():
            print("  ", x.filename, "%.0f KB" % (x.file_size / 1024))


if __name__ == "__main__":
    main()
