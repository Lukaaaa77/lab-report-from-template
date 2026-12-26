# 踩坑与排错

按出现频率排序。每一条都是实际做「按模板填实验报告」时踩过的。

## 1. Word / COM

| 现象 | 原因 | 处理 |
|---|---|---|
| `PermissionError: ... 实验报告 1.docx` | 上次 Word 没退干净，`WINWORD.EXE` 占着文件 | 结束残留 Word 进程后重跑；脚本里始终 `try/finally: word.Quit()`，文档 `doc.Close(False)` |
| 循环写 PowerShell 导出命令，命令返回 exit code 1 且无输出 | 含中文路径 / COM 在 PowerShell 里多次启动不稳 | 改用 Python `win32com.client.DispatchEx("Word.Application")` 批量导出（见 `export_pdf.py`） |
| `.doc` 模板读不了 | 老 `.doc` 是 OLE 复合格式，python-docx 只支持 docx | 先用 `template_to_docx.py`（Word `SaveAs2(…, 16)`）转 `.docx` 再处理 |
| 导出 PDF 时「此文件正由另一应用程序或用户使用」 | 目标 PDF 被上一次 `pymupdf.open` 的句柄占着 | 读完立即 `d.close()`；或删旧 pdf 再导 |
| 路径怪：`C:\Users\x\Downloads报告模板(1).doc` | 实际文件在 `C:\Users\x\` 目录下、名字是 `Downloads报告模板(1).doc`（路径少了个反斜杠） | 先 `ls` 核实真实路径，不要按看似合理的路径去 `mkdir` 或搬文件 |

## 2. 字体与代码排版

- **代码变宋体**：给 run 设了 `w:rFonts w:hint="eastAsia"`，所有 ASCII 会被强制用 eastAsia 字体（宋体）。等宽代码要设 `ascii=Consolas, hAnsi=Consolas, eastAsia=宋体, cs=Consolas` **且不设 hint**。
- **不同页 `return 0;` 对不齐**：各代码块字号按最长行自动缩放（8.0/8.5 混用），同级缩进宽度不同。统一成一个字号（如 8pt）后，4 空格缩进处 x≈67.5pt 完全一致。
- **代码超出右边框**：最长行 108（半角当宽）在 8pt Consolas 下最右约 549pt（页宽 595.3），留 20pt 余量以内（`check_reports.py` 的 `min_right_margin`）。
- 首行缩进用 `paragraph_format.first_line_indent = Pt(21)`（2 字符 × 10.5pt）。模板占位段原本是灰色 `BFBFBF`，写入正文要用默认黑色（不要沿用占位色）。

## 3. 表格里的“段前分页”不生效

- Word 的 `w:pageBreakBefore` 在**表格单元格内无效**；`keep_with_next` 也不可靠。
- 正确做法：在该段落**前**插入一个空段落，里面一个 run 只有 `run.add_break(WD_BREAK.PAGE)`（即 `<w:br w:type="page"/>`）。
- 目标定位用 **“规范化文本#第几次出现”**：如果只按文本匹配，会把同名标题（每讲三个“3．测试样例：”）全部插上分页。`fix_layout.py` 用页尾行 → 统计它在全文是第几次出现 → 写 `page_breaks.json`。
- 迭代：插一处分页会改变后续分页位置，需反复 build→export→检测，直到没有新孤行（`--rounds 4` 足够）。
- 孤行候选来自 `_layout_meta.json`：build 时登记的 `subhead` 与“短标签段”（去掉空白后以 `：` 结尾且 ≤16 字）。

## 4. 模板结构探测

- 合并单元格用 `row.cells` 会返回重复格；去重用相邻 `cell._tc is` 比较（`unique_cells`）。
- “学院”字段在模板里是**值格自带院校名**（如“计算机与信息学院”），没有“学院”标签。自动探测抓不到时用 `cover.cells` 写死 `[row, col]`。
- 封面窄格里 8 个汉字（“智能软件工程学院”“软件工程25-8”）会折两行——是列宽导致，**不要改列宽**；只可问用户是否接受缩字号。
- 栏目定位靠“首段包含关键词”（如 `实验目的`、`预习内容`、`项目摘要`、`实验结果`）。若模板标题措辞不同，换 `match` 关键词即可。

## 5. 内容与提交

- 提交说明常藏在图片里：`实验报告 1.pdf`… 命名（**中间有空格**）；必做与选做（选做可能加分）；文件夹与压缩包同名 `学号-姓名`；只收 PDF（docx 别进包）。
- 「先看后转」是硬要求：默认先交 `.docx`，用户点头才导 PDF、才打包；不要擅自改变交付节奏。
- `.zip`：顶层目录名 = 文件夹名；`testzip()` 应返回 `None`。
- 预览 PDF 放独立临时目录（如 `.verify/preview`），别混进交付目录。

## 6. 环境准备

```bash
pip install python-docx pymupdf pywin32 --index-url https://pypi.org/simple
```

- `pymupdf` 若主环境装不上，用其它可用 venv；`pip` 默认镜像不可用时要显式加 `--index-url https://pypi.org/simple`。
- 有 `pdfkit-py` skill 时，其 venv 自带 `pymupdf`，可直接用它读 PDF；但 Word COM 仍需 `pywin32`。
