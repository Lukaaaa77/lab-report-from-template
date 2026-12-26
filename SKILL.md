---
name: lab-report-from-template
display_name: 实验报告模板套打
display_name_en: Lab Report from Template
description: "按学校或课程提供的实验报告模板（.doc/.docx 表格式模板）批量生成多份格式不变的实验报告：只替换模板单元格文字，生成 N 份 .docx，可导出 PDF 并按“学号-姓名”打包 zip。当用户提供实验报告模板并要求“按模板写/填实验报告”“每讲一份”“排版不要动”“先看 docx 再审阅转 PDF”“实验报告打包提交”时使用。适用于任何“套模板、只换内容”的批量报告任务，不限于某门课程。"
description_zh: "按表格式实验报告模板批量套打生成多份 docx/PDF，严格保留原版式，并自动完成体检、修版与打包提交。"
description_en: "Batch-fill table-based lab report templates into multiple docx/PDF files with unchanged layout, plus automated QA, layout fixes and zip packaging."
examples_zh:
- "按这个实验报告模板，把第一讲到第六讲各生成一份，排版不要动"
- "先给我 docx 审阅，确认后再转 PDF 并打包成 学号-姓名.zip"
- "封面姓名学号班级日期是……，帮我按模板填好"
examples_en:
- "Fill this lab report template for lectures 1 to 6 without changing the layout"
- "Generate docx first for review, then export PDFs and pack them into a zip"
- "Fill in the cover fields and generate one report per lecture"
version: 1.0.0
author: "Lukaaaa77"
---

# 实验报告模板套打（lab-report-from-template）

## 何时使用

- 用户提供 `.doc` / `.docx` 的实验报告模板（通常是封面表格 + 几个固定栏目），要求按模板批量产出多份报告（如第一讲…第六讲各一份）。
- 要求「排版不要动 / 保留模板样式」「每讲一份」「先给我看 docx，再转 PDF / 打包」。
- 需要按提交要求整理：`实验报告 1.pdf`…、放入 `学号-姓名\` 文件夹、压成同名 zip。

不适用：从零设计版式、写论文排版、把成品再改样式。这里的原则是**模板是法律，只换文字**。

## 核心原则

1. **模板是法律**：只替换单元格里的文字；不改 `tblGrid` 列宽、边框、合并、页面设置、页边距；原模板文件永远只读，改的是副本。
2. **先问再动**：姓名、学号、班级、学院、指导教师、各讲日期、做哪几讲（含可选/加分项）、文件/压缩包命名——缺一个都先问。日期常按讲次不同，别默认全同一天。
3. **先审后转**：默认先交 `.docx` 让用户过目；用户说通过/可以后，再导 PDF、再压 zip。用户若明确说“直接转”才跳过。
4. **表内改字体只动 run**：正文沿用模板默认（docDefaults 通常是 宋体 + Times New Roman），不要全局设中文字体；只有代码段换 Consolas。

## 工作流

### Step 1 收参数（缺项先问用户）

一次列清，别猜：模板路径；做哪几份及各讲名称；封面字段值；每份的**日期**；输出文件夹名（如 `学号-姓名`）；是否要选做/加分项；交付节奏（docx 审阅 → PDF → zip）。

### Step 2 转存模板为 .docx

```bash
python scripts/template_to_docx.py "模板.doc" "work/template.converted.docx"
```

`.docx` 直接复制即可。旧 `.doc` 走本机 Word COM（Windows）。注意路径可能带乱分隔符（例如 `C:\Users\x\Downloads模板.doc` 实际在用户目录下）——先确认文件真实存在再转，别改用户路径。

### Step 3 探模板

```bash
python scripts/inspect_template.py "work/template.converted.docx"
```

读输出：几张表、每行几个独立格、每格首段文字与是否粗体。据此确定：

- 表格在 `doc.tables[0]`（多个表就改 `build_reports.py` 的 table 选择）；
- 封面字段的格坐标 `cover.cells`（如 `实验名称:[0,1]`、`姓名:[1,1]`、`班级:[1,4]`、`学号:[1,6]`、`实验日期:[2,1]`、`指导教师:[2,3]`）；
- 四个栏目行的“首段文字匹配词”：取标题里的关键词即可（如 `实验目的`、`预习`、`摘要`、`实验结果`）。

**「学院」这类没有标签的值格**：模板里往往直接写着一个院校名（如“计算机与信息学院”），没有“学院”二字作标签。自动探测含“学院”的格子或干脆在 `cover.cells` 里写明坐标最稳。

### Step 4 写 `report_spec.json`

照 `assets/report_spec.example.json` 的 schema。要点（详见 `references/spec-schema.md`）：

- `template` / `out_dir` 相对 spec 文件所在目录解析；`file_stem` 默认 `实验报告`。
- `cover.values` 是全局字段，`reports[].cover` 覆盖（通常放 `实验名称`、`实验日期`）。
- `reports[].sections[].match` 填标题关键词；`blocks` 是有序的内容块：
  - `{"kind":"p","label":"1．题目分析：","text":"…"}` 普通段（首行缩进 2 字）
  - `{"kind":"subhead","text":"问题一　查询数据"}` 粗体小标题
  - `{"kind":"lines","prefix":"输入：","lines":["10","1 50",…]}` 一个段落内多行
  - `{"kind":"code","code":"#include <bits/stdc++.h>\n…"}` 代码段（等宽、统一字号）
  - `p` 的 `indent=false` 可取消首行缩进
- 内容写法见 `references/report-structure.md`（四段法）；代码规范见 `references/code-style.md`。
- `code_size` 默认 8.0，**全部代码块用同一字号**，不要按每题自己算——否则不同页缩进宽度不一致。
- `page_breaks_file` 默认 `page_breaks.json`（由 fix_layout 维护，不用手填）。

### Step 5 生成 docx

```bash
python scripts/build_reports.py --spec report_spec.json
```

输出 `out_dir\实验报告 i.docx` 和同目录 `_layout_meta.json`（记录候标题文本，供孤行检测用）。看到 `[warn] 找不到字段格` 就回去改 `cover.cells`。

### Step 6 docx 级体检（不依赖 PDF）

```bash
python scripts/check_reports.py --spec report_spec.json --no-pdf
```

检查：封面值是否都在文档里（去空白后匹配，能容忍换行）；旧示例文字残留（`checks.forbid_texts`）；代码是否满足 `code_must_contain` / `code_must_not_contain`；`return 0;` 缩进是否够。

### Step 7 导出 PDF（用户同意后）

```bash
python scripts/export_pdf.py --spec report_spec.json
```

Word `ExportAsFixedFormat(dst, 17)`。输出到 `out_dir` 同名 `.pdf`。

### Step 8 修「页尾孤行标题」并 PDF 级体检

```bash
python scripts/fix_layout.py --spec report_spec.json --rounds 4
python scripts/check_reports.py --spec report_spec.json
```

`fix_layout` 反复：build → export → 看每页最后一行是否还是某个“候标题” → 记录 `规范化文本#第几次出现` 到 `page_breaks.json` → rebuild。检查 PDF：页尾孤行、文字是否越右界（`checks.min_right_margin`）、页数。

**为什么要插段落而不是设段落属性**：Word 中 `w:pageBreakBefore` 在**表格单元格内不生效**；必须插入一个只含 `<w:br w:type="page"/>` 的段落。

### Step 9 交付与打包

先交 docx 给用户审阅（可另存 PDF 预览放临时目录，不要放交付目录）。用户确认后：

```bash
python scripts/pack_zip.py "out_dir/学号-姓名"        # 只收 .pdf，压到同级 同名.zip
```

zip 内顶层目录 = 文件夹名，文件 = `实验报告 1.pdf`…；`docx` 留在文件夹但默认不进包。核对 z.testzip()。

## 必须知道的坑（详细见 references/pitfalls.md）

- 模板里代码 run 设字体时 **不要带 `w:hint="eastAsia"`**，否则 ASCII 也被当中文、代码变成宋体；等宽字体要设 ascii/hAnsi=Consolas、eastAsia=宋体、去掉 hint。
- 代码字号不统一 → 各题 `return 0;` 横向对不齐；同一字号 + 4 空格一级缩进后，PDF 里 main 级 `return 0;` 应全部同一个 x（约 67.5pt）。
- 同名标题（每讲三个“3．测试样例：”）按“文本#第几次出现”定位，不能全插。
- Word COM：用 `win32com.client.DispatchEx` 而非反复 shell 调 `powershell`；异常退出会留 `WINWORD.EXE` 锁住 docx → 报 PermissionError；导完 `doc.Close(False)`、`word.Quit()`。
- pymupdf 打开的 PDF 必须 `close()`，否则同名 PDF 再导出会被锁。
- 封面窄格里的长中文（如“智能软件工程学院”“软件工程25-8”）会折成两行——这是模板列宽导致的，**别为了好看改列宽**；要改善只能问用户是否接受缩字号。
- 表格里 `pageBreakBefore` 无效（见 Step 8）；检测孤行的标志：页最后一行等于 `问题X…` 或短标签 `3．测试样例：` 等“候标题”（build 时从 subhead 与短标签段收集进 `_layout_meta.json`）。
- 提交命名规则在图片/文字要求里：`实验报告 1.pdf`… 空格别漏；文件夹与压缩包同名 `学号-姓名`。

## 脚本清单

| 脚本 | 作用 |
|---|---|
| `scripts/template_to_docx.py` | `.doc`→`.docx`（Word COM），`.docx` 直接复制 |
| `scripts/inspect_template.py` | 打印模板表/行/格结构与字段候选位 |
| `scripts/build_reports.py` | 按 spec 生成各份 docx（只换文字；分页按 page_breaks.json） |
| `scripts/export_pdf.py` | Word 批量导出 PDF（`--only 1,3` 可选） |
| `scripts/fix_layout.py` | build+export+孤行检测+插分页 迭代 |
| `scripts/check_reports.py` | 字段/占位残留/代码规则/孤行/越界 体检 |
| `scripts/pack_zip.py` | 按 `学号-姓名` 压 zip（默认只 PDF） |

## 依赖

Python：`python-docx`（读写 docx）、`pymupdf`（读 PDF 校验）；Word COM 需要装 Microsoft Word 的本机（Windows）+ `pywin32`。若缺包：`pip install python-docx pymupdf pywin32 --index-url https://pypi.org/simple`。

先跑 `python scripts/check_reports.py --spec ... --no-pdf` 再导出；不要跳过孤行修正（表格里很常见）。
