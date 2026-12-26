# report_spec.json 字段说明

```jsonc
{
  "template": "template.converted.docx",   // 模板（.docx；.doc 会自动用 Word 转）
  "out_dir": "学号-姓名",                   // 相对 spec 所在目录；输出目录
  "file_stem": "实验报告",                  // 默认 实验报告；文件名 = "<stem> <no>"
  "code_size": 8.0,                        // 所有代码块统一字号（pt）
  "meta_file": "_layout_meta.json",        // build 产出：候选标题清单（孤行检测用）
  "page_breaks_file": "page_breaks.json",  // fix_layout 维护：{no: ["规范化文本#第几次出现"]}

  "cover": {
    "cells": {                             // 可选；不写则自动按标签探测
      "实验名称": [0, 1], "姓名": [1, 1], "学院": [1, 2], "班级": [1, 4],
      "学号": [1, 6], "实验日期": [2, 1], "指导教师": [2, 3], "成绩": [2, 6]
    },
    "values": {                            // 全局值；reports[].cover 同键覆盖
      "姓名": "张三", "学院": "XX学院", "班级": "软件工程25-8",
      "学号": "2025000000", "指导教师": "李老师"
    }
  },

  "reports": [
    {
      "no": 1,
      "file_name": "实验报告 1",            // 可省略，默认 "<file_stem> <no>"
      "cover": { "实验名称": "实验一 xxx", "实验日期": "2026-10-12" },
      "sections": [
        { "match": "实验目的",              // 匹配该栏首段文字包含此关键词
          "blocks": [ {"kind":"p","text":"1．……"} ] },
        { "match": "预习内容", "blocks": [ ... ] },
        { "match": "项目摘要", "blocks": [ ... ] },
        { "match": "实验结果", "blocks": [
            {"kind":"subhead","text":"问题一　xxx"},
            {"kind":"p","label":"1．题目分析：","text":"……"},
            {"kind":"p","text":"2．算法描述："},
            {"kind":"p","text":"（1）……"},
            {"kind":"lines","prefix":"输入：","lines":["10","1 50"]},
            {"kind":"p","text":"说明：……"},
            {"kind":"p","text":"4．源程序：","indent":false},
            {"kind":"code","code":"#include <bits/stdc++.h>\n..."}
        ] }
      ]
    }
  ],

  "checks": {
    "forbid_texts": ["走迷宫", "八皇后"],
    "code_must_contain": ["cin", "cout", "endl"],
    "code_must_not_contain": ["scanf", "printf"],
    "code_return_indent": 4,
    "min_right_margin": 20
  }
}
```

## 说明

- **field keys（cover 的键）**：模板里能对上的标签名，如 `实验名称`、`姓名`、`班级`、`学号`、`实验日期`、`指导教师`、`成绩`，以及值格里藏着的 `学院`。有显式 `cells` 就按 `[row, col]`（python-docx 逻辑坐标，合并格任取该格内任一列即可）取；没有则自动：先找“文字等于键的格→其右邻格”，再找“文字包含键的格→自身”。
- **sections.match**：对模板每个单元格的**首段文字**做去空白包含匹配；模板四栏写“一、实验目的和要求”之类时填关键词 `实验目的` 即可。匹配到后保留模板原有的首段（标题），清空其后的占位段落再写入内容。
- **blocks**：
  - `p`：`label`（加粗前缀，可省略）、`text`、`indent`（默认 true=首行缩进 2 字符）。
  - `subhead`：粗体子标题（段前 6pt、与下段同页），会登记为孤行候选。
  - `lines`：`prefix`（加粗前缀）+ `lines` 数组，段内软换行。
  - `code`：整段等宽 8pt。不要在里面用制表符；行数为实际行。
  - 短标签段（`p` 的文字去掉空白后以 `：` 结尾且 ≤16 字符）也会登记为孤行候选（如 `3．测试样例：`）。
- **`cover` 覆盖**：`reports[].cover` 覆盖 `cover.values` 同名字段；`实验名称`、`实验日期` 建议放在这里。
- **路径**：`template`、`out_dir`、`meta_file`、`page_breaks_file` 都相对 spec 文件所在目录。
- **page_breaks.json** 由 `fix_layout.py` 生成，不要手改（格式 `{"1":["问题二约瑟夫环#1"]}`）。
