# 实验报告模板套打 · lab-report-from-template

一个用于 WorkBuddy 的自定义 Skill：按学校/课程提供的实验报告模板（`.doc` / `.docx` 表格式模板）批量生成多份**版式完全不变**的实验报告，只替换模板单元格里的文字；可导出 PDF、按页尾孤行自动修版，并按「学号-姓名」打包提交。

适用于任何「套模板、只换内容」的批量报告任务，不限于特定课程。

## 典型用法

在 WorkBuddy 对话中直接说：

- 「按这个实验报告模板，帮我把第一讲到第六讲各生成一份，排版不要动」
- 「先给我 docx 审阅，确认后再转 PDF 并打包成 学号-姓名.zip」
- 「封面姓名/学号/班级/日期是……，每讲日期分别是……」

Skill 会先一次性问清缺失参数，再按步骤执行：转换模板 → 探测表格结构 → 写 `report_spec.json` → 生成 docx → docx 体检 → 导出 PDF → 修页尾孤行 → 打包 zip。

## 目录结构

```
lab-report-from-template/
├── SKILL.md                          # 技能说明与工作流（YAML frontmatter 含 name/description）
├── assets/report_spec.example.json   # 报告配置示例
├── references/                       # spec schema、四段法内容规范、代码规范、踩坑清单
└── scripts/                          # 7 个 Python 脚本
    ├── template_to_docx.py           # .doc → .docx（Word COM）
    ├── inspect_template.py           # 打印模板表/行/格结构
    ├── build_reports.py              # 按 spec 生成多份 docx
    ├── export_pdf.py                 # 批量导出 PDF
    ├── fix_layout.py                 # 迭代修页尾孤行标题
    ├── check_reports.py              # 字段/残留/代码/孤行/越界体检
    └── pack_zip.py                   # 按「学号-姓名」打包 zip（默认只收 PDF）
```

## 安装

### 方式一：作为技能包导入 WorkBuddy

1. 下载本仓库的 zip（或 `git clone`）。
2. 打开 WorkBuddy → 左侧「专家·技能·连接器」→「技能」页签 → 右上角「+ 添加技能」→「上传技能」。
3. 选择解压后的文件夹或 zip（需包含 `SKILL.md` 且头部有 YAML `name` / `description`）。

### 方式二：手动安装

将整个 `lab-report-from-template` 文件夹复制到 `~/.workbuddy/skills/` 下，重启客户端即可。

### 方式三：配置为本机市场源

把本仓库作为 skill 仓库源添加到 WorkBuddy 的技能市场源中，可随仓库更新同步。

## 依赖

- Python 3.8+
- `python-docx`（读写 docx）、`pymupdf`（读 PDF 校验）
- 导出 PDF 与转换旧版 `.doc` 需要 Windows 本机安装 Microsoft Word，以及 `pywin32`

```bash
pip install python-docx pymupdf pywin32
```

## 设计原则

1. **模板是法律**：只替换单元格文字，不改 `tblGrid` 列宽、边框、合并与页面设置；原模板只读。
2. **先问再动**：姓名、学号、班级、学院、指导教师、各讲日期、做哪几讲、命名方式缺一不可。
3. **先审后转**：默认先交 `.docx` 供审阅，确认后再导 PDF、压 zip。
4. **可复现体检**：生成后先做 docx 级体检，再做 PDF 级体检（页尾孤行、右边界、页数）。

常见坑与解决方案见 [`references/pitfalls.md`](references/pitfalls.md)。

## 许可

MIT License，见 [LICENSE](LICENSE)。

> 说明：本技能为个人实践项目，按「现状」提供，不承诺持续维护；使用前请自行核对生成的报告内容。
