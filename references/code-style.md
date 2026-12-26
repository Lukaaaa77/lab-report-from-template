# C++ 代码规范（写进实验报告源程序时）

本规范来自「算法实训」六次实验报告的实际修改要求，作为通用默认；若用户另有要求从其要求。

## 风格

- **只写 C++ 风格**：输入 `cin >>`，输出 `cout << ... << endl`；**不出现** `scanf` / `printf` / `puts` / `gets`。
- 头文件 `#include <bits/stdc++.h>` + `using namespace std;`。
- 读入量大（N ≥ 1e5，或有 1e6 数字/字符网格）时 `main` 开头加：
  ```cpp
  ios::sync_with_stdio(false);
  cin.tie(nullptr);
  ```
- 换行用 `endl`；输出空格分隔用 `if (i) cout << ' ';`，不要用 `printf("%s%d", ...)` 技巧。
- 缩进 **4 个空格一级**，不要 Tab。函数体、`if/for/while` 的花括号内语句统一 4 空格；嵌套层级逐级 +4。

## 对齐（用户会逐条看）

- `main` 内的 `return 0;` 与 `int n;`、`cout << ...` 等语句同一缩进（4 空格，即 `    return 0;`）。
- 函数内的 `return`（如 `return false;`、`return d;`）按所在层级缩进，别为了“对齐”拉到同一列。
- **所有代码段用同一字号**（默认 8.0pt Consolas）：字号不同会导致缩进宽度不同，PDF 里同一级语句（及 `return 0;`）的 x 坐标不一致。
- 代码行最长控制在 ~108 字符（8pt Consolas 时约 475pt），超了会有折行风险；长表达式可拆行或缩短变量名。

## 模板里的字体设置（build_reports.py 已处理）

- 等宽 run：`ascii=Consolas, hAnsi=Consolas, eastAsia=宋体, cs=Consolas`，**不要设 `w:hint="eastAsia"`**（否则 ASCII 也被当中文用宋体，代码看起来像正文）；字号 `w:sz` 为半磅值，8pt → `17`。
- 正文 run：沿用模板默认（ascii Times New Roman，eastAsia 宋体），只设 `hint=eastAsia`；字号 10.5pt（五号）或跟模板。
- 代码做成**一个段落**，行与行之间软换行（`run.add_break()`），整段 `space_before/after ≈ 2pt`、单倍行距。

## 检查清单（可自动）

- `code_must_contain`: `["cin", "cout", "endl"]`；`code_must_not_contain`: `["scanf", "printf"]`
- 每一行 `strip() == "return 0;"` 必须以 4 个空格开头（`checks.code_return_indent = 4`）
- 换行、注释：中文注释可保留（用 `//`），不写大段块注释
