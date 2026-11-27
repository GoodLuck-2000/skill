# XLSX JSON 规格与自定义脚本交付 API

## 1. `run_xlsx_task.py create` 输入 JSON 规格

支持单表简写（顶层直接写 `columns`/`rows`）或多表完整结构 `sheets`：

```json
{
  "font": {"name": "Arial", "size": 10},
  "financial_model": true,
  "sheets": [
    {
      "name": "Assumptions",
      "columns": ["指标", "数值", "说明"],
      "rows": [
        ["基准收入 ($mm)", {"value": 1000, "number_format": "$#,##0;($#,##0);-", "role": "input"}, "来源：用户输入"],
        ["年增长率", {"value": 0.15, "number_format": "0.0%", "role": "assumption"}, "关键假设（黄底蓝字）"]
      ],
      "freeze_panes": "A2",
      "auto_filter": true,
      "column_widths": {"A": 22, "B": 16, "C": 28}
    },
    {
      "name": "Forecast",
      "columns": ["年份", "收入 ($mm)"],
      "rows": [
        ["2024", {"formula": "=Assumptions!$B$2", "number_format": "$#,##0;($#,##0);-", "role": "cross_sheet"}],
        ["2025", {"formula": "=B2*(1+Assumptions!$B$3)", "number_format": "$#,##0;($#,##0);-", "role": "formula"}]
      ],
      "charts": [
        {
          "type": "col",
          "title": "收入预测",
          "data_range": "B1:B3",
          "categories_range": "A2:A3",
          "position": "D2",
          "x_title": "年份",
          "y_title": "收入 ($mm)"
        }
      ]
    }
  ]
}
```

### 单元格对象可用字段
- `value`（标量、`{"date": "YYYY-MM-DD"}` 或 `{"datetime": "..."}`）或 `formula`（以 `=` 开头，自动禁用 `XLOOKUP`/`XMATCH`/`SORT`/`FILTER`/`UNIQUE`/`SEQUENCE` 并检查括号配平及 `_xlfn.` 前缀）
- `number_format`（自动检查引号闭合）
- `role`：`"input"`（蓝字）、`"formula"`（黑字）、`"cross_sheet"`（绿字）、`"external"`（红字）、`"assumption"`（黄底蓝字）
- `font`（`name`/`size`/`bold`/`italic`/`color`）、`fill`（十六进制色值或 `{"color": "..."}`）、`alignment`、`border`（`"thin"`/`"total"`/边框字典）、`comment`

## 2. `run_xlsx_task.py edit` 输入 JSON 规格

支持以下受控编辑字段（默认保护源文件与已有样式）：
- `add_sheets`: `[{"name": "NewTab", "index": 1}]`
- `rename_sheets`: `{"OldName": "NewName"}`
- `delete_sheets`: `["UnusedTab"]`
- `set_cells`: `[{"sheet": "Sheet1", "cell": "B5", "value": 120, "preserve_style": true}]`（也可用 `formula`、`number_format`、`comment`；自动拦截非左上角的 `MergedCell`）
- `append_rows`: `[{"sheet": "Sheet1", "rows": [["2026", 1322]], "copy_previous_style": true}]`
- `add_columns`: `[{"sheet": "Sheet1", "headers": ["毛利率"], "rows": [[{"formula": "=C2/B2", "number_format": "0.0%"}]], "copy_adjacent_style": true}]`
- `insert_rows` / `delete_rows` / `insert_cols` / `delete_cols`: `[{"sheet": "Sheet1", "idx": 5, "amount": 1}]`
- `set_column_widths` / `add_charts`

## 3. 自定义 Python 脚本中强制归档的交付 API

当需要用 `openpyxl` 或 `pandas` 编写复杂脚本时，**禁止直接 `wb.save("最终.xlsx")`**，请加载 `xlsx_delivery`：

```python
import sys
from pathlib import Path
sys.path.insert(0, str(Path("<skill-root>") / "scripts"))

import openpyxl
from xlsx_delivery import save_workbook_delivery

wb = openpyxl.load_workbook("./原件.xlsx")
# ... 执行自定义单元格、样式、透视或复杂建模逻辑 ...
result = save_workbook_delivery(
    wb,
    "财务模型_更新版.xlsx",
    protected_inputs=["./原件.xlsx"],
    source_path="./原件.xlsx",
)
# 自动完成暂存 -> recalc.py 重算 -> 零公式错误校验 -> 原子发布 -> 强制 SHA-256 归档！
```

若使用 `pandas`（支持单个 `DataFrame` 或 `{sheet_name: DataFrame}` 多表字典）：

```python
from xlsx_delivery import save_dataframe_delivery

result = save_dataframe_delivery(
    {"明细": df_detail, "汇总": df_summary},
    "清洗后汇总.xlsx",
    protected_inputs=["./脏数据.csv"],
)
```
