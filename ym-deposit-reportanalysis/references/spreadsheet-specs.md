# 表格脚本 CLI 规格、`deposit_calc.py` 与自定义交付 API

> 本页在调用 `inspect_xlsx.py`、`render_xlsx.py`、`edit_xlsx.py`、`autofit_xlsx.py`、`recalc_audit.py`、`deposit_calc.py` 或编写自定义 Python 存款核算与填报脚本时按需加载。

## 1. 文件探查与复杂表头切片 (`scripts/inspect_xlsx.py`)

> 严禁对上传文件调用 `read_file` 或传入带盘符/本地绝对路径；只取文件名在 `./` 下通过下方命令读取，**所有文件路径、Sheet 名与参数必须加双引号包裹**（防空格/括号语法报错）。

```sh
"<skill-root>/scripts/.venv/bin/python" -I -B "<skill-root>/scripts/inspect_xlsx.py" --file "./原件.xlsx" --mode summary
"<skill-root>/scripts/.venv/bin/python" -I -B "<skill-root>/scripts/inspect_xlsx.py" --file "./原件.xlsx" --mode slice --sheet "Sheet1" --rows 1:30 --cols A:H --unmerge-fill
"<skill-root>/scripts/.venv/bin/python" -I -B "<skill-root>/scripts/inspect_xlsx.py" --file "./原件.xlsx" --range "A1:H30" --unmerge-fill
```

- `--file <path>`（也支持位置参数，必填，除非传 `--check`）：支持 `.xlsx`、`.xlsm`、`.xltx`、`.csv`、`.tsv`、`.xls`（`.csv`/`.tsv` 依次按 `utf-8-sig` → `gb18030` → `gbk` 与 UTF-16 BOM 解码；`.xls` 自动嗅探 HTML 表格 / XML 2003 / 文本表，二进制 CFB `.xls` 做可选 `xlrd` 兼容）。若传入名称因中文弯引号 `“”`/全角括号等标点与 `./` 实际文件名略有偏差且目录下唯一命中，会自动按真实文件读取并在返回 JSON 中附带 `resolved_file` 提示。
- `--mode <summary|slice>`：未传 `--range`/`--rows`/`--cols`/`--max-rows` 时默认 `summary`，传了区间参数时自动切为 `slice`。`summary` 返回所有 Sheet 名、`max_row`、`max_col`、合并单元格（最多 50 条及总数）、`has_formulas` 及前 5 行非空预览；`slice` 返回带行号与列字母的二维切片，`datetime`/`date` 自动转为 `YYYY-MM-DD`。
- `--range <ref>` / `--rows <START:END>` / `--cols <A:Z>` / `--max-rows <N>`：支持如 `A1:Z30` 或 `'Sheet 1'!A1:Z30` 的范围简写。若读取表过大需要全表提取，请分块切片或用 `run_py.py` 运行自定义脚本处理。
- `--unmerge-fill`：开启后在切片时自动将合并单元格的值向右下填充（`ffill`），消除 `None`，确保多级合并表头与纵向分类合并行准确对齐。
- `--max-cell-len <int>`（默认 `100`）：单格超长文本截断加 `...`。
- `--max-output-chars <int>`（默认 `0` 不限）：若需要控制 JSON 输出字符上限可显式传入；另 `read_xlsx.py` 默认 `--max-output-chars=32000`，大表请加 `--summary`、`--range` 或更小的 `--max-rows`。

## 2. 从 0 到 1 规范渲染 (`scripts/render_xlsx.py`) 与自适应列宽 (`scripts/autofit_xlsx.py`)

```sh
"<skill-root>/scripts/.venv/bin/python" -I -B "<skill-root>/scripts/render_xlsx.py" --config - --output "核心指标汇总.xlsx" <<'JSON'
{
  "theme": "corporate_blue",
  "sheets": [
    {
      "name": "核心指标汇总",
      "title": "2026年Q3存款业务核心指标分析",
      "freeze_panes": "A3",
      "data_source": "./clean_data.csv",
      "headers": [["机构名称", "存款余额(亿元)", "年增量(亿元)", "同比增速"]],
      "merge_ranges": [],
      "auto_merge_cols": ["A"],
      "col_formats": {"B": "#,##0.00", "C": "#,##0.00", "D": "0.00%"},
      "conditional_rules": [
        {"col": "D", "operator": "<", "value": 0, "style": "negative_red"},
        {"col": "D", "operator": ">", "value": 0, "style": "positive_green"}
      ],
      "highlight_rows": [{"row_index": -1, "style": "total"}],
      "sub_tables": [
        {
          "start_row": 15,
          "title": "指标权重参考矩阵",
          "style": "reference_matrix",
          "data": [["档位", "系数"], ["A档", 1.2]]
        }
      ]
    }
  ]
}
JSON
```

- 支持内联 `data` 或外部 `data_source`（`.csv`/`.tsv`/`.json`），严禁 `round()` 截断原始数值精度；支持公式字符串（`=SUM(...)`）。
- 渲染后自动调用 `autofit_xlsx.py`（ASCII=`1.0`、中文/全角=`2.1`、加粗×`1.1`、余量 `+4`，最小 `8`、最大 `50`，超宽自动 `wrap_text=True` 并撑高行高）、`recalc_audit.py` 与强制 `finalize_delivery` 归档。
- 独立调整列宽：`"<skill-root>/scripts/.venv/bin/python" -I -B "<skill-root>/scripts/autofit_xlsx.py" --file ./目标.xlsx [--sheet Sheet1]`。

## 3. 原格式无损修改 / 存款模板填报 (`scripts/edit_xlsx.py`)

```sh
"<skill-root>/scripts/.venv/bin/python" -I -B "<skill-root>/scripts/edit_xlsx.py" --input ./存款统计模板.xlsx --ops - --output "6月个人存款统计表.xlsx" <<'JSON'
{
  "sheets": {
    "分行汇总": {
      "update_cells": {
        "B2": "2026-06",
        "C4": 120.5,
        "D4": 145.368,
        "F4": "=IF(C4>0,(D4-C4)/C4,\"\")"
      },
      "write_tables": [
        {"start_cell": "A6", "data_source": "./branch_rows.csv", "mode": "overwrite", "clone_row_style": true}
      ],
      "append_rows": [
        {"data": [["03", "三分行", 80.0, 96.4]], "clone_last_row_style": true}
      ]
    }
  }
}
JSON
```

- 100% 保留原文件样式、合并单元格、公式、图表、条件格式与冻结窗格；`update_cells` 只改 `.value`；写入合并区域自动定位左上角主单元格；`write_tables` 支持 `overwrite` 与 `insert`（插入时自动下移下方合并区域并克隆参考行样式）；传 `--autofit-modified` 时对修改列只扩不缩。
- 完成后自动运行 `recalc_audit.py` 并强制归档（默认拒绝覆盖 `--input`，除非显式传 `--in-place`）。

## 4. 公式重算与质检门禁 (`scripts/recalc_audit.py`)

```sh
"<skill-root>/scripts/.venv/bin/python" -I -B "<skill-root>/scripts/recalc_audit.py" --file ./目标.xlsx [--no-recalc] [--timeout 60] [--deliver --protect-input ./原件.xlsx]
```

- 有 `soffice`/`libreoffice` 时隔离执行公式重算；缺失时在 JSON 中标记 `recalc_skipped: true` 并继续静态扫描（不崩溃）。
- 扫描所有 Sheet 的 `#REF!`、`#DIV/0!`、`#VALUE!`、`#NAME?`、`#N/A`、`#NUM!`、`#NULL!`（返回 `sheet`、`cell`、`value`、`formula`），并在 `warnings` 中提示“数字存为文本”（自动排除带前导零编号如 `"00123"`）。

## 5. 自定义 Python 脚本执行 (`run_py.py`) 与交付 API (`xlsx_delivery` / `run_xlsx_task.py`)

- **统一执行自定义脚本 (`scripts/run_py.py`)**：支持运行 `./`、`./tmp/` 下自定义脚本（自动探测 `./`、`./tmp/`、`.tmp/`、`temp/`、虚拟根目录映射 `/tmp/...` 与系统临时目录的真实完整路径）以及 `-c` 内联代码；**禁止裸写 `from _bootstrap import bootstrap`**，也不要直接裸调 `.venv/bin/python -I -B -c` 绕过 `run_py.py`。脚本内若需调用探查函数请使用 `from inspect_xlsx import inspect_file`（亦兼容 `inspect_xlsx` 别名）：
  ```sh
  "<skill-root>/scripts/.venv/bin/python" -I -B "<skill-root>/scripts/run_py.py" -c "import inspect_xlsx; print(inspect_xlsx.inspect_file('./原件.xlsx')['sheet_names'])"
  "<skill-root>/scripts/.venv/bin/python" -I -B "<skill-root>/scripts/run_py.py" "./tmp/extract_cohort_data.py"
  ```
- 复杂脚本严禁直接 `wb.save("最终.xlsx")` 或 `df.to_excel()`，须调用：
  - `xlsx_delivery.save_workbook_delivery(wb, "最终.xlsx", protected_inputs=[...], source_path=...)`
  - `xlsx_delivery.save_dataframe_delivery(df_or_dict, "最终.xlsx", protected_inputs=[...])`
  - 或写暂存文件后执行：`run_xlsx_task.py deliver ./暂存.xlsx "最终.xlsx" --protect-input ./原件.xlsx --remove-staged --compact-receipt`。

## 6. 存款口径计算引擎 (`scripts/deposit_calc.py`)

无第三方依赖，可直接由命令行调用或由自定义 Python 脚本导入（`import deposit_calc`），输出严格遵守缺失值不填 `0` 及存款业务规则：

```sh
"<skill-root>/scripts/.venv/bin/python" -I -B "<skill-root>/scripts/deposit_calc.py" --action yoy_increment <<'JSON'
{"current": 120.5, "prior": -10.5}
JSON
```

- **CLI `--action` 支持列表**：
  - `compare_periods`（`year`, `month`, 可选 `explicit_anchor`: `"较上月"`/`"上月末"`）
  - `yoy_increment`（`current`, `prior`，自动区分 $B>0 / B<0 / B=0$ 与缺失）
  - `level_ratio_to_growth`（`level_ratio`, `prior_amount`, `input_scale`: `"decimal"|"percent"`）
  - `rank_change`（`base_rank`, `current_rank`）
  - `share_ratio`（`part`, `total`）、`pp_diff`（`current_ratio`, `base_ratio`, `input_scale`: `"decimal"|"percent"`）
  - `red_branch_summary`（`branch_increments` 列表）、`branch_avg_increment`（`total_increment`, `branch_count`）
  - `deposit_deviation`（`month_end_balance`, `month_avg_balance`）、`deposit_stability`（`month`, `day10_increment`, `prev_month_end_increment`，含 1 月不算与 2 月环比不可得边界）
  - `cohort_summary`（`new`, `retain`, `churn` 三类，计算三类合计与分母含流失类的户均）
- **Python 导入附加函数**：除上述函数外，还提供 `red_branch_change(curr, prev)` 及 Excel 公式生成器 `excel_yoy_growth_formula`、`excel_level_ratio_growth_formula`、`excel_deviation_formula`、`excel_stability_formula`、`excel_cohort_avg_formula`。
