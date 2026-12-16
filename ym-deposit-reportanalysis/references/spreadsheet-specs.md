# 表格脚本 CLI 规格、`deposit_calc.py` 与自定义交付 API

> 本页在调用 `inspect_xlsx.py`、`render_xlsx.py`、`edit_xlsx.py`、`autofit_xlsx.py`、`recalc_audit.py`、`deposit_calc.py` 或编写自定义 Python 存款核算与填报脚本时按需加载。

## 1. 文件探查与复杂表头切片 (`scripts/inspect_xlsx.py`)

> 严禁对上传文件调用 `read_file` 或传入带盘符/本地绝对路径；只取文件名在 `./` 下通过下方命令读取，**所有文件路径、Sheet 名与参数必须加双引号包裹**（防空格/括号语法报错）。

```sh
".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/inspect_xlsx.py" --file "./原件.xlsx" --mode summary
".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/inspect_xlsx.py" --file "./原件.xlsx" --mode slice --sheet "Sheet1" --rows 1:30 --cols A:H --unmerge-fill
".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/inspect_xlsx.py" --file "./原件.xlsx" --range "A1:H30" --unmerge-fill
```

- `--file <path>`（也支持位置参数，必填，除非传 `--check`）：支持 `.xlsx`、`.xlsm`、`.xltx`、`.et`、`.ett`、`.csv`、`.tsv`、`.xls`（`.csv`/`.tsv` 依次按 `utf-8-sig` → `gb18030` → `gbk` 与 UTF-16 BOM 解码；`.xls` 自动嗅探 HTML 表格 / XML 2003 / 文本表，二进制 CFB `.xls` 依次尝试 `xlrd` 与内置零依赖 `_biff_compat` BIFF8/BIFF5 解码；`.et`/`.ett` 按魔数自动识别 OOXML ZIP（兼容缺 `_rels/.rels`、根目录 `workbook.xml`、UTF-8 BOM/GBK XML 及无 `r` 属性顺序单元格）、CFB 内嵌 `zlib`-OOXML、HTML/XML/文本导出、`soffice`/`xlrd`/`python-calamine` 及内置纯 Python BIFF8/BIFF5 读取，加密或纯封闭私有 `ETStream` 无解码器时附带流名称与头字节诊断信息明确报错）。若传入名称因中文弯引号 `“”`/全角括号等标点与 `./` 实际文件名略有偏差且目录下唯一命中，会自动按真实文件读取并在返回 JSON 中附带 `resolved_file` 提示。
- `--mode <summary|slice>`：未传 `--range`/`--rows`/`--cols`/`--max-rows` 时默认 `summary`，传了区间参数时自动切为 `slice`。`summary` 返回所有 Sheet 名、`sheet_state`（非可见页标记为 `hidden` 或 `veryHidden`）、`max_row`、`max_col`、合并单元格（最多 50 条及总数）、`has_formulas` 及前 5 行非空预览；`slice` 返回带行号与列字母的二维切片，`datetime`/`date` 自动转为 `YYYY-MM-DD`。
- `--range <ref>` / `--rows <START:END>` / `--cols <A:Z>` / `--max-rows <N>`：支持如 `A1:Z30` 或 `'Sheet 1'!A1:Z30` 的范围简写。若读取表过大需要全表提取，请分块切片或用 `run_py.py` 运行自定义脚本处理。
- `--unmerge-fill`：开启后在切片时自动将合并单元格的值向右下填充（`ffill`），消除 `None`，确保多级合并表头与纵向分类合并行准确对齐。
- `--max-cell-len <int>`（默认 `100`）：单格超长文本截断加 `...`。
- `--max-output-chars <int>`：`inspect_xlsx.py` 与 `read_xlsx.py` **默认均限制 `--max-output-chars=20000`**（防大表 JSON 撑爆上下文；`inspect_xlsx.py` 如确需无限制可显式传 `0`），超限时请改用 `--summary`、缩小 `--range`/`--rows`/`--max-rows`，或直接交 `run_py.py` 在内存里读取。`run_py.py` 默认同样对超过 20K 字符的失控 stdout 做头尾保留截断。

## 2. 从 0 到 1 规范渲染 (`scripts/render_xlsx.py`) 与自适应列宽 (`scripts/autofit_xlsx.py`)

```sh
".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/render_xlsx.py" --config - --output "核心指标汇总.xlsx" <<'JSON'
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
- 渲染后自动调用 `autofit_xlsx.py`（ASCII=`1.0`、中文/全角=`2.1`、加粗×`1.1`，数值/日期按 `number_format` 含千分位/正负号括号及字号留足安全边距且**不对数字折行**，无缓存公式按格式兜底至少 `14`–`20` 列宽，长文本超宽自动 `wrap_text=True` 并撑高行高）、`recalc_audit.py` 与强制 `finalize_delivery` 归档。
- 独立调整列宽：`".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/autofit_xlsx.py" --file ./目标.xlsx [--sheet Sheet1]`。

## 3. 原格式无损修改 / 存款模板填报 (`scripts/edit_xlsx.py`)

```sh
".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/edit_xlsx.py" --input ./存款统计模板.xlsx --ops - --output "存款统计模板_已填充.xlsx" <<'JSON'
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

- `--ops` / `--input` 支持 `.xlsx`/`.xlsm`/`.xltx` 以及可无损读取的 OOXML / CFB 内嵌 `zlib`-OOXML / LibreOffice 转码 `.et`/`.ett` 模板；输出成品统一交付为全新 `.xlsx`/`.xlsm`/`.xltx`（`.ett`/`.et` 模板填完后自动清模板标记输出 `<原模板名>_已填充.xlsx`）。
- **`--ops` 参数规范（严禁裸数组与超长参数）**：必须使用 `--ops - <<'JSON'`（或已核实的 `./ops.json` 文件）传递 `{"sheets": {"工作表名": ...}}` JSON 对象，**禁止把超长 JSON 字符串直接跟在 `--ops` 后面，也禁止传 `[{"row":6,"col":2,"value":...}]` 裸数组**；若需按 `(row, col)` 循环回填大批量分散单元格，直接改用 `run_py.py - <<'PY'` + `openpyxl` + `xlsx_delivery.save_workbook_delivery()`。
- 100% 保留原文件样式、合并单元格、公式、图表、条件格式与冻结窗格；`update_cells` 只改 `.value`；写入合并区域自动定位左上角主单元格；`write_tables` 支持 `overwrite` 与 `insert`（插入时自动下移下方合并区域并克隆参考行样式）；默认启用 `--autofit-modified`（可用 `--no-autofit-modified` 关闭），对修改列及含公式列执行“只扩不缩”列宽自适应（保留已设自动换行的备注列宽，防止数字/公式显示 `#####`）。
- 完成后自动运行 `recalc_audit.py` 并强制归档（**严禁覆盖 `--input`、`--protect-input` 或 `./` 中已存在的任何原文件——`--in-place` 已禁用，必须指定全新 `--output` 文件名如 `<原模板名>_已填充.xlsx`**）。

## 4. 轻量核验与可选重算门禁 (`scripts/recalc_audit.py`)

```sh
".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/recalc_audit.py" --file ./目标.xlsx [--recalc --timeout 60] [--deliver --protect-input ./原件.xlsx]
```

- 默认执行**几十毫秒级轻量静态核验**（不启动 LibreOffice，标记 `recalc_skipped: true`，立即扫描全表语法、除零公式、`#REF!`、`#DIV/0!`、`#VALUE!`、`#NAME?`、`#N/A`、`#NUM!`、`#NULL!` 及前 15 条“数字存为文本”警告）；仅当确需回写缓存计算值时传 `--recalc` 触发 LibreOffice 重算。
- 若已通过 `edit_xlsx.py`、`render_xlsx.py`、`run_xlsx_task.py` 或 `xlsx_delivery.save_workbook_delivery()` 交付且回执含 `verification_done: true` / `total_errors: 0`，**禁止再额外重复运行 `recalc_audit.py`**（避免无意义耗时或引发循环确认）。

## 5. 自定义 Python 脚本执行 (`run_py.py`) 与交付 API (`xlsx_delivery` / `run_xlsx_task.py`)

- **区分内置脚本与模型自建脚本**：`inspect_xlsx.py` / `read_xlsx.py` / `edit_xlsx.py` / `render_xlsx.py` / `autofit_xlsx.py` / `recalc_audit.py` / `deposit_calc.py` / `run_xlsx_task.py` 均属内置脚本，直接按 `".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/<脚本>.py" ...`（无 `.venv` 时用 `python3 -I -B`）调用，不要再套 `run_py.py` 或猜 `.skills/.../` 路径。
- **统一执行模型自建脚本 (`scripts/run_py.py`)**：优先使用 `-` 配合单引号 `<<'PY'` heredoc 免文件执行（**避免在双引号 `-c "..."` 内用 `\"` 转义 f-string 键名**）；若写了临时 `.py` 文件（**严禁命名为 `pandas.py`、`numpy.py`、`openpyxl.py`、`testing.py`、`test.py` 等包同名文件**，防模块遮蔽导致 `pandas` 循环导入），**调用前先用 `ls -la ./ ./tmp/` 查明实际路径**再传给 `run_py.py`。读取单元格**一律用 1-based `ws.cell(row=r, column=c).value` 或 `ws.iter_rows(values_only=True)`，严禁写 `ws[row][col]` 下标**（防空行/只读工作表报 `IndexError: tuple index out of range`；经 `run_py.py` 运行亦已做安全兜底）。**禁止裸写 `from _bootstrap import bootstrap`**，也不要绕过 `run_py.py` 直接裸调 `python3 -c`。脚本内支持 `from inspect_xlsx import inspect_file` / `from read_xlsx import read_file`（均兼容 `inspect_xlsx` / `read_xlsx` 别名），`openpyxl` 工作表标准列数属性为 `ws.max_column`（经 `run_py.py` 运行时亦兼容只读 `ws.max_col`、内置只读 `open()`/`load_workbook()` 中文弯引号容错，以及对 `.et`/`.ett` 的 `openpyxl.load_workbook()` 与 `pd.read_excel()` 自动转换读取与原件防覆写保护）：
  ```sh
  ".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/run_py.py" - <<'PY'
  import pandas as pd
  from inspect_xlsx import inspect_xlsx
  print(inspect_xlsx("./原件.xlsx", mode="summary")["sheet_names"])
  PY
  ls -la ./ ./tmp/ && ".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/run_py.py" "./tmp/extract_cohort_data.py"
  ```
- 复杂脚本严禁直接 `wb.save("最终.xlsx")` 或 `df.to_excel()`，须调用：
  - `xlsx_delivery.save_workbook_delivery(wb, "<原模板名>_已填充.xlsx", protected_inputs=[...], source_path=...)`（`run_py.py` 与 `xlsx_delivery` 会自动追踪已打开的模板/源文件并拦截 `wb.save` 或同名覆盖 `./` 现存文件，输出必须为全新文件名）
  - `xlsx_delivery.save_dataframe_delivery(df_or_dict, "最终.xlsx", protected_inputs=[...])`
  - 或写暂存文件后执行：`run_xlsx_task.py deliver ./暂存.xlsx "最终.xlsx" --protect-input ./原件.xlsx --remove-staged --compact-receipt`。

## 6. 存款口径计算引擎 (`scripts/deposit_calc.py`)

无第三方依赖，可直接由命令行调用或由自定义 Python 脚本导入（`import deposit_calc`），输出严格遵守缺失值不填 `0` 及存款业务规则：

```sh
".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/deposit_calc.py" --action yoy_increment <<'JSON'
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
