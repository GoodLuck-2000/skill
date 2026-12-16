---
name: ym-deposit-reportanalysis
version: 0.4.0
description: >-
  个人存款数据统计与表格模板填报专家技能。适用于读取个人存款相关的 .xlsx/.xlsm/.xltx/.et/.ett/.xls/.csv/.tsv 数据文档，依据个人存款数据统计业务规则完成模板与源文件映射、口径核验与指标计算（时点/年增量/年日均区分、年增量同比正负零基期、季末环比与固定锚点、四行同业与系统内排名份额、百分点差、汇率折算、经营穿透统计字段、新增/存续/流失三类客群合计与户均统计口径），并无损填充目标数据模板（.et/.ett 模板自动转存交付为 .xlsx）或新建规范统计报表。
---

# 个人存款数据统计与报表填报专家 (`ym-deposit-reportanalysis`)

> [!CAUTION]
> **执行铁律（先于一切工具调用）**
> 1. **只用 `./` 相对路径**：对话中的 `/Users/...`、`C:\...` 仅为用户本机路径，容器内文件就在 `./`。严禁 `cd`、严禁 `..` 或绝对路径、严禁发送空 `execute`、严禁对任何表格文件（`.xlsx`/`.xlsm`/`.xltx`/`.et`/`.ett`/`.xls`/`.csv`/`.tsv`）调用 `read_file`、严禁命令中出现 `/dev/null` 或 `<skill-root>`/`<workspace>` 等尖括号占位符。
> 2. **缺依赖即停（禁 `pip`）**：云端沙箱无外网；若自检或脚本报 `DEPENDENCY_ERROR` / 缺 `openpyxl`（退出 `3`），立即停止所有工具调用并向用户报告缺失组件，本轮即合规完成。严禁执行 `pip`、翻找 `/opt/python/...` 或用 `zipfile` 手拼 XML 绕过。
> 3. **禁 `write_file` 写临时脚本**：临时 Python 优先用 `run_py.py - <<'PY' ... PY` 免文件执行；必须落地时用 `mkdir -p ./tmp && cat <<'PY' > ./tmp/xxx.py`（禁命名为 `pandas.py`/`numpy.py`/`openpyxl.py`/`testing.py`/`test.py`），调用前先 `ls -la ./ ./tmp/` 查实路径再交给 `run_py.py`。
> 4. **禁原地覆盖原件**：所有上传模板与数据源均受保护，严禁原地保存（禁用 `wb.save("./原模板.xlsx")`、`edit_xlsx --in-place` 或同名 `--output`）。填表必须另存 `./` 中全新 `.xlsx` 文件名（如 `./<原模板名>_已填充.xlsx`），即使原模板为 `.et`/`.ett` 也统一输出 `.xlsx`。
> 5. **3 次熔断 & `.et` 模板自动转 `.xlsx` 填充**：同类报错最多重试 3 次，第 3 次仍失败立即停手汇报。上传 `.et`/`.ett`/`.xls` 作为待填模板时，只要能读出内容（非密码加密、非损坏无法解析），**必须直接基于原 `.et` 模板经 `edit_xlsx.py --input <模板.et> --output <新文件名.xlsx>` 或在 `run_py.py` 中 `openpyxl.load_workbook('<模板.et>')` 原位修改并另存为全新 `.xlsx`（严禁用 `openpyxl.Workbook()` 或 `df.to_excel()` 新建裸表覆盖，以免丢失原 `.et` 还原出的框线、居中、字体、底色与行高列宽）**，不得因格式为 `.et` 拒绝填报；仅在文件加密或彻底无法解析报错时停手提示用户解密/另存为 `.xlsx` 后重传。
> 6. **长会话自愈**：多轮对话后若本技能指令被压缩遗忘，重新 `read_file` 本 `SKILL.md` 恢复后再继续。

---

## 一、首步环境自检

本 Skill 默认目录通常为 `.skills/ym-deposit-reportanalysis`（若宿主实际放在其他目录，替换为读取本 `SKILL.md` 的真实父目录）。所有内置脚本固定位于同级 `scripts/` 下，调用时直接用真实路径并给文件路径、`--sheet` 加双引号：

```bash
PY_BIN=".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3"; [ -x "$PY_BIN" ] || PY_BIN=".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python"; [ -x "$PY_BIN" ] || PY_BIN="python3"
ls -la && "$PY_BIN" -I -B ".skills/ym-deposit-reportanalysis/scripts/environmental_testing.py" --check
```

- 退出 `0`：成功（选第一个 `writable=True` 的目录语义，脚本自动处理）。
- 退出 `2`：参数或 JSON 非法，按 stderr 修正重试（最多 3 次）。
- 退出 `3`：环境/依赖异常（或全部目录 `writable=False`），**立即停止并向用户报告**。

---

## 二、端到端作业流水线（探查 → 核算 → 填表/制表 → 交付）

### 第 1 步：明确要素与文件角色
- 明确 **本行名称、报告日期、币种单位、机构范围**（周/旬/月仅表示频率，不据此推定报告日或创建定时任务）。
- 区分上传文件中的 **待填充模板** 与 **业务数据源表**（台账、四行同业表、客群明细、定期到期表）。

### 第 2 步：先模板、后源文件双阶段探查（详规见 [references/deposit-xlsx-workflow.md](references/deposit-xlsx-workflow.md)）
1. **全 Sheet 盘点（含 `.et`/`.ett`/`.xls`）**：
   - 先用 `inspect_xlsx.py --file "./<文件名>" --mode summary` 盘点全部 `sheets`（页名、`sheet_state`、`max_row`/`max_col`、公式数、前 5 行 `preview_rows` 及 `et_capabilities`），跳过空页、隐藏页（`hidden`/`veryHidden`）、说明页与 `chartsheet`，**严禁只看第 1 页就动手**。
   - **`.et`/`.ett`/`.xls` 模板填报**：无论底层为 OOXML 还是二进制 CFB/文本表，只要读取成功（未报加密或解析失败），均可直接作为模板经 `edit_xlsx.py` 或 `run_py.py` 填充并统一输出交付为 `.xlsx`（OOXML 保留原样式公式；二进制 CFB 按原表结构、合并区域与数字格式自动重建为 `.xlsx` 后填充）。
2. **模板结构与尺度核验**：
   - 对各待填 Sheet 显式传 `--sheet "工作表名"` 调 `inspect_xlsx.py --mode slice --rows 1:25 --cols A:Z --unmerge-fill` 展平多级合并表头；
   - 调 `read_xlsx.py "./<模板文件名>" --sheet "工作表名" --range A1:Z30 --include-styles` 识别**模板自带公式格（含跨 Sheet 引用，严禁覆盖）**、**合并区左上角锚点**、**金额单位**与**百分比存储尺度**（`0.00%` 存小数 `0.215`，`0.00` 配 `(%)` 存 `21.5`，防 100 倍错位）。
3. **数据源定位与防超限**：
   - 逐页核对数据源各 Sheet 的标题、单位与口径，**严禁把“时点余额/年日均/年增量”串页混取**；
   - `--mode slice` 若接近 20K 字符上限则缩小范围（如 `--rows 1:15 --cols A:N`）；大表或大量分表直接交 `run_py.py` 流式读取（禁调 `read_xlsx.py` 拉全表防 15s 超时）。

### 第 3 步：Python 精确核算（严禁心算）
- **精准映射与防重**：按机构代码或经校验的“名称 + 日期 + 指标 + 币种 + 范围”匹配，不按固定行号拼接，不重复加总上级合计与下级明细。
- **统一经 `run_py.py` 执行自定义脚本**（内置 `os.uname()` 沙箱补丁、防模块遮蔽、以及 `.et`/`.ett`/`.xls` 对 `openpyxl.load_workbook()` / `pd.read_excel()` 的自动兼容与只读 XML 自愈）：
  ```sh
  ".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/run_py.py" - <<'PY'
  import pandas as pd, openpyxl, deposit_calc, xlsx_delivery
  print("ok")
  PY
  ```
  - 访问单元格一律用 1-based `ws.cell(row=r, column=c).value` 或 `ws.iter_rows(values_only=True)`（禁 `ws[row][col]` 下标）；标准列数为 `ws.max_column`；分组映射用 `dict.get()` / `defaultdict` 防 `KeyError`；
  - 严禁在自定义脚本里写 `from _bootstrap import bootstrap`；stdout 只打印汇总指标与异常项（建议 `<= 30` 行 / 4KB），禁打全表明细。
- **调用 `deposit_calc.py` 标准化核算**：
  - `compare_periods`（同比 / 季末环比 3·6·9·12 月比上季末 / 非季末环比 / 较上月固定锚点）；
  - `yoy_increment`（$B>0$ 算 $(A-B)/B$，$B<0$ 只算金额，$B=0$ 增长率无定义；Excel 公式须带 `=IF(B3>0,...)` 保护）；
  - `level_ratio_to_growth`、`rank_change`（基期减当期，正进负退）、`share_ratio`、`pp_diff`（先求比率再求百分点差）；
  - `red_branch_summary`、`branch_avg_increment`、`deposit_deviation`、`deposit_stability`（1 月不算稳定度、2 月环比不可得）、`cohort_three_way_summary`（户均 = 三类合计余额 / 三类合计客户数，分母含流失类）。

### 第 4 步：模板无损填充 / 新建规范报表
- **有模板（无损填充）**：按需查阅 [references/spreadsheet-specs.md](references/spreadsheet-specs.md)，优先用 `edit_xlsx.py`（通过 `--ops - <<'JSON'` 传 `{"sheets": {"工作表名": {"update_cells": ..., "write_tables": ..., "append_rows": ...}}}`，禁超长 CLI 串或裸数组；默认开启 `--autofit-modified` 只扩不缩，默认开启公式格覆盖保护与合并格防覆盖，自动设置 `fullCalcOnLoad=True`）。
  - 需大量动态坐标回填时，改用 `run_py.py - <<'PY'` + `openpyxl` + `deposit_calc` + `xlsx_delivery.save_workbook_delivery(wb, "<原模板名>_已填充.xlsx", protected_inputs=[...], source_path="./模板.xlsx")`。
- **无模板（新建统计表）**：用 `render_xlsx.py`（`corporate_blue` 样式 + 存款 `number_format` + 涨跌条件格式 + 合计高亮）或 `xlsx_delivery.create_workbook_delivery()`。
- **取数依据**：只填本次要求的统计范围，保留来源文件/工作表/单元格和计算式说明，披露缺数或口径冲突，不改动模板展示区。

### 第 5 步：轻量核验、归档与交付收尾
- **默认毫秒级静态核验**：内置写表/交付入口均默认跳过 LibreOffice 冷启动，执行 ZIP/OOXML 完整性 + 纯 Python 静态公式审计（错误字面量、除零、禁用函数、`_xlfn.` 前缀、跨 Sheet 引用存在性、括号配对）+ SHA-256 归档核验；仅明确需要预写缓存值时才加 `--recalc`。
- **单次验收即停（禁重复核验与全表回显）**：
  - 拿到 `verification_done=true` 与 `total_errors == 0` 后，严禁再重复调用 `recalc_audit.py` 或打印全表明细；未走内置入口时仅调用 1 次 `recalc_audit.py --file "./目标.xlsx" --deliver`。
  - 交付前执行 `ls -la ./` 核实**原上传文件未被改动且 `./` 下已新增独立成品文件**，回复只返回相对文件名（如 `./模板_已填充.xlsx`），严禁泄露归档路径、任务 ID 或内部日志。
  - **归档提示规则**：仅 `archive_status=success` 且 `archive_verified=true` 时展示 `🎉 文件归档成功，请到云空间查看。 ☁️✨`，否则按 `archive_user_notice` 展示；退出 `3` 读回执不重生成。
- **最终回复必附提示语（不可省略或修改，直接附在回复末尾，不加代码块围栏）**：

```markdown
【数据统计】已完成。
当前结果表已包含各机构存款余额、年增量、年日均等统计指标，可继续用于对比分析。
如需核验，也可以继续告诉我具体指标或机构，例如 “核对 XX 支行的年日均口径”。

下一步可选：

- 发送 “帮我分析 XX 行的存款经营情况，生成对比分析报告”
- 发送 “XX 行存款有哪些亮点和不足？”
```

---

## 三、核心业务与工程红线

1. **真实性与缺失**：严禁编造数值或汇率；**缺失值严禁填 `0`**（表格留空并在说明中披露）。云端沙箱无外网时，若汇率未在上传文件中提供，直接向用户追问汇率，不要反复尝试联网。
2. **精度与公式**：**严禁对原始数据 `round()` 截断**，显示小数位由 `number_format` 控制；公式兼容 Excel 2007 并加零/负保护；禁用 `XLOOKUP`/`XMATCH`/`SORT`/`FILTER`/`UNIQUE`/`SEQUENCE`；`TEXTJOIN`/`CONCAT`/`IFS`/`SWITCH`/`MAXIFS`/`MINIFS` 须带 `_xlfn.` 前缀。
3. **口径互斥与只读保护**：严格区分时点余额 / 年增量 / 年日均 / 旬月新增，不重算已折人民币数据；区分**资金承接率（AUM）**与**存款续存率（存款）**；客群三类互斥拆分且户均以三类合计为分母；`data_only=True` 打开的工作簿严禁保存。

---

## 四、按需阅读地图（Progressive Disclosure）

| 作业阶段 / 主题 | 参考文档 | 覆盖内容 |
| --- | --- | --- |
| 读表、核算与模板填报衔接 | [references/deposit-xlsx-workflow.md](references/deposit-xlsx-workflow.md) | 双阶段探查、公式格保护、指标-脚本-Excel 公式对照、取数溯源 |
| 数据统计口径与汇率核验 | [references/data-statistics.md](references/data-statistics.md) | 模板映射、基础公式、同环比基期、汇率核验与统计清单 |
| 经营统计指标口径 | [references/operating-metrics.md](references/operating-metrics.md) | 县域/城市/省会、红字网点、网均、定期到期、偏离度、稳定度口径 |
| 客群统计与三类合计口径 | [references/customer-cohort-attribution.md](references/customer-cohort-attribution.md) | 客群范围、新增/存续/流失三类互斥拆分、户均口径与数学勾稽 |
| 脚本接口与计算引擎规格 | [references/spreadsheet-specs.md](references/spreadsheet-specs.md) | `inspect_xlsx`/`render_xlsx`/`edit_xlsx`/`recalc_audit`/`run_py`/`deposit_calc` |
| 存款报表视觉、格式与避坑 | [references/excel-conventions.md](references/excel-conventions.md) | `corporate_blue` 配色、存款数字格式、公式重算与 `openpyxl` 陷阱 |
| 交付契约与统一归档 | [references/delivery.md](references/delivery.md) | 归档契约、公开 API、失败重试与云空间展示话术 |
| 确定性流程、清理与排错 | [references/execution-and-cleanup.md](references/execution-and-cleanup.md) | 路径边界、`cleanup_task.py` 三阶段清理、JSON 传参与退出码排查 |
