---
name: ym-deposit-reportanalysis
version: 0.3.0
description: >-
  个人存款数据统计与表格模板填报专家技能。适用于读取个人存款相关的 .xlsx/.xlsm/.xltx/.xls/.csv/.tsv 数据文档，依据个人存款数据统计业务规则完成模板与源文件映射、口径核验与指标计算（时点/年增量/年日均区分、年增量同比正负零基期、季末环比与固定锚点、四行同业与系统内排名份额、百分点差、汇率折算、经营穿透统计字段、新增/存续/流失三类客群合计与户均统计口径），并无损填充目标数据模板或新建规范统计报表。
---

# 个人存款数据统计与报表填报专家 (`ym-deposit-reportanalysis`)

> [!CAUTION]
> **首动六条死规则（先于一切工具调用）**
> 1. **禁 `read_file` 读表 & 禁 `/Users/...`/`C:\...` & 禁 `cd` & 禁空参 `execute`**：对话里出现的 `/Users/.../Desktop/示例1.xlsx` 或 `C:\...\示例1.xlsx` 只是上传者本机路径，容器内**不存在**，文件就在 `./`。**严禁对 `.xlsx`/`.xlsm`/`.xltx`/`.xls`/`.csv`/`.tsv` 调用 `read_file`；严禁 `cd`；严禁发送空的 `execute` 参数。**
> 2. **禁 `/dev/null` 与禁 `<...>` 尖括号字面量**：沙箱禁止访问 `/dev/null`，**任何 shell 命令严禁出现 `2>/dev/null`、`>/dev/null`**；本 `SKILL.md` 常见目录为 `.skills/ym-deposit-reportanalysis`（若宿主实际放在其他目录，换为读取 `SKILL.md` 的真实父目录），**严禁把 `<skill-root>` 或任何 `<...>` 字面写进命令**！
> 3. **缺 `openpyxl` / `DEPENDENCY_ERROR` 立即汇报即为合规完成，严禁 `pip`**：沙箱无 PyPI 网络；一旦自检或脚本报 `DEPENDENCY_ERROR` / 缺 `openpyxl`（退出 `3`），**直接停止一切后续工具调用并向用户报告缺少 `openpyxl`，本轮即算合规完成**。**严禁执行 `pip`/`pip3`/`python -m pip` 或用 `zipfile` 手拼 XML 绕过**。
> 4. **禁 `write_file` 写临时脚本；自建脚本先查后调**：**严禁使用 `write_file` 创建 `.py`/`.json` 临时脚本**。临时 Python 一律在 `execute` 用 `run_py.py - <<'PY' ... PY` 免文件执行；仅需落地时在 `execute` 内 `mkdir -p ./tmp && cat <<'PY' > ./tmp/xxx.py` 创建，且**调用前先 `ls -la ./ ./tmp/` 查实路径再交给 `run_py.py`**。
> 5. **`edit_xlsx --ops` 规范 & 3 次上限熔断**：`edit_xlsx.py` 的 `--ops` 只用 `--ops - <<'JSON'` 传 `{"sheets": {"工作表名": ...}}`（禁超长 CLI 串与 `[{"row":...}]` 裸数组；大批量按坐标填格直接用 `run_py.py - <<'PY'`）。任何同类报错或空结果探测**最多重试 3 次**（严禁翻找 `/opt/python/...`），第 3 次仍失败立即停手报告用户。
> 6. **禁原地覆盖模板，填表必须另存新文件**：用户上传的模板与数据源均属**受保护原件**，**严禁在原模板上直接保存覆盖**（禁用 `wb.save("./原模板.xlsx")`、禁用 `edit_xlsx --in-place`、禁止 `--output` 与 `./` 现存文件同名）。填表必须**另存为 `./` 中全新文件名**（如 `./<原模板名>_已填充.xlsx` 或 `./2026年6月个人存款统计表.xlsx`），完成后 `./` 须保留全部原上传文件并新增成品文件（如上传 3 个文件，完成后 `./` 应为 4 个文件）。

本 Skill 将**个人存款数据统计业务规则**与 **Excel 数据读取、口径核算、模板无损填充及质检归档**深度融合为一条端到端作业流水线：收到上传的存款数据文档与模板后，先按统计口径探查、映射与核算数据，再精确填表或制表并完成验收交付。

---

## 执行环境约束与首步自检
### 执行环境铁律
路径说明：本 Skill 默认目录通常为 `.skills/ym-deposit-reportanalysis`（若宿主实际读取 `SKILL.md` 位于其他目录，直接替换为该真实父目录；下文命令示例均按 `.skills/ym-deposit-reportanalysis` 给出，**严禁将 `<skill-root>` 占位符写进实际命令**）。

1. `./` 为宿主确认的**任务工作目录**，不切换目录，用户指令所需的文件均在 `./` 下，优先去 `./` 下查找，未查找到任何文件再二次询问用户；数据/输出只用目录内相对路径，拒绝 `..`、绝对数据路径、链接越界和覆盖原件；不自动读取归档历史，不向 Skill 目录写入。新建只用无冲突纯文件名。

2. **只使用相对路径**：`./` 为宿主确认的**任务工作目录**，执行环境自检与所有脚本时，不得 cd 切换路径；一切以 `./` 为基准的相对路径直接调用。数据/输出只用目录内相对路径，拒绝 `..`、绝对数据路径、链接越界和覆盖原件。

3. **禁止使用掩码占位符与 `/dev/null`**：`pwd`、`echo $WORKSPACE_DIR`、脚本打印的绝对路径可能显示为 `<workspace>`、`<sandbox-temp>`、`<skill-root>` 等占位符——它们不是真实路径，禁止拼进任何命令，也禁止出现在给用户的回复中；同时**严禁在任何 shell 命令中使用 `2>/dev/null`、`>/dev/null` 或读写 `/dev/null`**。

4. **禁止绝对路径与 `write_file` 写脚本**：`/Users/...`、`C:\...`、`/tmp`、`/workspace`、`/agent-workspace/...` 均不存在于沙箱 `./` 或与 `execute` 不互通（若需取名只取末尾文件名去 `./` 找）；**禁止用 `write_file` 写任何 `.py` / `.json` 临时脚本或配置**，所有临时脚本一律在 `execute` 里用 `run_py.py - <<'PY'` 或 `cat <<'PY' > ./tmp/xxx.py` 生成。

5. **文件必须亲眼验证与参数加双引号**：文件名或工作表名常含空格和括号（如 `"./图表 1 (4).xlsx"`），所有 shell 命令中的文件路径、`--sheet` 名称及参数一律加双引号包裹；**绝对严禁对 `.xlsx`/`.xlsm`/`.xltx`/`.xls`/`.csv`/`.tsv` 表格文件调用 `read_file`**（只用 `inspect_xlsx.py` / `read_xlsx.py` 读取）。自建脚本调用前先 `ls -la ./ ./tmp/` 查实路径；交付前执行 `ls -la *.xlsx *.xlsm *.csv` 核实**原上传文件未被改动，且 `./` 下已真实新增独立的成品文件**（如上传 2 个源文件 + 1 个模板共 3 个文件，完成后应能看到原 3 个文件 + 1 个新成品共 4 个文件），才能 reply；reply 只返回新成品的相对文件名（如 `./模板_已填充.xlsx`），绝不返回绝对路径或把被覆盖的模板当成成品。

6. **长会话自愈**：多轮对话后若历史被压缩导致本技能指令缺失或记忆模糊，立即重新 `read_file` 本 `SKILL.md` 恢复指令后再继续。

### 首步自检
#### 1. 定位脚本、Python解释器与两类脚本路径铁律
* **Python解释器（一步查实、严禁 `pip`）**：容器内部分镜像仅含 `.skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3` 或直接使用容器 `python3`（内置脚本均已内置 `_bootstrap.ensure_venv()` 自动切换；若 `.venv` 缺少 `openpyxl` 而容器 `python3` 已预装，脚本会自动留在可用的 `python3`）。**禁止翻找 `/opt/python/...` 或执行 `pip`/`pip3`**（无 PyPI 网络）。下文命令中的 `.skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3` 若不存在，直接换为 `python3`（保留 `-I -B`）。
* **① Skill 内置脚本（路径固定已知，严禁猜错或用 `...` 缩写）**：所有内置工具脚本均固定位于本 Skill 同级 `scripts/` 目录下，包括：
  `environmental_testing.py`、`inspect_xlsx.py`、`read_xlsx.py`、`deposit_calc.py`、`edit_xlsx.py`、`render_xlsx.py`、`autofit_xlsx.py`、`recalc_audit.py`、`run_xlsx_task.py`、`cleanup_task.py`、`run_py.py`。
  调用任意内置脚本时，**必须直接用真实路径执行**（例如 `".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/<内置脚本>.py" ...`，无 `.venv` 用 `python3 -I -B`），**不要漏写 `/scripts/`、不要写成 `.skills/.../` 省略号，也不要再包一层 `run_py.py`**（即便误传给 `run_py.py`，`run_py.py` 也会自动识别并导向同级内置脚本）。
* **② 模型自建临时脚本（先查实际路径再调用，严防同名遮蔽）**：
  - 短探查与多行统计脚本**优先使用单引号 heredoc `run_py.py - <<'PY' ... PY` 免文件执行**；
  - 若写入 `.py` 文件，统一放 `./tmp/`（如 `./tmp/extract_cohort_data.py`），**严禁命名为 `pandas.py`、`numpy.py`、`openpyxl.py`、`testing.py`、`test.py` 等与三方/标准库同名的文件**（防模块遮蔽触发 `cannot import name 'testing' from partially initialized module 'pandas'` 循环导入）；
  - **先查后调**：调用前先执行 `ls -la ./ ./tmp/` 核实模型脚本实际落盘路径，再用核实后的真实路径交给 `run_py.py` 运行（严禁未核查就盲猜 `/tmp/xxx.py`）；`run_py.py` 亦会在运行前自动锁定 `site-packages` 顺序并探测真实脚本路径。

#### 2. 环境自检（第一步必须执行，禁止 `/dev/null`）

```bash
PY_BIN=".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3"; [ -x "$PY_BIN" ] || PY_BIN=".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python"; [ -x "$PY_BIN" ] || PY_BIN="python3"
ls -la && "$PY_BIN" -I -B ".skills/ym-deposit-reportanalysis/scripts/environmental_testing.py" --check
```

* 退出码约定：

  - `0` 成功；

  - `2` 内容 / 配置 JSON 非法 — 按 stderr 提示修正后重试（最多 3 次）；

  - `3` 环境错误（如 `DEPENDENCY_ERROR` 缺少 `openpyxl` 或无可写目录）— **本轮合规完成态：立即停止一切后续工具调用，严禁尝试 `pip` 或绕过，直接如实向用户报告缺失组件后结束回复**。

- 输出 `check-ok` 与各候选输出目录的可写性。选第一个 `writable=True` 的目录语义作为落盘位置（脚本自动处理，无需手动拼接）。

- 若所有候选目录均 `writable=False`，**停止重试**，直接向用户报告环境异常。

---

## 一、端到端作业流水线（读表 → 核算 → 填表 / 制表 → 交付）

### 第 1 步：识别任务分工与统计要素
- **明确四项基本要素**：本行名称、报告日期、币种单位、机构范围（通常本级加下一级或下两级）。周、旬、月仅表示频率，不据此推定报告日或创建定时任务。
- **区分文件角色**：明确上传文件中哪些是**待填充数据模板**，哪些是**业务数据源表**（台账、四行同业表、客群明细、定期到期表）。

### 第 2 步：先模板、后源文件双阶段探查（多 Sheet 先遍历后定界，详规见 [references/deposit-xlsx-workflow.md](references/deposit-xlsx-workflow.md)）
1. **先遍历全部 Sheet 再深度探查模板**：对模板与源表均先用 `".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/inspect_xlsx.py" --file "./<文件名>" --mode summary`（无 `.venv` 用 `python3 -I -B`；已优化为流式只读秒开，禁拉全表防 15s 超时）盘点全部 `sheets`（页名、`max_row`/`max_col`、公式数及前 5 行 `preview_rows`），跳过空页、说明页与 `chartsheet`，**严禁只看默认第 1 页就动手**。随后对各待填 Sheet 显式传 `--sheet "工作表名"` 调用 `--mode slice --rows 1:25 --cols A:Z --unmerge-fill` 展平多级合并表头，并用 `".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/read_xlsx.py" "./<模板文件名>" --sheet "工作表名" --range A1:Z30 --include-styles` 识别**模板自带公式格（含跨 Sheet 引用，严禁覆盖）**、**合并区左上角锚点**、**金额单位**与**百分比存储尺度**（`0.00%` 存小数 `0.215`，`0.00` 配 `(%)` 存 `21.5`，防止 100 倍错位）。
2. **多 Sheet 数据源定位与防超限（默认 20K 上限）**：逐页核实数据源各个相关 Sheet 自身的标题、单位与指标口径，**严禁仅凭机构名称把“时点余额/年日均/年增量”不同 Sheet 串页混取**；目标页较少时按 `--sheet "工作表名"` 分页切片探查（若 `--mode slice` 仍超 `20000` 字符，立即缩小为 `--rows 1:15 --cols A:N`），大表或大量同类分表**直接交 `run_py.py` 遍历 `wb.sheetnames` 在内存流式读取处理**（严禁用 `read_xlsx.py` 拉大表防超过 15 秒超时或 20K 溢出）。含公式源表小范围用 `.skills/ym-deposit-reportanalysis/scripts/read_xlsx.py --sheet "..." --range ...` 核验公式与缓存值。

### 第 3 步：按存款统计业务规则做 Python 精确核算（严禁心算）
- **精准映射与防重**：按**机构代码**或经校验的**名称 + 日期 + 指标 + 币种 + 范围**匹配，绝不按固定行号拼接，绝不把上级合计与下级明细重复相加。
- **自定义脚本统一经 `run_py.py` 执行（先查路径、严禁命名冲突与越界下标）**：**严禁跳过 `.skills/ym-deposit-reportanalysis/scripts/run_py.py` 直接裸调 `python3 -c "import pandas/openpyxl..."`**（防沙箱 `os.uname()` 权限报错或模块遮蔽循环导入），也严禁在 `./` 或 `./tmp/` 的脚本中裸写 `from _bootstrap import bootstrap`。含引号、`f"{d['row']}"` 或多行逻辑的临时探查，**优先用单引号 heredoc `run_py.py - <<'PY' ... PY` 免文件执行**；若写了 `.py` 脚本文件（严禁命名为 `pandas.py`/`numpy.py`/`openpyxl.py`/`testing.py`/`test.py`），**调用前必须先用 `ls -la ./ ./tmp/` 查实其所在路径**，再把核实后的路径传给 `run_py.py`。访问单元格**一律使用 1-based 的 `ws.cell(row=r, column=c).value` 或 `ws.iter_rows(values_only=True)`，严禁写 `ws[row][col]` 下标**（防空行/只读工作表报 `IndexError: tuple index out of range`）。脚本内可直接 `import openpyxl, pandas, deposit_calc, xlsx_delivery` 或 `from inspect_xlsx import inspect_file` / `from read_xlsx import read_file`（均兼容 `inspect_xlsx`/`read_xlsx` 别名；标准列数属性为 `ws.max_column`）。遇含中文弯引号 `“”`/括号的文件名先 `ls` 核对原名或用 `Path(".").glob(...)` 获取：
  ```sh
  ".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/run_py.py" - <<'PY'
  import pandas as pd, openpyxl
  print("ok")
  PY
  ls -la ./ ./tmp/ && ".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/run_py.py" "./tmp/extract_cohort_data.py"
  ```
- **程序化口径核算 (`deposit_calc.py`)**：通过 CLI 或在自定义脚本中导入 `deposit_calc` 执行标准化计算与勾稽校验：
  - **时期锚点**：`compare_periods` 区分同比、季末环比（3/6/9/12 月比上季末）与非季末环比，以及“较上月/上月末”固定锚点（红字网点较上月、存款稳定度分母）。
  - **年增量同比与水平比例**：`yoy_increment` 严格执行 $B>0$ 算增长率 $(A-B)/B$、$B<0$ 只算金额、$B=0$ 增长率无定义；`level_ratio_to_growth` 仅在 $B>0$ 时将 $A/B$ 转换为增长率；写入 Excel 的公式必须加 `=IF(B3>0,...)` 保护以防 `#DIV/0!`。
  - **排名与比率变化**：`rank_change`（$\text{基期} - \text{当期}$，正进负退）；`share_ratio` 与 `pp_diff` 先各自求比率再求百分点差（避免重复乘 100）。
  - **经营指标与客群统计**：按需调用 `red_branch_summary`、`branch_avg_increment`、`deposit_deviation`、`deposit_stability`（1 月不算稳定度、2 月环比不可得）以及 `cohort_three_way_summary`（客群户均 = 三类合计余额 / 三类合计客户数，分母含流失类）。
  - **聚合防 `KeyError` 与上下文瘦身铁律（防 `summary_output_truncated`）**：Python 分组/字典映射取值一律使用 `dict.get(key)` 或 `defaultdict`（严禁裸写 `d[(机构, 0)]` 下标导致部分机构缺键报 `KeyError`）；自定义脚本**只打印关键汇总指标与异常项（建议 <= 30 行 / 4KB，`run_py.py` 亦会自动截断超过 20K 的失控输出）**，严禁打印全表逐行明细、完整 DataFrame 或完整交付回执字典，避免对话过长触发上下文压缩截断失败。

### 第 4 步：模板填充 / 新建统计报表（详规见 [references/data-statistics.md](references/data-statistics.md) 与 [references/deposit-xlsx-workflow.md](references/deposit-xlsx-workflow.md)）
- **模板无损填充（必须另存全新文件名，严禁原地覆盖模板）**：先按需读 [references/spreadsheet-specs.md](references/spreadsheet-specs.md) 确认接口，再优先使用 `".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/edit_xlsx.py" --input "./模板.xlsx" --ops - --output "<原模板名>_已填充.xlsx" <<'JSON' ... JSON`（无 `.venv` 用 `python3 -I -B`；`--output` 必须是 `./` 下尚不存在的全新裸文件名，`--in-place` 已禁用；已默认开启 `--autofit-modified` 只扩不缩，自动撑开填写列与公式列的窄列宽防 `#####`；`--ops` 须为 `{"sheets": {"工作表名": {"update_cells": {"B6": 123.4}, "write_tables": [...], "append_rows": [...]}}}`，**禁把超长 JSON 直接拼在 `--ops` 命令行后，更禁传 `[{"row":...}]` 裸数组**），只填输入格或带保护公式，100% 保留模板原有样式、公式、合并与图表；若需按行列坐标动态回填多表或大量分散单元格，直接改用 `run_py.py - <<'PY'`（或 `.skills/ym-deposit-reportanalysis/scripts/cleanup_task.py plan` 登记下经 `ls -la ./ ./tmp/` 核实路径后执行）+ `openpyxl` + `deposit_calc` + `xlsx_delivery.save_workbook_delivery(wb, "<原模板名>_已填充.xlsx", protected_inputs=[...], source_path="./模板.xlsx")`（`save_workbook_delivery` 与 `save_dataframe_delivery` 亦默认执行“只扩不缩”列宽自适应；**`run_py.py` 与 `xlsx_delivery` 已禁止原地 `wb.save` 或同名覆盖已存在模板/源文件**）。只填本次要求的统计范围，不擅自将单机构模板扩为全系统大表。
- **无模板新建统计表**：使用 `".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/render_xlsx.py"`（`corporate_blue` 视觉 + 存款 `number_format` + 涨跌红绿条件格式 + 合计高亮）或 `xlsx_delivery.create_workbook_delivery()`。
- **保留取数依据与统计说明**：保留来源文件、工作表、单元格和计算式的取数依据，简述本次统计范围及影响使用的缺数或口径冲突；不擅自改变模板业务展示区。

### 第 5 步：轻量核验、归档与交付收尾（严禁循环确认）
- **默认轻量极速核验（无需 LibreOffice 慢重算）**：`edit_xlsx.py`、`render_xlsx.py`、`run_xlsx_task.py`、`recalc_audit.py` 与 `xlsx_delivery.save_workbook_delivery()` **默认已切换为数十毫秒级轻量核验**（文件非空 + ZIP/OOXML 完整 + 纯 Python 静态公式/错误扫码 + 归档 SHA-256 核验，跳过 LibreOffice 冷启动重算；仅当明确需要预写入公式缓存时才加 `--recalc` / `recalc=True`）。
- **单次验收与停机铁律（禁末步全表回显、防压缩失败）**：走 `edit_xlsx.py`、`render_xlsx.py`、`run_xlsx_task.py` 或 `xlsx_delivery.save_workbook_delivery()` 交付拿到 `verification_done=true` / `total_errors == 0` 后（自定义脚本只需 `print` `output`/`verification_done`/`archive_status`/`archive_user_notice` 四字段），**严禁再重复调用 `.skills/ym-deposit-reportanalysis/scripts/recalc_audit.py`，也严禁编写验证脚本把填完的几十/上百行单元格全部逐行逐格 `print` 到 stdout**；若未走上述内置入口，仅调用 **1 次** `".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/recalc_audit.py" --file "./目标.xlsx" --deliver`（无 `.venv` 用 `python3 -I -B`）。一旦确认主文件非空、`total_errors == 0` 且口径无误，**必须立即停止调用工具并输出精炼最终答复（核心指标摘要、口径/缺口说明、归档提示、`./文件名.xlsx`，以及下文规定的文末必附提示语；禁贴全表大明细或完整 JSON 回执）——严禁反复输出“让我做最终确认”或重复执行相同验证命令**。**任何错误累计重试最多 3 次，第 3 次仍失败立即停手报告用户**。**退出 0 不代表归档成功**，仅 `archive_status=success` 且非空 `files` 全 `copied`/`already_archived`（`archive_verified=true`）才提示 `🎉 文件归档成功，请到云空间查看。 ☁️✨`，其他按 `archive_user_notice` 展示；严禁泄露归档路径、任务 ID、内部日志，`archive_output` 禁作下载地址；退出 3 读回执不重生成。
- **最终回复必附提示语（强约束，不可省略）**：只要调用了本 Skill，给用户输出的**最终回复内容末尾**必须原文加上以下提示语（直接作为正文附在最后，不要外加代码块围栏，不要删改字句或列表格式）：

```markdown
【数据统计】已完成。
当前结果表已包含各机构存款余额、年增量、年日均等统计指标，可继续用于对比分析。
如需核验，也可以继续告诉我具体指标或机构，例如 “核对 XX 支行的年日均口径”。

下一步可选：

- 发送 “帮我分析 XX 行的存款经营情况，生成对比分析报告”
- 发送 “XX 行存款有哪些亮点和不足？”
```

---

## 二、核心红线速查（统计口径 × 表格工程）

1. **真实性与缺失红线**：严禁编造数值或汇率；**缺失值严禁填 `0`**（表格留空并在说明中披露）；口径冲突仅针对受影响项追问，不擅自选取一数凑数。
2. **数值精度与格式红线**：**严禁对原始数据做 `round()` 截断**，显示小数位一律通过 Excel `number_format` 控制；计算字段写 Excel 2007 兼容公式并加零/负保护；禁用 `XLOOKUP`/`XMATCH`/`SORT`/`FILTER`/`UNIQUE`/`SEQUENCE`，`_xlfn.` 六函数须带前缀。
3. **口径不可互换红线**：严格区分时点余额/年增量/年日均/旬月新增，不重算已折人民币数据；严格区分**资金承接率（AUM）**与**存款续存率（存款）**；客群按新增/存续/流失互斥拆分且**户均以三类合计为分母**（各客群不可交叉直接加总）；`data_only=True` 打开的工作簿严禁保存。

---

## 三、按需阅读地图（Progressive Disclosure）

按当前作业阶段按需读取（同任务同版本复用，不预读未涉及文档）：

| 作业阶段 / 主题 | 参考文档 | 覆盖内容 |
| --- | --- | --- |
| 读表、核算与模板填报衔接 | [references/deposit-xlsx-workflow.md](references/deposit-xlsx-workflow.md) | 双阶段探查、公式格保护、指标-脚本-Excel 公式对照、取数溯源 |
| 数据统计口径与汇率核验 | [references/data-statistics.md](references/data-statistics.md) | 模板映射、基础公式、同环比基期、权威汇率检索与统计核验清单 |
| 经营统计指标口径 | [references/operating-metrics.md](references/operating-metrics.md) | 县域/城市/省会、红字网点、网均、定期到期、偏离度、稳定度口径 |
| 客群统计与三类合计口径 | [references/customer-cohort-attribution.md](references/customer-cohort-attribution.md) | 客群范围、新增/存续/流失三类互斥拆分、户均口径与数学勾稽 |
| 脚本接口与计算引擎规格 | [references/spreadsheet-specs.md](references/spreadsheet-specs.md) | `inspect_xlsx`/`render_xlsx`/`edit_xlsx`/`recalc_audit`/`run_py`/`deposit_calc` |
| 存款报表视觉、格式与避坑 | [references/excel-conventions.md](references/excel-conventions.md) | `corporate_blue` 配色、存款数字格式、公式重算与 `openpyxl` 陷阱 |
| 交付契约与统一归档 | [references/delivery.md](references/delivery.md) | 归档契约、公开 API、失败重试与云空间展示话术 |
| 确定性流程、清理与排错 | [references/execution-and-cleanup.md](references/execution-and-cleanup.md) | 路径边界、`cleanup_task.py` 三阶段清理、JSON 传参与退出码排查 |
