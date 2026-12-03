---
name: ym-deposit-reportanalysis
version: 0.3.0
description: >-
  个人存款数据统计与表格模板填报专家技能。适用于读取个人存款相关的 .xlsx/.xlsm/.xltx/.xls/.csv/.tsv 数据文档，依据个人存款数据统计业务规则完成模板与源文件映射、口径核验与指标计算（时点/年增量/年日均区分、年增量同比正负零基期、季末环比与固定锚点、四行同业与系统内排名份额、百分点差、汇率折算、经营穿透统计字段、新增/存续/流失三类客群合计与户均统计口径），并无损填充目标数据模板或新建规范统计报表。
---

# 个人存款数据统计与报表填报专家 (`ym-deposit-reportanalysis`)

本 Skill 将**个人存款数据统计业务规则**与 **Excel 数据读取、口径核算、模板无损填充及质检归档**深度融合为一条端到端作业流水线：收到上传的存款数据文档与模板后，先按统计口径探查、映射与核算数据，再精确填表或制表并完成验收交付。

---

## 执行环境约束与首步自检
### 执行环境铁律
路径占位符说明：主入口 `SKILL.md` 的真实 `file_path` 若为相对路径，按宿主确认的读取基准解析；去掉文件名即 `<skill-root>`。使用前将占位符替换为真实目录，完整路径须引用；无法定位则停止。

1. `./` 为宿主确认的**任务工作目录**，不切换目录，用户指令所需的文件均在 `./` 下，优先去 `./` 下查找，未查找到任何文件再二次询问用户；数据/输出只用目录内相对路径，拒绝 `..`、绝对数据路径、链接越界和覆盖原件；不自动读取归档历史，不向 Skill 目录写入。新建只用无冲突纯文件名。

2. **只使用相对路径**：`./` 为宿主确认的**任务工作目录**，执行环境自检与所有脚本时，不得 cd 切换路径；一切以 `./` 为基准的相对路径直接调用。数据/输出只用目录内相对路径，拒绝 `..`、绝对数据路径、链接越界和覆盖原件。

3. **禁止使用掩码占位符**：`pwd`、`echo $WORKSPACE_DIR`、脚本打印的绝对路径可能显示为 `<workspace>`、`<sandbox-temp>`、`<skill-root>` 等占位符——它们不是真实路径，禁止拼进任何命令，也禁止出现在给用户的回复中。

4. **禁止绝对路径**：`/tmp`、`/workspace`、`/agent-workspace/...` 等均为只读挂载或与 `execute` 不互通；`write_file` 写到绝对路径的文件 `execute` 看不到。

5. **文件必须亲眼验证与参数加双引号**：文件名或工作表名常含空格和括号（如 `"./图表 1 (4).xlsx"`），所有 shell 命令中的文件路径、`--sheet` 名称及参数一律加双引号包裹；**严禁对 `.xlsx`/`.xlsm`/`.xltx`/`.xls`/`.csv`/`.tsv` 表格文件调用 `read_file`**。生成后执行 `ls -la *.xlsx *.xlsm *.csv` 确认文件真实存在，才能 reply；reply 只返回相对文件名（如 `./示例报表.xlsx`），绝不返回绝对路径。

6. **长会话自愈**：多轮对话后若历史被压缩导致本技能指令缺失或记忆模糊，立即重新 `read_file` 本 `SKILL.md` 恢复指令后再继续。

### 首步自检
#### 1. 定位脚本与Python解释器
* Python解释器：`<skill-root>/scripts/.venv/bin/python`（依赖已预装，**严禁 python3 / 系统 Python / pip**，容器内 pip 无网络）。
* 脚本：`<skill-root>/scripts/environmental_testing.py`。

#### 2. 环境自检（第一步必须执行）

```bash
<skill-root>/scripts/.venv/bin/python <skill-root>/scripts/environmental_testing.py --check
```

* 退出码约定：

  - `0` 成功；

  - `2` 内容 / 配置 JSON 非法 — 按 stderr 提示修正后重试一次；

  - `3` 环境错误（依赖缺失 / 无可写目录）— 停止重试，如实告知用户。

- 输出 `check-ok` 与各候选输出目录的可写性。选第一个 `writable=True` 的目录语义作为落盘位置（脚本自动处理，无需手动拼接）。

- 若所有候选目录均 `writable=False`，**停止重试**，直接向用户报告环境异常。

---

## 一、端到端作业流水线（读表 → 核算 → 填表 / 制表 → 交付）

### 第 1 步：识别任务分工与统计要素
- **明确四项基本要素**：本行名称、报告日期、币种单位、机构范围（通常本级加下一级或下两级）。周、旬、月仅表示频率，不据此推定报告日或创建定时任务。
- **区分文件角色**：明确上传文件中哪些是**待填充数据模板**，哪些是**业务数据源表**（台账、四行同业表、客群明细、定期到期表）。

### 第 2 步：先模板、后源文件双阶段探查（详规见 [references/deposit-xlsx-workflow.md](references/deposit-xlsx-workflow.md)）
1. **探查模板**：先用 `inspect_xlsx.py --file "./<模板文件名>" --mode summary` 查看工作表结构，再用 `--mode slice --rows 1:30 --cols A:Z --unmerge-fill`（或 `--range A1:Z30 --unmerge-fill`）展平多级合并表头；接着用 `read_xlsx.py "./<模板文件名>" --range A1:Z30 --include-styles` 识别**模板自带公式格（严禁覆盖）**、**合并区左上角锚点**、**金额单位**与**百分比存储尺度**（`0.00%` 存小数 `0.215`，`0.00` 配 `(%)` 存 `21.5`，防止 100 倍错位）。
2. **探查数据源（避免超过 32K 输出上限）**：用 `inspect_xlsx.py --file "./<数据文件名>" --mode slice --rows 1:30 --unmerge-fill` 分块读取表头与样本；若 `read_xlsx.py` 输出超过 `--max-output-chars=32000`，须缩小 `--range` / `--max-rows`，或直接用自定义脚本通过 `run_py.py` 读取处理全表（不要硬拉全表 stdout）。含公式源表用 `read_xlsx.py` 核验公式与缓存值。

### 第 3 步：按存款统计业务规则做 Python 精确核算（严禁心算）
- **精准映射与防重**：按**机构代码**或经校验的**名称 + 日期 + 指标 + 币种 + 范围**匹配，绝不按固定行号拼接，绝不把上级合计与下级明细重复相加。
- **自定义脚本统一经 `run_py.py` 执行**：严禁在当前目录 `./` 或 `./tmp/` 编写的脚本中裸写 `from _bootstrap import bootstrap`（任务目录没有 `_bootstrap.py`），也严禁不经过 `run_py.py` 直接裸调 `python -c "import openpyxl/pandas..."`（沙箱禁止 `os.uname()` 会报权限错误）。临时探查优先用 `run_py.py -c "..."` 内联执行，或将脚本写入 `./tmp/_explore.py` 后交给 `run_py.py` 运行（`run_py.py` 会自动注入 `<skill-root>/scripts`、执行沙箱引导，并自动探测 `./`、`./tmp/`、映射 `/tmp/` 与临时目录中的脚本路径）；脚本内直接 `import openpyxl, pandas, deposit_calc, xlsx_delivery` 或 `from inspect_xlsx import inspect_file` 即可（亦兼容 `inspect_xlsx` 别名）。遇含中文弯引号 `“”`/括号的文件名须先 `ls` 确认原名，严禁擅自改写为半角直引号 `"`：
  ```sh
  "<skill-root>/scripts/.venv/bin/python" -I -B "<skill-root>/scripts/run_py.py" -c "import openpyxl; print('ok')"
  "<skill-root>/scripts/.venv/bin/python" -I -B "<skill-root>/scripts/run_py.py" "./tmp/extract_cohort_data.py"
  ```
- **程序化口径核算 (`deposit_calc.py`)**：通过 CLI 或在自定义脚本中导入 `deposit_calc` 执行标准化计算与勾稽校验：
  - **时期锚点**：`compare_periods` 区分同比、季末环比（3/6/9/12 月比上季末）与非季末环比，以及“较上月/上月末”固定锚点（红字网点较上月、存款稳定度分母）。
  - **年增量同比与水平比例**：`yoy_increment` 严格执行 $B>0$ 算增长率 $(A-B)/B$、$B<0$ 只算金额、$B=0$ 增长率无定义；`level_ratio_to_growth` 仅在 $B>0$ 时将 $A/B$ 转换为增长率；写入 Excel 的公式必须加 `=IF(B3>0,...)` 保护以防 `#DIV/0!`。
  - **排名与比率变化**：`rank_change`（$\text{基期} - \text{当期}$，正进负退）；`share_ratio` 与 `pp_diff` 先各自求比率再求百分点差（避免重复乘 100）。
  - **经营指标与客群统计**：按需调用 `red_branch_summary`、`branch_avg_increment`、`deposit_deviation`、`deposit_stability`（1 月不算稳定度、2 月环比不可得）以及 `cohort_three_way_summary`（客群户均 = 三类合计余额 / 三类合计客户数，分母含流失类）。

### 第 4 步：模板填充 / 新建统计报表（详规见 [references/data-statistics.md](references/data-statistics.md) 与 [references/deposit-xlsx-workflow.md](references/deposit-xlsx-workflow.md)）
- **模板无损填充**：优先使用 `edit_xlsx.py`（`update_cells` / `write_tables` / `append_rows`），只填输入格或带保护公式，100% 保留模板原有样式、公式、合并与图表；复杂多表联查填报在 `cleanup_task.py plan` 登记下用 `run_py.py` 执行 `openpyxl` + `deposit_calc` + `xlsx_delivery.save_workbook_delivery()`。只填本次要求的统计范围，不擅自将单机构模板扩为全系统大表。
- **无模板新建统计表**：使用 `render_xlsx.py`（`corporate_blue` 视觉 + 存款 `number_format` + 涨跌红绿条件格式 + 合计高亮）或 `xlsx_delivery.create_workbook_delivery()`。
- **保留取数依据与统计说明**：保留来源文件、工作表、单元格和计算式的取数依据，简述本次统计范围及影响使用的缺数或口径冲突；不擅自改变模板业务展示区。

### 第 5 步：质检、归档与双重验收
- **统计口径验收**：核对单位、汇率折算、百分比/百分点差、正负号、排名进退方向、$B > 0 / B < 0 / B = 0$ 基期规则、模板机构/时点/指标覆盖、客群三类勾稽及户均口径，并如实说明缺数与口径冲突。
- **表格与归档验收（有文件产出时）**：必过 `recalc_audit.py` 且 `audit.total_errors == 0`、主文件非空、`status` 正常；**退出 0 不代表归档成功**，仅 `archive_status=success` 且非空 `files` 全 `copied`/`already_archived`（`archive_verified=true`）才提示 `🎉 文件归档成功，请到云空间查看。 ☁️✨`，其他按 `archive_user_notice` 展示；严禁转贴完整回执或泄露归档路径、任务 ID、内部日志，`archive_output` 禁作下载地址；退出 3 读回执不重生成。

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
