---
name: ym-deposit-reportanalysis
version: 0.2.0
description: >-
  个人存款业务数据分析、表格模板填报与经营督导专家技能。适用于读取与分析个人存款相关的 .xlsx/.xlsm/.xltx/.xls/.csv/.tsv 数据文档，依据个人存款业务规则完成口径映射与指标核算（年增量同比、季末环比与固定锚点、四行同业及系统内排名份额、百分点差、经营穿透、新增/存续/流失三类客群与户均会计分解），无损填充目标数据模板或新建规范统计报表，并撰写先总述后分述的经营对比分析报告（五项必报、五项重点）与弱机构筛选、学习对标及案例适配专项报告。不用于与个人存款及表格数据无关的纯 Word 文档、HTML 报告或独立脚本任务。
---

# 个人存款业务分析与报表填报专家 (`ym-deposit-reportanalysis`)

本 Skill 将**个人存款业务规则**与 **Excel 数据读取、核算、模板无损填充及质检归档**深度融合为一条端到端作业流水线：收到上传的存款数据文档与模板后，先按业务口径探查与核算数据，再精确填表或制表，并支撑有据可依的经营分析与专项督导输出。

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

## 一、端到端作业流水线（读表 → 核算 → 填表 / 分析 → 交付）

### 第 1 步：识别任务分工与业务要素
- **明确四项基本要素**：本行名称、报告日期、币种单位、机构范围（通常本级加下一级或下两级）。周、旬、月仅表示频率，不据此推定报告日或创建定时任务。
- **区分文件角色**：明确上传文件中哪些是**待填充数据模板**，哪些是**业务数据源表**（台账、四行同业表、客群明细、定期到期表）。

### 第 2 步：先模板、后源文件双阶段探查（详规见 [references/deposit-xlsx-workflow.md](references/deposit-xlsx-workflow.md)）
1. **探查模板**：先用 `inspect_xlsx.py --file "./<模板文件名>" --mode summary` 查看工作表结构，再用 `--mode slice --rows 1:30 --cols A:Z --unmerge-fill`（或 `--range A1:Z30 --unmerge-fill`）展平多级合并表头；接着用 `read_xlsx.py "./<模板文件名>" --range A1:Z30 --include-styles` 识别**模板自带公式格（严禁覆盖）**、**合并区左上角锚点**、**金额单位**与**百分比存储尺度**（`0.00%` 存小数 `0.215`，`0.00` 配 `(%)` 存 `21.5`，防止 100 倍错位）。
2. **探查数据源（避免超过 32K 输出上限）**：用 `inspect_xlsx.py --file "./<数据文件名>" --mode slice --rows 1:30 --unmerge-fill` 分块读取；若 `read_xlsx.py` 输出超过 `--max-output-chars=32000`，须缩小 `--range` / `--max-rows`，或直接用自定义脚本通过 `run_py.py` 读取处理全表（不要硬拉全表 stdout）。含公式源表用 `read_xlsx.py` 核验公式与缓存值。

### 第 3 步：按存款业务规则做 Python 精确核算（严禁心算）
- **精准映射与防重**：按**机构代码**或经校验的**名称 + 日期 + 指标 + 币种 + 范围**匹配，绝不按固定行号拼接，绝不把上级合计与下级明细重复相加。
- **自定义脚本统一经 `run_py.py` 执行**：严禁在当前目录 `./` 编写的脚本（如 `./extract_cohort_data.py`）中裸写 `from _bootstrap import bootstrap`（`./` 目录没有 `_bootstrap.py`），也严禁直接裸导 `openpyxl`/`pandas`（沙箱禁止 `os.uname()` 会报权限错误）。统一按下方写法运行自定义脚本，`run_py.py` 会自动注入 `<skill-root>/scripts` 路径与沙箱引导，脚本内直接 `import openpyxl, pandas, deposit_calc, xlsx_delivery` 即可：
  ```sh
  "<skill-root>/scripts/.venv/bin/python" -I -B "<skill-root>/scripts/run_py.py" "./extract_cohort_data.py"
  ```
- **程序化口径核算 (`deposit_calc.py`)**：通过 CLI 或在自定义脚本中导入 `deposit_calc` 执行标准化计算与勾稽校验：
  - **时期锚点**：`compare_periods` 区分同比、季末环比（3/6/9/12 月比上季末）与非季末环比，以及“较上月/上月末”固定锚点（红字网点较上月、存款稳定度分母）。
  - **年增量同比与水平比例**：`yoy_increment` 严格执行 $B>0$ 算增长率 $(A-B)/B$、$B<0$ 只算金额、$B=0$ 增长率无定义；`level_ratio_to_growth` 仅在 $B>0$ 时将 $A/B$ 转换为增长率；写入 Excel 的公式必须加 `=IF(B3>0,...)` 保护以防 `#DIV/0!`。
  - **排名与比率变化**：`rank_change`（$\text{基期} - \text{当期}$，正进负退）；`share_ratio` 与 `pp_diff` 先各自求比率再求百分点差（避免重复乘 100）。
  - **按需深入口径**：经营穿透调用 `red_branch_summary`、`branch_avg_increment`、`deposit_deviation`、`deposit_stability`（1 月不算稳定度、2 月环比不可得）；客群归因调用 `cohort_three_way_summary`（户均 = 三类合计余额 / 三类合计客户数，含流失类）与 `cohort_avg_attribution`（精确会计分解 $\sum C_g = H_1 - H_0$）。

### 第 4 步：按业务场景生成模板成品 / 统计报表 / 分析报告
- **场景 A｜数据统计与模板填充**（[references/data-statistics.md](references/data-statistics.md) + [references/deposit-xlsx-workflow.md](references/deposit-xlsx-workflow.md)）：
  - **模板填充**：优先 `edit_xlsx.py`（`update_cells` / `write_tables` / `append_rows`），仅填输入格或带保护公式，100% 保留模板原有样式、公式、合并与图表；复杂多表联查填报在 `cleanup_task.py plan` 登记下用 `openpyxl` + `deposit_calc` + `xlsx_delivery.save_workbook_delivery()`。
  - **无模板新建表**：用 `render_xlsx.py`（`corporate_blue` 视觉 + 存款 `number_format` + 涨跌红绿条件格式 + 合计高亮）或 `xlsx_delivery.create_workbook_delivery()`。
  - 保留单元格取数溯源依据与缺数/冲突说明；默认不展开未要求的经营穿透或子客群详细分析。
- **场景 B｜个人存款经营对比分析**（[references/comparative-analysis.md](references/comparative-analysis.md)）：
  - 基于第 3 步核算结果，输出“本级全辖总览 ＋ 纳入范围的每家下级机构各一段点评”，每段覆盖**五项必报**（年增量同比、同业四行排名及进退、四行份额及变化并关注增存量差距、系统内排名及进退、系统内占比及变化）。
  - 写作铁律：**先总述再分述**、**每段首句必须是数据支持的观点**、正反如实限定、相关不等于因果；默认总体层仅提示可进一步开展经营穿透或子客群归因，全面分析后提炼**五项重点**（五个经营方面）。未指定导出文件时直接输出文字报告；附带分析表时走 `render_xlsx.py` / `xlsx_delivery` 交付。
- **场景 C｜专项指导、弱机构筛选与案例匹配**（[references/special-guidance.md](references/special-guidance.md)）：
  - 明确前置四条件 $\rightarrow$ 组合筛选薄弱行并严格区分全系统/规模组/对标组位次（[references/benchmark-selection.md](references/benchmark-selection.md)）$\rightarrow$ 逐家匹配同级同维度更优且体量相近对标行（无合适对象明示“未找到合适对标行”；缺做法材料写成待核实交流问题）$\rightarrow$ 核验案例知识库状态并分离两类证据（[references/case-matching.md](references/case-matching.md)）。
  - 连贯写出“短板判断 – 数据证据 – 相近体量对标行及比较证据 – 案例方案与适配理由 – 建议学习、实施或核实的事项”，不擅设强制目标、期限或责任人；需附对照表文件时走规范表格交付。

### 第 5 步：质检、归档与双重验收
- **业务验收**：核对单位、百分点差、正负号、排名方向、$B > 0 / B < 0 / B = 0$ 基期规则、机构全覆盖、观点先行结构与局限披露（缺数、未接入知识库、未找到对标行）。
- **表格与归档验收（有文件产出时）**：必过 `recalc_audit.py` 且 `audit.total_errors == 0`、主文件非空、`status` 正常；**退出 0 不代表归档成功**，仅 `archive_status=success` 且非空 `files` 全 `copied`/`already_archived`（`archive_verified=true`）才提示 `🎉 文件归档成功，请到云空间查看。 ☁️✨`，其他按 `archive_user_notice` 展示；严禁转贴完整回执或泄露归档路径、任务 ID、内部日志，`archive_output` 禁作下载地址；退出 3 读回执不重生成。

---

## 二、核心红线速查（业务口径 × 表格工程）

1. **真实性与缺失红线**：严禁编造数值、汇率、做法或案例；**缺失值严禁填 `0`**（表格留空并在说明中披露）；口径冲突仅针对受影响项追问，不放宽条件凑数。
2. **数值精度与格式红线**：**严禁对原始数据做 `round()` 截断**，显示小数位一律通过 Excel `number_format` 控制；计算字段写 Excel 2007 兼容公式并加零/负保护；禁用 `XLOOKUP`/`XMATCH`/`SORT`/`FILTER`/`UNIQUE`/`SEQUENCE`，`_xlfn.` 六函数须带前缀。
3. **口径不可互换红线**：严格区分时点余额/年增量/年日均/旬月新增，不重算已折人民币数据；严格区分**资金承接率（AUM）**与**存款续存率（存款）**；客群按新增/存续/流失互斥拆分且**户均以三类合计为分母**；`data_only=True` 打开的工作簿严禁保存。

---

## 三、按需阅读地图（Progressive Disclosure）

按当前作业阶段按需读取（同任务同版本复用，不预读未选择维度）：

| 作业阶段 / 主题 | 参考文档 | 覆盖内容 |
| --- | --- | --- |
| 读表、核算与模板填报衔接 | [references/deposit-xlsx-workflow.md](references/deposit-xlsx-workflow.md) | 双阶段探查、公式格保护、指标-脚本-Excel 公式对照、算析联动 |
| 数据统计口径与汇率核验 | [references/data-statistics.md](references/data-statistics.md) | 模板映射、基础公式、权威汇率检索与统计交付清单 |
| 经营对比分析报告写作 | [references/comparative-analysis.md](references/comparative-analysis.md) | 机构全覆盖、五项必报、重要性研判、五项重点与观点先行写作 |
| 专项指导报告规范 | [references/special-guidance.md](references/special-guidance.md) | 前置四条件、五要素分段结构与交付检查 |
| 弱机构筛选与学习对标 | [references/benchmark-selection.md](references/benchmark-selection.md) | 排名集合区分、交集筛选、体量相近与子客群同维对标 |
| 案例知识库检索与匹配 | [references/case-matching.md](references/case-matching.md) | 入口核验、四级状态、原文六项校验与双证据链分离 |
| 经营穿透指标口径 | [references/operating-metrics.md](references/operating-metrics.md) | 县域/城市/省会、红字网点、网均、到期、偏离度、稳定度 |
| 客群统计与子客群归因 | [references/customer-cohort-attribution.md](references/customer-cohort-attribution.md) | 三类拆分、户均口径与精确会计贡献分解公式 |
| 脚本接口与计算引擎规格 | [references/spreadsheet-specs.md](references/spreadsheet-specs.md) | `inspect_xlsx`/`render_xlsx`/`edit_xlsx`/`recalc_audit`/`deposit_calc` 与 API |
| 存款报表视觉、格式与避坑 | [references/excel-conventions.md](references/excel-conventions.md) | `corporate_blue` 配色、存款数字格式、公式重算与 `openpyxl` 陷阱 |
| 交付契约与统一归档 | [references/delivery.md](references/delivery.md) | 归档契约、公开 API、失败重试与云空间展示话术 |
| 确定性流程、清理与排错 | [references/execution-and-cleanup.md](references/execution-and-cleanup.md) | 路径边界、`cleanup_task.py` 三阶段清理、JSON 传参与退出码排查 |
