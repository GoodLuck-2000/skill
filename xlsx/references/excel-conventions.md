# Excel 公式重算、openpyxl 陷阱与财务模型规范

> 本页在编写自定义 `openpyxl`/`pandas` 脚本、调试 `recalc.py` 公式错误、制作图表或构建财务模型时按需读取；标准简单新建仅看主入口 `SKILL.md` 即可。

## 1. 工具选型与预装依赖

| 任务 | 推荐方案 |
|---|---|
| 带公式或格式的**创建**与**编辑** | `run_xlsx_task.py` 或 `openpyxl` + `xlsx_delivery` |
| **批量数据**导入或导出 | `pandas`（`read_excel`、`to_excel`）+ `xlsx_delivery.save_dataframe_delivery` |
| **快速预览**工作表 | `markitdown file.xlsx`（无单元格坐标，请勿据此规划编辑）；需要坐标/公式/样式时用 `read_xlsx.py` |
| **读取**模型（公式与缓存值） | `read_xlsx.py`（已内置两次 `load_workbook` 读取） |

预装依赖：`openpyxl`、`pandas`、`markitdown`、`defusedxml` · LibreOffice（`soffice`，沙箱环境通过 `scripts/office/soffice.py` 自动配置）。禁止默认先跑 `pip install`。

## 2. `recalc.py` 重算细节与 `not_computed`

`openpyxl` 写入的公式只是字符串，**不包含缓存计算值**。重算前 `pandas`、`load_workbook(data_only=True)` 及预览器读到的公式单元格均为 `None`。`run_xlsx_task.py` 与 `xlsx_delivery` 已内置自动调用 `recalc.py`；单独调试可执行：

```bash
"<python>" -I -B "<skill-root>/scripts/recalc.py" output.xlsx [timeout_seconds]   # 默认 30 秒
```

- LibreOffice 在**文件副本**上求值并仅回写结果值，返回 JSON：`status`（`success` | `errors_found`）、`total_formulas`、`total_errors`、`error_summary`（每类最多列 100 个，以 `total_errors` 为准，`locations_truncated` 表示被省略数量）。
- **JSON 含 `error` 键而非 `status` 说明未执行重算**，独立运行仅此情况退出非零（`errors_found` 独立运行也退出 0；加 `--deliver` 或经 `run_xlsx_task.py` 时有错强制退出 1 并阻止归档）。
- **绿灯只证可求值，不证逻辑正确**：先验证 2–3 个关键公式提取的数值符合预期，再铺开整张表。
- **`not_computed`（即使 `status=success` 也会出现）**：列出 LibreOffice 不支持的函数（如 `_xlfn.XLOOKUP`、`_xlfn.LET`）或外部工作簿链接（`='[1]Returns Analysis'!$B$2`）。经 `openpyxl` 保存后缓存值为空，直到 Excel 打开才会计算；如需提前看原值，用 `data_only=True` 读原文件并保留公式。直接/间接依赖它们的公式也会报 `#NAME?`，`IFERROR(B1,0)` 会得到兜底值且保留的旧值可能过时——均须保留公式并如实告知用户。
- **直接编辑工作表 XML 后**，必须删除每个已修改公式的 `<v>` 节点；若疏忽保留了旧值，有误公式只会被列入 `not_computed` 而不报错。

## 3. 公式兼容与选型规范

- **优先 Excel 2007 函数**：`SUMIFS`、`INDEX`、`MATCH`、`IFERROR`、`SUMPRODUCT`（无需前缀）。
- **六个 2007 后函数必须带 `_xlfn.` 前缀**：`_xlfn.TEXTJOIN`、`_xlfn.CONCAT`、`_xlfn.IFS`、`_xlfn.SWITCH`、`_xlfn.MAXIFS`、`_xlfn.MINIFS`（裸写报 `#NAME?`）。
- **严禁使用 `XLOOKUP`、`XMATCH`、`SORT`、`FILTER`、`UNIQUE`、`SEQUENCE`**：运行环境中的 LibreOffice 无法求值且 openpyxl 无溢出（spill）元数据；查找请用 `INDEX`/`MATCH`，排序/筛选/去重请在 Python 中完成。
- 缺少 `)` 报 `unbalanced brackets`；参数过少（如 `=ROUND(A1)`）LibreOffice 不报错但 Excel 打开可能提示修复文件。

## 4. `openpyxl` 常见陷阱

- **读取模型需两次加载**：`data_only=True` 只返缓存值不含公式；默认模式只返公式不含值。**严禁对 `data_only=True` 加载的工作簿执行保存**，否则公式会永久变成字面值。
- **刚写出的文件未重算前 `data_only=True` 均返回 `None`**（公式结果为 `""` 时也会返回 `None`）。
- **合并单元格**：只写左上角锚点单元格，其余单元格为只读 `MergedCell`。
- **`.xlsm` 保留宏**：`load_workbook(..., keep_vba=True)`。
- **含空格工作表名引用**：跨表引用必须加单引号 `='Assumptions Inputs'!$B$5`，否则求值为 `#VALUE!`。
- **文本框、形状与切片器保护**：用 openpyxl 保存会丢弃 `xl/drawings/` 中的 `<xdr:sp ` 与 `xl/slicers/`；修改前先用 `read_xlsx.py --summary` 检查，如存在应告知用户或直接编辑工作表 XML。
- **畸形工作簿防线**：数字格式引号未闭合（`'0.00 "USD'`）、以 `=` 开头的定义名称（defined name）、重复或空白表头会导致 Excel 提示修复文件。
- **富文本与数字格式**：局部粗斜体需 `load_workbook(rich_text=True)`（值为 `CellRichText`）；每个新增公式须单独设置 `number_format`（否则日期显示为 `45337`，30% 显示为 `0.3`）。
- **新建图表防重叠铁律**：
  - `chart.roundedCorners = False`
  - 图例及所有标题（`chart.legend`、`chart.title`、`chart.x_axis.title`、`chart.y_axis.title`）均设 `.overlay = False`
  - 有坐标轴的图表（非饼图/圆环图）设 `chart.x_axis.delete = False` 与 `chart.y_axis.delete = False`
  - 使用 `DateAxis` 时设 `chart.y_axis.crossAx = 500`

## 5. 财务模型规范（除非用户或原文件另有约定）

- **颜色：** 蓝字（`0,0,255`）硬编码输入与情景参数 · 黑字公式 · 绿字（`0,128,0`）跨工作表链接 · 红字（`255,0,0`）跨文件链接 · 黄底（`255,255,0`）关键假设与需用户填写单元格。
- **数字：** 货币 `$#,##0`（表头标明单位如 `Revenue ($mm)`）· 零值显示 `-`（`$#,##0;($#,##0);-`）· 负数括号 · 百分比 `0.0%` 且**存为小数**（`0.15` → `15.0%`；存入 `15` 会显示 `1500.0%`）· 估值倍数 `0.0x` · 年份存为文本（`"2024"`，勿显示为 `2,024`）。
- **结构：** 每项假设放在各自带标签的独立单元格中由公式引用（`=B5*(1+$B$6)`，勿写死 `=B5*1.05`）；各预测期公式保持一致；对可能为零的分母加零值保护。
