# 存款报表视觉规范、公式重算与 openpyxl 陷阱

> 本页在从 0 到 1 定制存款分析报表视觉样式、编写自定义 `openpyxl`/`pandas` 填表或核算脚本、调试 `recalc_audit.py`/`recalc.py` 公式错误及绘制图表时按需读取。

## 1. `corporate_blue` 统一视觉规范（`render_xlsx.py` 强制基准）

| 区域 | 字体与字号 | 填充背景色 (Hex) | 对齐方式 | 边框规范 |
|---|---|---|---|---|
| **表大标题 (Title)** | 微软雅黑 / Arial，14pt，加粗，深灰 `#1F2937` | 浅灰蓝 `#EDF2F7` | 跨表格全列**合并居中**，垂直居中 | 四周加**中粗外边框** (`medium`, `#1E3A5F`) |
| **主表表头 (Header)** | 微软雅黑 / Arial，11pt，加粗，白色 `#FFFFFF` | 深蓝 `#1E3A5F` | 水平居中，垂直居中，开启自动换行 | 细白/浅灰内框线，底部中粗边框 |
| **参考/矩阵副表表头** | 微软雅黑 / Arial，10pt，加粗，深蓝 `#1E3A5F` | 浅灰蓝 `#D9E2EC` | 水平居中，垂直居中 | 细灰边框 (`thin`, `#CBD5E1`) |
| **常规数据行 (Data)** | 微软雅黑 / Arial，10pt，常规，黑色 `#111827` | 白色 `#FFFFFF`（可选斑马纹 `#F8FAFC`） | 文本**左对齐**、数字**右对齐**、日期/代码**居中** | 内部细灰框线 (`thin`, `#D1D5DB`)，数据区块四周加**中粗外边框** |
| **合计/汇总行 (Total)** | 微软雅黑 / Arial，10pt，加粗，黑色 `#111827` | 浅暖灰/浅蓝 `#E2E8F0` | 同数据行对齐规范 | 顶部细线，底部中粗线 |
| **条件格式 (涨跌/正负)** | 同数据行，负值红字 `#DC2626` / 正值绿字 `#16A34A` | 可选极浅红 `#FEE2E2` / 极浅绿 `#DCFCE7` | 右对齐 | 同数据行 |

- **行高规范**：标题行高 `28`、表头行高 `24`、数据行高 `20`（自动换行超长按行数动态撑高）。
- **列宽规范**：ASCII 计 `1.0`、中文/全角计 `2.1`、加粗乘以 `1.1`，数值/日期按 `number_format`（千分位/货币/负号括号/百分比）及字号留足余量防 `#####`，未重算公式列自动预留最小安全宽度（14–20）；`render_xlsx`、`edit_xlsx` 与 `xlsx_delivery` 保存链路默认执行自适应或“只扩不缩”加宽，保留模板已有较宽列与已换行备注列。

## 2. 公式重算与 `not_computed`

`openpyxl` 写入的公式只是字符串，**不包含缓存计算值**。`render_xlsx.py`、`edit_xlsx.py`、`run_xlsx_task.py` 与 `recalc_audit.py` **默认执行几十毫秒级静态核验**（ZIP/OOXML 完整、Excel 错误字面量与语法检查，不冷启动 LibreOffice）；仅在显式传入 `--recalc` 或 `recalc=True` 时，才通过 `recalc.py` + `office/soffice.py` 在隔离副本上调用 LibreOffice 重算并回写 `<v>` 缓存值。用户直接用 Excel/WPS 打开时会自动重算公式。

- **`not_computed`**：LibreOffice 不支持的函数（`_xlfn.XLOOKUP`、`_xlfn.LET`）或外部工作簿链接（`='[1]Returns Analysis'!$B$2`）经 openpyxl 保存后缓存为空，直到 Excel 打开才计算；依赖它们的公式也会报 `#NAME?`，`IFERROR(...)` 会返回兜底值且旧缓存可能过时，均须保留公式并如实告知用户。
- **直接编辑 XML 后**务必删除已修改公式的 `<v>` 节点，否则保留旧值会导致有错公式只被列入 `not_computed` 而不报错。

## 3. 公式兼容与选型规范

- **优先 Excel 2007 函数**：`SUMIFS`、`INDEX`、`MATCH`、`IFERROR`、`SUMPRODUCT`（无需前缀）。
- **六个 2007 后函数必须带 `_xlfn.` 前缀**：`_xlfn.TEXTJOIN`、`_xlfn.CONCAT`、`_xlfn.IFS`、`_xlfn.SWITCH`、`_xlfn.MAXIFS`、`_xlfn.MINIFS`（裸写报 `#NAME?`）。
- **严禁使用 `XLOOKUP`、`XMATCH`、`SORT`、`FILTER`、`UNIQUE`、`SEQUENCE`**：LibreOffice 无法求值且 openpyxl 无溢出（spill）元数据；查找请用 `INDEX`/`MATCH`，排序/筛选/去重请在 Python 中完成。
- 缺少 `)` 报 `unbalanced brackets`；参数过少（如 `=ROUND(A1)`）LibreOffice 不报错但 Excel 打开可能提示修复文件。

## 4. `openpyxl` 常见陷阱

- **读取模型需两次加载**：`data_only=True` 只返缓存值不含公式；默认模式只返公式不含值。**严禁对 `data_only=True` 加载的工作簿执行保存**，否则公式会永久变成字面值。
- **合并单元格**：只写左上角锚点单元格，其余单元格为只读 `MergedCell`（`edit_xlsx.py` 已内置自动解析）。
- **1-based 安全单元格读取**：遍历/读取单元格一律使用 `ws.cell(row=r, column=c).value`（1-based）或 `ws.iter_rows(values_only=True)`；**严禁使用 `ws[row][col]` 下标**，避免空行或只读工作表抛出 `IndexError: tuple index out of range`。
- **`.xlsm` 保留宏**：`load_workbook(..., keep_vba=True)`。
- **含空格工作表名引用**：跨表引用必须加单引号 `='Assumptions Inputs'!$B$5`，否则求值为 `#VALUE!`。
- **文本框、形状与切片器保护**：用 openpyxl 保存会丢弃 `xl/drawings/` 中的 `<xdr:sp ` 与 `xl/slicers/`；修改前先用 `inspect_xlsx.py --mode summary` 或 `read_xlsx.py --summary` 检查。
- **畸形工作簿防线**：数字格式引号未闭合（`'0.00 "USD'`）、以 `=` 开头的定义名称、重复或空白表头会导致 Excel 提示修复文件。
- **富文本与数字格式**：局部粗斜体需 `load_workbook(rich_text=True)`（值为 `CellRichText`）；每个新增公式须单独设置 `number_format`。
- **新建图表防重叠铁律**：`chart.roundedCorners = False`；图例及所有标题设 `.overlay = False`；非饼图/圆环图设 `chart.x_axis.delete = False` 与 `chart.y_axis.delete = False`；使用 `DateAxis` 时设 `chart.y_axis.crossAx = 500`。

## 5. 个人存款报表数字格式与填表规范（除非用户模板另有约定）

- **金额格式**：亿元级保留两位小数 `#,##0.00;(#,##0.00);"-"` 或 `#,##0.00`；万元/元级依表头单位设 `#,##0.00` 或 `#,##0`（严禁对源数值调用 `round()` 截断，仅通过 `number_format` 控制展示精度）。
- **比率与百分点格式**：
  - 份额、占比、增长率、资金承接率、存款续存率、偏离度、稳定度以小数存储时（如 `0.215`），统一用 `0.00%`（或按模板用 `0.0%`）；
  - 百分点变化列（如“较年初变化(个百分点)”）若按百分点数值存储（如 `1.25` 表示 `+1.25` 个百分点），设 `+#,##0.00;-#,##0.00;0.00` 或 `0.00`，严禁套用 `%` 格式或二次乘 100。
- **排名、进退与代码**：排名名次用 `0`；排名进退（$\text{基期} - \text{当期}$）用 `+#,##0;-#,##0;0`；机构代码与带前导零编号用文本格式 `@`，避免丢失前导零（如 `"00123"`）。
- **颜色与条件格式**：同业/同比负向变化或红字网点负增量可用红字 `#DC2626`，正向改善用绿字 `#16A34A`；若按分析底稿区分手工输入与公式单元格，可用蓝字（`0,0,255`）标手工输入、黑字标同表公式、绿字（`0,128,0`）标跨工作表链接、黄底（`255,255,0`）标关键参数假设。
- **公式防错与缺失处理**：每个新增公式须单独设置 `number_format`；年增量同比及比率公式必须加分母大于 0 保护（如 `=IF(B3>0,(C3-B3)/B3,"")`），缺失值保持为空 cell（`None`）而不填 `0`。若特定任务明确要求通用财务模型（如 `$#,##0` 货币或估值倍数 `0.0x`），遵循其约定即可。
