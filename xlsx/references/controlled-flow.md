# 确定性流程与安全下一步

路径定位与任务目录边界统一遵守 `<skill-root>/SKILL.md#执行环境约束与首步自检`；占位符必须用宿主本次已确认的真实目录替换，禁止猜测路径。

## 新建、编辑、转换与自定义脚本交付

1. **标准新建 (`run_xlsx_task.py create`)**：从 stdin 接收 JSON 规格，自动执行环境检查、重名版本递增、临时清单登记、构建、公式重算（`recalc.py`）、零错误校验、原子发布、**强制归档**与临时文件清理。业务失败后立即清理本次临时文件及清单，返回 `status=failed`、`task_status=failed_cleaned`，修正后重新 `create`。
2. **标准编辑 (`run_xlsx_task.py edit`)**：自动将源文件加入 `protected_inputs`，对 `.xlsm` 自动启用 `keep_vba=True`；在写入前先检测 `xl/drawings/`（`<xdr:sp `）与 `xl/slicers/`，防止 openpyxl 静默丢失文本框/形状/切片器。默认要求零公式错误；若原文件已有错误，须先用 `read_xlsx.py` 核实后再显式传 `--allow-inherited-errors` 仅放行原错。
3. **格式转换 (`run_xlsx_task.py convert`)**：支持 `.csv`/`.tsv` 与 `.xlsx`/`.xltx` 互转，保护源文件，自动校验与归档。
4. **自定义 Python 脚本交付 (`run_xlsx_task.py deliver` 或 `xlsx_delivery` API)**：
   - 复杂财务建模、`pandas` 清洗等需要自定义 Python 逻辑的场景，**禁止**直接调用 `wb.save("最终.xlsx")` 后结束任务。
   - 方式 A：脚本内调用 `xlsx_delivery.save_workbook_delivery(wb, "最终.xlsx", protected_inputs=[...])` 或 `save_dataframe_delivery(...)`；
   - 方式 B：配合 `cleanup_task.py plan` 登记中间脚本与暂存文件后，调用 `run_xlsx_task.py deliver ./暂存.xlsx "最终.xlsx" --protect-input ./原件.xlsx --manifest cleanup.json`（或加 `--remove-staged` 清理暂存文件）。

## 归档失败后的重试

归档失败或冲突不影响已验收主文件；如需重试归档，只使用 `./` 中已验收的主文件重新执行：
- `run_xlsx_task.py deliver ./目标.xlsx --protect-input ./原件.xlsx`（或 `archive_delivery.py 目标.xlsx --protect-input ./原件.xlsx`），**禁止**为了重新归档而重跑新建或编辑生成。

## 读取结果显式交付

```python
execute(command="\"<python>\" -I -B \"<skill-root>/scripts/read_xlsx.py\" ./原件.xlsx --format json -o 提取.json --delivery")
```

仅在同时传递 `-o` 与 `--delivery` 时，写入原子交付文件并自动归档；普通预览和不带 `--delivery` 的本地读取不触发归档。

## 文件定位与读取规则

| 文件或资源 | 路径基准与读取规则 |
|---|---|
| 上传电子表格与数据输入 | 仅在任务 `./` 顶层定位，优先明确文件名；不递归或从 `./output/` 补找。 |
| 新建、编辑、转换、交付主文件 | 仅接收裸文件名，固定写入任务目录 `./`；禁止 `./` 前缀、子目录、父目录或符号链接。 |
| 归档副本 | `./output/{questionId}/<主文件名>`，仅由代码写入，默认不扫描或读取。 |
| Skill 内部资源 | 脚本与参考文档以宿主确认的 `<skill-root>` 为基准；禁止将业务数据写入 `<skill-root>`。 |
