# 工具调用约定与故障排查

路径定位与任务目录边界统一遵守 `<skill-root>/SKILL.md#执行环境约束与首步自检`。

## 命令构造与复杂 JSON

1. **定位解释器与 `<skill-root>`**：优先使用 `"<skill-root>/scripts/.venv/bin/python"`（若宿主未预置 `.venv` 则使用宿主已预装的 `python3`/`python`），携带 `-I -B`（**不加 `-S`**，以免屏蔽 `openpyxl`、`pandas`、`markitdown`、`defusedxml`）。
2. **单次命令与完整 stdin**：使用 `execute(command=...)` 时，quoted heredoc（`<<'JSON' ... JSON`）可避免 Shell 展开 `$()` 或反引号，但仍须保证 JSON 语法合法、逗号/括号闭合且结束标记独立成行。
3. **超长或含复杂转义的规格**：当 JSON 中包含大量双引号、反斜杠或动态计算数据时，用 Python `json.dumps(..., ensure_ascii=False, allow_nan=False)` 构造并通过 `subprocess.run(..., input=payload)` 传给 `run_xlsx_task.py`，或在自定义 Python 脚本中直接调用 `xlsx_delivery.save_workbook_delivery()` / `save_dataframe_delivery()`。

## 常见故障与退出码处理

- **退出码 `0`**：主业务完成，但仍须检查回执 JSON 中的 `archive_status`（是否为 `success`）和 `recalc.total_errors`（是否为 `0`）。
- **退出码 `1`**：可能是环境检查失败（`environment_failed`）、JSON/规格校验失败、公式重算报错（`recalc_failed` / 公式错误）、输入保护拦截，或单独调用 `archive_delivery.py` 时归档失败（此时仍核对主文件是否已发布）。先读完整 JSON 错误字段定位原因后再修正，勿盲目重跑。
- **退出码 `3`**：主文件已发布且归档已执行，但 `cleanup_incomplete` 或 `archive_status=partial`。读取 `cleanup` 与 `warnings` 仅清理残余或重试归档，**严禁重新生成覆盖主文件**。
- **`/large_tool_results/` 大结果读取**：必须使用宿主 `read_file` 工具按真实 schema 分段读取，严禁使用 Shell `cat` 或 Python 读取。
- **依赖与报错边界**：若提示缺少 `openpyxl`/`pandas`/`defusedxml` 或 `soffice`，先核对是否用对了宿主预置解释器；不可私自 `pip install` 绕过环境限制，如实报告缺失组件并停止。
