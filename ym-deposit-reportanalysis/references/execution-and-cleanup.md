# 确定性流程、清理机制与工具调用故障排查

路径定位与任务目录边界统一遵守 [SKILL.md#执行环境约束与首步自检](../SKILL.md#执行环境约束与首步自检)：
- **Skill 内置脚本（路径固定已知）**：`<skill-root>` 必须替换为宿主实际读取 `SKILL.md` 的真实目录路径；`environmental_testing.py`、`inspect_xlsx.py`、`read_xlsx.py`、`deposit_calc.py`、`edit_xlsx.py`、`render_xlsx.py`、`autofit_xlsx.py`、`recalc_audit.py`、`run_xlsx_task.py`、`cleanup_task.py`、`run_py.py` 均固定位于 `.skills/ym-deposit-reportanalysis/scripts/` 下，**直接用真实可运行解释器（优先 `.skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3`，或 `.venv/bin/python`，无 `.venv` 时直接用 `python3`）加 `-I -B ".skills/ym-deposit-reportanalysis/scripts/<脚本>.py" ...` 调用**，严禁省略 `/scripts/`、严禁写成 `.skills/.../` 占位省略号，也无需包一层 `run_py.py`（`run_py.py` 亦对误传的内置脚本名做了同级导向兜底）。
- **模型自建临时脚本（禁 `write_file`、先查后调、防同名与 3 次熔断）**：所有文件参数（尤其含空格、括号与中文弯引号 `“”` 的文件名，须先 `ls` 核对原名）一律用双引号包裹；**严禁用 `write_file` 写入 `/Users/...`、`/tmp/...` 或任何 `.py`/`.json` 临时脚本**；严禁私自执行 `pip`，或绕过 `run_py.py` 直接裸调 `python3 -c "import openpyxl/pandas..."`。临时代码优先在 `execute` 中用 `run_py.py - <<'PY'`（单引号 heredoc）免落地执行；若写入 `.py` 文件，统一在 `execute` 中用 `cat <<'PY' > ./tmp/xxx.py` 写入 `./tmp/`（**严禁命名为 `pandas.py`/`numpy.py`/`openpyxl.py`/`testing.py`/`test.py` 等库同名文件**），并在调用前**先执行 `ls -la ./ ./tmp/` 查清实际路径**后再交由 `.skills/ym-deposit-reportanalysis/scripts/run_py.py` 运行（`run_py.py` 会将 `site-packages` 置于工作/临时目录之前防循环导入，探测真实脚本路径，对只读 `open()` / `load_workbook()` 做中文弯引号容错，并兼容 `ws.max_col` 与空行 `ws[row]` 安全读取；脚本内仍应使用 `ws.cell(row=r, column=c).value` 并禁裸写 `from _bootstrap import bootstrap`）。**任何相同报错或空结果探测最多尝试 3 次，禁止翻找 `/opt/python/...` 等系统目录，第 3 次仍失败立即停手报告用户。**

---

## 一、确定性工具流程与路径边界

### 1. 文件定位与读写边界

| 文件或资源 | 路径基准与读取规则 |
| --- | --- |
| 上传电子表格与数据输入 | 仅在任务 `./` 顶层按相对路径定位（若对话出现 `/Users/.../Desktop/文件.xlsx` 或 `C:\...\文件.xlsx` 等宿主本机路径，只取末尾文件名去 `./` 用 `ls -la` 查看）；**严禁对任何表格文件调用 `read_file`，严禁执行 `cd`，严禁传入 `/Users/...` 或盘符绝对路径**，必须通过 `.skills/ym-deposit-reportanalysis/scripts/inspect_xlsx.py` / `read_xlsx.py` 读取；不递归或从 `./output/` 补找。 |
| 新建、编辑、转换、交付主文件 | 仅接收 `./` 下**尚不存在的全新裸文件名**，固定写入任务目录 `./`；禁止 `./` 前缀、子目录、父目录、符号链接，严禁 `--in-place` 或覆盖已上传模板、源文件及既有成品。 |
| 归档副本 | `./output/{questionId}/<主文件名>`，仅由代码写入，默认不扫描或读取。 |
| Skill 内部资源 | 脚本与参考文档以宿主确认的 `<skill-root>` 为基准；禁止将业务数据写入 `<skill-root>`。 |

### 2. 五类操作标准入口

1. **0-to-1 规范渲染 (`render_xlsx.py`) / 标准新建 (`run_xlsx_task.py create`)**：按 `corporate_blue` 视觉规范生成，自动调用 `autofit_xlsx.py` 与 `recalc_audit.py`，原子发布至 `./<裸文件名>` 并强制归档（自动保护配置与 `data_source` 原件）；多 Sheet 复杂图表亦可走 `run_xlsx_task.py create`。
2. **原格式无损修改 / 模板填充 (`edit_xlsx.py`) / 受控修改 (`run_xlsx_task.py edit`)**：100% 保留原文件样式、公式、图表与合并单元格，只改目标值或克隆行样式（自动解析合并单元格主格、安全移位下方合并区），过 `recalc_audit.py` 后原子发布并强制归档；`run_xlsx_task.py edit` 额外提供 `xl/drawings/` 形状与 `xl/slicers/` 阻断保护。
3. **格式转换 (`run_xlsx_task.py convert`)**：支持 `.csv`/`.tsv`、`.et`/`.ett` 与 `.xlsx`/`.xltx` 转换（输入 `.et`/`.ett` 统一交付 `.xlsx`/`.xltx`/`.csv`/`.tsv`），保护源文件，自动校验与归档。
4. **自定义 Python 脚本执行与交付 (`run_py.py` + `xlsx_delivery` API 或 `run_xlsx_task.py deliver`)**：
   - 在 `./` 编写的自定义提取/核算脚本（如 `./extract_cohort_data.py`），**禁止裸写 `from _bootstrap import bootstrap`**（当前目录没有 `_bootstrap.py`），统一通过 `run_py.py` 启动以自动加载 `<skill-root>/scripts` 与沙箱 `os.uname()` 防护：`".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/run_py.py" "./extract_cohort_data.py"`。
   - 复杂存款口径核算与多表模板填报脚本，**严禁**直接调用 `wb.save("最终.xlsx")` 或 `df.to_excel()` 结束任务。
   - **方式 A**：脚本内调用 `xlsx_delivery.save_workbook_delivery(wb, "最终.xlsx", protected_inputs=[...], source_path=...)` 或 `save_dataframe_delivery(...)`；
   - **方式 B**：配合 `cleanup_task.py plan` 登记中间脚本与暂存文件后，调用 `run_xlsx_task.py deliver "./暂存.xlsx" "最终.xlsx" --protect-input "./原件.xlsx" --manifest cleanup.json`（或加 `--remove-staged` 清理暂存文件）。
5. **读取结果显式交付**：仅在同时传递 `-o` 与 `--delivery` 时写入原子交付文件并自动归档；普通预览和不带 `--delivery` 的本地读取不触发归档：
   ```sh
   ".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/read_xlsx.py" "./原件.xlsx" --format json -o "提取.json" --delivery
   ```

### 3. 归档失败后的重试

归档失败或冲突不影响已验收主文件；如需重试归档，只使用 `./` 中已验收的主文件重新执行，**严禁**为了重新归档而重跑新建或编辑生成：
- `run_xlsx_task.py deliver ./目标.xlsx --protect-input ./原件.xlsx`（或 `archive_delivery.py 目标.xlsx --protect-input ./原件.xlsx`）。

---

## 二、临时文件清理机制 (`cleanup_task.py`)

### 1. 自动任务入口（无需手动清理）

使用 `.skills/ym-deposit-reportanalysis/scripts/run_xlsx_task.py` 的 `create`、`edit`、`convert` 时，runner 会在 `./` 自动创建独占 `xlsx-<mode>-<hex>.cleanup.json` 与 `.spec.json`，并在成功交付与归档（或失败回滚）后自动调用 `seal_cleanup`、`cleanup_task` 与 `retire_cleanup_manifest` 删除所有登记中间项及清单本身：
- 退出 `0` 且 `cleanup_complete=true`、`manifest_removed=true`：全部中间项已清理。
- 退出 `3`（`task_status=cleanup_incomplete`）：主文件已验收保留，清理存在残留；读取 `cleanup` 诊断并处理具体残留项，**不重跑生成**。
- 中断恢复：
  ```sh
  ".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/run_xlsx_task.py" resume <manifest>
  ```

### 2. 自定义 Python 脚本三阶段显式清理

自行编写中间构建/核算脚本（如 `analyze_deposit.py`）和暂存工作簿（如 `stage.xlsx`）时，在创建中间文件之前先登记：

1. **创建前登记 (`plan`)**：
   ```sh
   ".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/cleanup_task.py" plan xlsx-work.cleanup.json --file analyze_deposit.py --file stage.xlsx --protect ./原件.xlsx --deliverable 存款统计表.xlsx
   ```
2. **交付并归档 (`deliver --manifest`)**：直接传入 `--manifest xlsx-work.cleanup.json`，`run_xlsx_task.py deliver` 会在重算、校验、原子发布并强制归档完成后自动执行 `seal` 与 `clean`：
   ```sh
   ".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/run_xlsx_task.py" deliver ./stage.xlsx "存款统计表.xlsx" --protect-input ./原件.xlsx --manifest xlsx-work.cleanup.json --compact-receipt
   ```
3. **异常或手动收尾 (`seal` + `clean`)**：若脚本中途失败，确认进程已退出后依次执行：
   ```sh
   ".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/cleanup_task.py" seal xlsx-work.cleanup.json --outcome failed
   ".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/cleanup_task.py" clean xlsx-work.cleanup.json
   ```

> 平台限制：自动任务清理与锁机制依赖标准 POSIX 目录描述符操作（`O_NOFOLLOW`、`O_DIRECTORY`、`dir_fd`）及 `fcntl` 文件锁；缺失时不降级删除并明确拒绝。

---

## 三、命令构造、复杂 JSON 与常见故障排查

1. **单次命令与完整 stdin**：执行命令时，quoted heredoc（`<<'JSON' ... JSON`）可避免 Shell 展开 `$()` 或反引号，但仍须保证 JSON 语法合法、逗号/括号闭合且结束标记独立成行。
2. **超长或含复杂转义的规格**：当 JSON 中包含大量双引号、反斜杠或动态计算数据时，在自定义 Python 脚本中用 `json.dumps(..., ensure_ascii=False, allow_nan=False)` 构造并通过 `subprocess.run(..., input=payload)` 传给 `run_xlsx_task.py` / `edit_xlsx.py` / `render_xlsx.py`，或直接调用 `xlsx_delivery.save_workbook_delivery()` / `save_dataframe_delivery()`。
3. **退出码排查**：
   - **退出码 `0`**：主业务完成，但仍须检查回执 JSON 中的 `archive_status`（是否为 `success`）和 `recalc.total_errors`（是否为 `0`）。
   - **退出码 `1`**：可能是环境检查失败（`environment_failed`）、JSON/规格校验失败、公式重算报错（`recalc_failed` / 公式错误）、输入保护拦截，或单独调用 `archive_delivery.py` 时归档失败（此时仍核对主文件是否已发布）。先读完整 JSON 错误字段定位原因后再修正，勿盲目重跑。
   - **退出码 `3`**：主文件已发布且归档已执行，但 `cleanup_incomplete` 或 `archive_status=partial`。读取 `cleanup` 与 `warnings` 仅清理残余或重试归档，**严禁重新生成覆盖主文件**。
4. **`/large_tool_results/` 大结果读取**：必须使用宿主 `read_file` 工具分段读取，严禁使用 Shell `cat` 或 Python 读取（**注意：`read_file` 仅限此路径与 `.md` 参考文档，严禁对任何 `.xlsx`/`.xlsm`/`.xltx`/`.et`/`.ett`/`.xls`/`.csv`/`.tsv` 等数据文件调用 `read_file`**）。
5. **依赖与报错边界（3 次上限熔断）**：若提示缺少 `openpyxl`/`pandas`/`defusedxml` 或解释器不存在，按 `environmental_testing.py --check` 确认用 `.venv/bin/python3`（`.venv/bin/python` 或容器 `python3`）加 `-I -B` 执行；**严禁私自 `pip` 安装，也严禁反复执行 `ls /opt/python/... | grep ...` 翻找系统目录**。同一命令或同一报错**最多重试 3 次**，超过 3 次仍失败立即停止并向用户如实报告缺失/阻塞信息。
