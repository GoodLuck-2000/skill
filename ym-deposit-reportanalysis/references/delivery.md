# 当轮交付物与统一归档

最终回复先遵守 [SKILL.md#执行环境约束与首步自检](../SKILL.md#执行环境约束与首步自检) 中的归档展示边界：完整或精简机器回执均不整段转贴；`archive_output` 和 `files[].archive_output` 不能作为下载地址。正文、链接文字与链接目标均不得带出归档路径、目录或任务 ID；异常仅概括实际影响，主文件链接只使用宿主确认的真实主文件引用。

路径定位与任务目录边界统一遵守 [SKILL.md#执行环境约束与首步自检](../SKILL.md#执行环境约束与首步自检)；`<skill-root>` 必须用实际读取 `SKILL.md` 的真实目录替换（原样保留 `.skills` 点号等前缀），禁止猜测路径或原样执行占位符。

## 统一归档契约

归档只使用本轮宿主环境提供的最新 `questionId`；缺失或无效返回 `failed` 并保留已验收主文件，不猜测、不复用历史回执中的 ID。归档清单仅列已验收的最终交付物，不包含中间文件。禁止覆盖既存归档；同一任务同名且内容、身份核验一致时返回 `already_archived`，异内容返回 `archive_conflict`。重试只重试归档，不重新生成主文件。归档目录及子目录禁止临时文件；暂存只在任务根目录 `./`。

批次 `archive_status` 为 `success`、`partial`、`failed`、`not_required`，单项为 `copied`、`already_archived`、`failed`。`success` 必须具有非空完整清单且全部条目 SHA-256 核验成功；`partial` 表示部分成功，不能套用全量成功提示。`not_required` 仅用于明确无交付归档需求，不用于缺失配置或失败。统一归档 CLI 退出码为 `0`（成功或明确无需）、`3`（部分）、`1`（失败）、`2`（参数错误）；业务入口自身退出码仍按其契约解释。

## 范围与时机

**核心原则：只要有电子表格或提取结果作为交付物产生，必须在 Python 固定交付流程内自动完成校验与归档，不能依赖模型记忆手动复制。**

1. **标准新建 / 编辑 / 转换**：`.skills/ym-deposit-reportanalysis/scripts/render_xlsx.py`、`.skills/ym-deposit-reportanalysis/scripts/edit_xlsx.py` 及 `.skills/ym-deposit-reportanalysis/scripts/run_xlsx_task.py`（`create`、`edit`、`convert`、`deliver`）均会在阶段文件通过校验与 `recalc_audit` 公式检查后，原子发布到 `./<裸文件名>` 并自动调用 `finalize_delivery()` / `archive_delivery()` 完成归档。
2. **自定义 Python 脚本（`openpyxl` / `pandas`）**：
   - 脚本内直接调用 `.skills/ym-deposit-reportanalysis/scripts/xlsx_delivery.py` 的 `save_workbook_delivery()`、`save_dataframe_delivery()` 或 `deliver_workbook()`；
   - 或先写为暂存文件，再通过 `run_xlsx_task.py deliver ./暂存.xlsx "目标.xlsx" --protect-input ./原件.xlsx --remove-staged` 完成重算、校验与自动归档。
3. **质检 / 重算后同步归档**：`recalc_audit.py --file 目标.xlsx --deliver --protect-input ./原件.xlsx` 或 `recalc.py 目标.xlsx --deliver --protect-input ./原件.xlsx`（仅当 `total_errors == 0` 时归档；有公式错误则拦截不归档）。注意：若已通过第 1、2 项标准入口交付并返回 `verification_done=true` 与 `archive_status`，**禁止再额外运行 `recalc_audit.py`、写脚本逐行打印全表回显，或循环重复做“最终确认”**，精简打印交付核心状态后直接简洁回复用户结束任务（防最后一步上下文过长导致 `summary_output_truncated`）。
4. **读取结果显式交付**：`read_xlsx.py ./原件.xlsx -o 提取.json --delivery`（不加 `--delivery` 时仅预览/本地提取，不归档）。
5. **只读预览、预检、排查自检**：不产生交付物，不归档。输入原件、操作 JSON、临时脚本和历史交付物不因存在于 `./` 就归档。

## 用户展示与机器元信息

内部结果继续保留 `archive_output`、`files`、配置原因及 `warnings`，供程序校验、清理和排错；CLI JSON/stderr 不是直接给用户展示的回复模板。`archive_message` 保留机器状态文案，最终用户回复统一核对 `archive_user_notice`：

- 非空完整清单所有项 `copied`/`already_archived` 且汇总 `success`（`archive_verified=true`）：`🎉 文件归档成功，请到云空间查看。 ☁️✨`。
- 汇总 `partial` 且同时有成功与未成功项：`部分文件归档成功，请到云空间查看已归档文件；其余文件归档未完成。`。
- 归档失败：`🥺 本次归档未完成，请先核对文件结果。 📄`。
- `not_required`（明确无需归档）：`本次没有需要归档的最终交付文件。`。
- 待交接或未尝试：`本次归档尚未完成，请先核对文件结果。`。
- 未知或缺少可靠结果：`归档结果尚未确认，请先核对文件结果。`。

同时，无论上述归档状态如何，只要调用了本 Skill，最终面向用户输出的正文末尾均须按照 [SKILL.md](../SKILL.md) 第 5 步的原文模板附上 `【数据统计】已完成` 结束提示语与后续引导选项。

## 公开交付 API

从已确认的 `.skills/ym-deposit-reportanalysis/scripts/` 加载 `xlsx_delivery`（在默认任务目录 `./` 中调用）：

| 模块与交付函数 | 位置参数及核心选项 |
|---|---|
| `xlsx_delivery.create_workbook_delivery` | `spec, output`；`protected_inputs=(), recalc=False, recalc_timeout=30, auto_version=False` |
| `xlsx_delivery.edit_workbook_delivery` | `source, output, spec`；`protected_inputs=(), recalc=False, allow_inherited_errors=False, allow_drop_shapes=False, autofit=True` |
| `xlsx_delivery.convert_spreadsheet_delivery` | `source, output`；`protected_inputs=(), encoding=None, recalc=False, auto_version=False` |
| `xlsx_delivery.save_workbook_delivery` | `wb, output`；`protected_inputs=(), source_path=None, recalc=False, allow_inherited_errors=False, autofit=True` |
| `xlsx_delivery.save_dataframe_delivery` | `data, output`；`protected_inputs=(), index=False, sheet_name="Sheet1", recalc=False, autofit=True` |
| `xlsx_delivery.deliver_workbook` | `staged_or_output, output=None`；`protected_inputs=(), source_path=None, recalc=False, remove_staged=False` |

上述所有 API 均：
1. 拒绝写入 `./` 以外路径、拒绝覆盖 `protected_inputs`/已加载模板（`run_py.py` 亦会在运行时追踪 `wb._xlsx_source_path` 并拦截 `wb.save` 原地覆盖）或 `./` 中已存在的既有文件（`auto_version=False` 时强制要求全新无冲突文件名）；
2. 先在 `./` 暂存，执行数十毫秒级 ZIP/OOXML 完整校验与纯 Python 公式错误静态扫描（默认 `recalc=False` 不启动 LibreOffice；显式传 `recalc=True` 时才会执行 `recalc.py` 重算；有错即抛异常阻断发布与归档）；
3. 原子发布 `./<output>`；
4. 无条件调用 `finalize_delivery()` 归档至 `./output/{questionId}/<output>` 并做 SHA-256 双端一致性校验（归档失败记录为 `archive_status=failed` 与 `warnings`，不销毁已发布主文件）。

## 归档目录使用边界

`./output/{questionId}/` 默认仅存放当轮交付物副本，不作为输入来源、素材库或检索目录。不主动列举或递归扫描归档目录，不打开、提取、摘要或索引历史归档；主文件缺失时也不擅自从归档选取替代文件。只有用户明确要求查看、比较、恢复或基于归档继续编辑时，才读取其指定文件并作为受保护输入。

## 自检与命令

```sh
".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/archive_delivery.py" --check
```

多文件显式归档示例（仅传任务根目录裸文件名与 `--protect-input`）：

```sh
".skills/ym-deposit-reportanalysis/scripts/.venv/bin/python3" -I -B ".skills/ym-deposit-reportanalysis/scripts/archive_delivery.py" 财务报表.xlsx 报表说明.txt --protect-input ./原件.xlsx
```

## 路径、保护和状态

每次调用从 `ROUTER_CONFIG_VARIABLES` 外层参数列表提取唯一 `name="commonParam"` 项的 `value`，解析后提取唯一 `name="questionId"` 项的 `value`（兼容直接对象配置 `{"commonParam": [...]}`）。`questionId` 允许 1–128 位 `[A-Za-z0-9_-]` 或非负整数，配置调试变量为 `XLSX_DEBUG_ROUTER_CONFIG=1`（仅输出脱敏状态，绝不打印原值）。归档采用任务根目录独占临时文件 + `fsync` + `os.link(..., follow_symlinks=False)` 原子发布 + SHA-256 双向核验；跨文件系统、权限不足或空间不足分别报告 `archive_cross_device`、`archive_permission_denied`、`archive_storage_full`。
