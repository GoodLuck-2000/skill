# 任务清单清理工具

路径定位与任务目录边界统一遵守 `<skill-root>/SKILL.md#执行环境约束与首步自检`。

## 自动任务入口（无需手动清理）

使用 `<skill-root>/scripts/run_xlsx_task.py` 的 `create`、`edit`、`convert` 时，runner 会在 `./` 自动创建独占 `xlsx-<mode>-<hex>.cleanup.json` 与 `.spec.json`，并在成功交付与归档（或失败回滚）后自动调用 `seal_cleanup`、`cleanup_task` 与 `retire_cleanup_manifest` 删除所有登记中间项及清单本身。

- 退出 `0` 且 `cleanup_complete=true`、`manifest_removed=true`：全部中间项已清理。
- 退出 `3`（`task_status=cleanup_incomplete`）：主文件已验收保留，清理存在残留；读取 `cleanup` 诊断并处理具体残留项，**不重跑生成**。
- 中断恢复：使用 `"<python>" -I -B "<skill-root>/scripts/run_xlsx_task.py" resume <manifest>`。

## 自定义 Python 脚本的三阶段显式清理

当自行编写中间构建脚本（如 `build_model.py`）和暂存工作簿（如 `stage.xlsx`）时，在创建中间文件之前先登记：

1. **创建前登记 (`plan`)**：
```python
execute(command="\"<python>\" -I -S -B \"<skill-root>/scripts/cleanup_task.py\" plan xlsx-work.cleanup.json --file build_model.py --file stage.xlsx --protect ./原件.xlsx --deliverable 财务模型.xlsx")
```
2. **交付并归档 (`deliver --manifest`)**：
直接传入 `--manifest xlsx-work.cleanup.json`，`run_xlsx_task.py deliver` 会在重算、校验、原子发布并强制归档完成后自动执行 `seal` 与 `clean`：
```python
execute(command="\"<python>\" -I -B \"<skill-root>/scripts/run_xlsx_task.py\" deliver ./stage.xlsx \"财务模型.xlsx\" --protect-input ./原件.xlsx --manifest xlsx-work.cleanup.json --compact-receipt")
```
3. **异常或手动收尾 (`seal` + `clean`)**：
若脚本中途失败，确认进程已退出后依次执行：
```python
execute(command="\"<python>\" -I -S -B \"<skill-root>/scripts/cleanup_task.py\" seal xlsx-work.cleanup.json --outcome failed")
execute(command="\"<python>\" -I -S -B \"<skill-root>/scripts/cleanup_task.py\" clean xlsx-work.cleanup.json")
```

平台限制：清理与锁机制依赖标准 POSIX 目录描述符操作（`O_NOFOLLOW`、`O_DIRECTORY`、`dir_fd`）及 `fcntl` 文件锁；缺失时不降级删除并明确拒绝。
