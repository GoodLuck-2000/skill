---
name: ym-deposit-reminder
version: 0.0.34
description: "查询银行“红字网点”每日必办十件事完成情况、个人或机构全体客户经理的精选客户与存款接力棒完成情况，以及定期到期未联系客户名单。当用户询问网点必办十件事或十项任务进展、定期到期需要联系的客户明细、或查询个人及机构下所有客户经理今日精选客户或存款接力棒完成情况时使用。"
---

# 网点必办十件事与存款触客查询 (`ym-deposit-reminder`)

## 执行约束与环境准备

1. **路径说明**：本 Skill 默认目录通常为 `.skills/ym-deposit-reminder`（若宿主实际读取本 `SKILL.md` 位于其他目录，直接替换为该真实父目录；**严禁把未替换的 `<...>` 占位符写进实际命令**）。
2. **Python 解释器（一步查实、严禁 `pip`）**：容器内部分镜像仅含 `.skills/ym-deposit-reminder/scripts/.venv/bin/python3`（或 `.venv/bin/python`），或直接使用容器预装的 `python3`（内置脚本均已集成 `_bootstrap.ensure_venv()` 自动切换；若 `.venv` 缺少 `requests` 而容器 `python3` 已预装，脚本会自动留在可用的 `python3`）。**禁止翻找 `/opt/python/...` 或执行 `pip`/`pip3`**（无 PyPI 网络）。执行脚本时若 `.venv` 解释器不存在，直接换为 `python3`（保留 `-B`，禁用 `__pycache__`；严禁加 `-I` 屏蔽用户级包目录）。
3. **运行依赖与 Fail-Fast**：脚本依赖 `requests==2.34.2`（见 `requirements.txt`）。若脚本返回 `DEPENDENCY_ERROR`、`ModuleNotFoundError` 或解释器不可用，立即停止执行并直接向用户报告环境不可用及报错信息；**严禁自写替代脚本**。
4. **必须实调接口（禁手工拼数字、禁回退样例）**：每次询问都**必须实际执行一次** `.skills/ym-deposit-reminder/scripts/task_evaluator.py` 获取后端实时响应。**严禁**不执行脚本就直接回复，**严禁**手工拆分调用 `api_caller.py` 或读取 `references/apis/*.json` 照抄任何示例数值/状态串；若脚本退出码非 0 或环境失败，直接停止并报告。
5. **严格原样输出**：`scripts/task_evaluator.py` 的标准输出（`stdout`）即为最终回复的全部内容。拿到结果后必须**逐字原样输出**，严禁添加开场白、总结性句子、分析建议或 Markdown 代码块围栏（```` ``` ````）。

## 使用步骤

### 第 1 步：归类用户提问意图

先结合用户自然语言提问确定 `--intent`（支持近义问法，核心区分“个人查询”还是“某机构/所有客户经理查询”）：

| `--intent` 取值 | 触发语义与对应预设问题 | 适用范围 |
| :--- | :--- | :--- |
| `ten_tasks` | 查询今日网点必办十件事完成情况（“必办十件事”“十项任务做完没”） | 网点主任 |
| `deposit_relay_uncontacted` | 我今天有哪些定期到期客户需要联系（“未联系客户名单”“今天要回访谁”） | 主任、客户经理通用 |
| `personal_featured` | 帮我查询今日精选客户完成情况（仅询问个人精选客户/精选线索） | 主任、客户经理通用 |
| `personal_deposit_relay` | 帮我查询今日存款接力棒完成情况（仅询问个人存款接力棒完成数与到期金额） | 主任、客户经理通用 |
| `org_featured` | 帮我查询 xx 机构下今日所有客户经理的精选客户完成情况 | 网点主任 |
| `org_deposit_relay` | 帮我查询 xx 机构下今日所有客户经理的存款接力棒完成情况 | 网点主任 |
| `personal_summary` / `org_summary` | 用户一句话同时询问“精选客户和存款接力棒”个人或机构两项完成情况 | 对应个人 / 机构 |
| `auto` | 提问过于宽泛、无法归入以上类别时使用（脚本按角色自动兜底） | 自动兜底 |

### 第 2 步：运行实时判定脚本并原样输出 `stdout`

```bash
PY_BIN=".skills/ym-deposit-reminder/scripts/.venv/bin/python3"; [ -x "$PY_BIN" ] || PY_BIN=".skills/ym-deposit-reminder/scripts/.venv/bin/python"; [ -x "$PY_BIN" ] || PY_BIN="python3"
"$PY_BIN" -B ".skills/ym-deposit-reminder/scripts/task_evaluator.py" --question "<用户原始提问>" --intent "<意图枚举>"
```

脚本内部自动从 `ROUTER_CONFIG_VARIABLES` 提取 `questionId`、`usap` 与 `eimoOrgNo`，向后端发起真实接口请求并判定输出（网点主任查询十件事时先查库，仅首次为空再采数落库；若客户经理误问机构级或十件事问题，脚本会直接返回无权限提示）。

## 输出格式说明（示例数值仅作占位示意，实际必须以第 2 步脚本真实 `stdout` 为准）

**场景 1：网点主任询问“查询今日网点必办十件事完成情况”（或“必办十件事”）**
- 命令：`"$PY_BIN" -B ".skills/ym-deposit-reminder/scripts/task_evaluator.py" --question "必办十件事" --intent ten_tasks`
- 回复模板（原样输出 `stdout`，含数组标签与真实完成统计提示）：
```text
<result><depositForm>[x1,x2,...,x10]</depositForm></result>

【触客提示】已完成。
当前十件事状态为：已完成 <X> 项、未完成 <Y> 项。

下一步可选：

- 发送 “汇总今日完成情况”
```

**场景 2：网点主任或客户经理询问“我今天有哪些定期到期客户需要联系”**
- 命令：`"$PY_BIN" -B ".skills/ym-deposit-reminder/scripts/task_evaluator.py" --question "我今天有哪些定期到期客户需要联系" --intent deposit_relay_uncontacted`
- 回复模板（原样输出 `stdout`）：`<result><depositRelayForm>[{"crbalLvl": "<等级>", "custName": "<客户姓名>"}]</depositRelayForm></result>`

**场景 3：网点主任或客户经理询问“帮我查询今日精选客户完成情况”**
- 命令：`"$PY_BIN" -B ".skills/ym-deposit-reminder/scripts/task_evaluator.py" --question "帮我查询今日精选客户完成情况" --intent personal_featured`
- 回复模板（原样输出 `stdout`，不含角色）：`您今日总精选客户任务数为<allCount>，已联系精选客户任务数为<contactCount>`

**场景 4：网点主任或客户经理询问“帮我查询今日存款接力棒完成情况”**
- 命令：`"$PY_BIN" -B ".skills/ym-deposit-reminder/scripts/task_evaluator.py" --question "帮我查询今日存款接力棒完成情况" --intent personal_deposit_relay`
- 回复模板（原样输出 `stdout`，不含角色）：`您今日到期已联系线索数为<num>，到期金额汇总为<totalCrbal>万元`

**场景 5：网点主任询问“帮我查询xx机构下今日所有客户经理的精选客户完成情况”**
- 命令：`"$PY_BIN" -B ".skills/ym-deposit-reminder/scripts/task_evaluator.py" --question "帮我查询xx机构下今日所有客户经理的精选客户完成情况" --intent org_featured`
- 回复模板（原样输出 `stdout`，不含角色）：`您所在机构今日总精选客户任务数为<allCount>，已联系精选客户任务数为<contactCount>`

**场景 6：网点主任询问“帮我查询xx机构下今日所有客户经理的存款接力棒完成情况”**
- 命令：`"$PY_BIN" -B ".skills/ym-deposit-reminder/scripts/task_evaluator.py" --question "帮我查询xx机构下今日所有客户经理的存款接力棒完成情况" --intent org_deposit_relay`
- 回复模板（原样输出 `stdout`，不含角色）：`您所在机构今日到期已联系线索数为<num>，到期金额汇总为<totalCrbal>万元`

**场景 7：员工号或机构号异常**
- `resCode=3200` 且 `resMessage="错误的员工号"`（原样输出 `stdout`）：`您当前角色无法查询相关内容，请联系对应角色人员使用`
- `resCode=3200` 且 `resMessage="找不到eimo机构号对应dcrm机构号！"`（原样输出 `stdout`）：`机构信息有误，请稍后重试`
- 其他 `resCode=3200` 或参数缺失（原样输出 `stdout`）：`员工或机构信息有误，请稍后重试。`

**场景 8：客户经理越权询问机构级统计或网点必办十件事**
- 回复（原样输出 `stdout`）：`您当前角色无法查询相关内容，请联系对应角色人员使用。`

**场景 9：探测接口或单查询分支接口网络/服务不可用**
- 回复（原样输出 `stdout`）：`暂时无法获取触客数据，请稍后重试`

## 补充资源

- 接口契约与环境变量说明见 [references/api_spec.md](references/api_spec.md)，多环境域名配置见 [references/api_envs.json](references/api_envs.json)（仅配置多环境或排查接口异常时按需查阅，正常运行时无需加载）。
