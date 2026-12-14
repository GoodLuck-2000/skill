# 网点每日必办十件事·触客提示 Skill (`ym-deposit-reminder`)

> 当前版本：`0.0.34` *(研发维护文档，不随最终部署包打入 Skill)*  
> 本工程实现了**宿主运行时参数提取**、**通用 HTTP 调用能力**、**多环境服务分组配置**、**英文 `api_id` 单接口 JSON 规范**与**【判断角色 → 匹配预设问题 → 调用对应接口】**业务规则的分层解耦。

---

## 一、 目录结构

```text
ym-deposit-reminder/
├── SKILL.md                           # 主调度指令（标准 Skill 格式：触发描述 + 执行约束 + --intent 分类 + 示例）
├── README.md                          # 本文档：完整业务逻辑梳理、架构说明与研发测试/迁移指南
├── requirements.txt                   # 运行依赖清单（requests==2.34.2，缺失触发 DEPENDENCY_ERROR）
├── references/
│   ├── api_envs.json                  # 多环境（test/prod）服务分组根域名与公共请求头（common_headers）
│   ├── api_spec.md                    # 接口契约规范与 12 个模块接口字段说明
│   └── apis/                          # 单接口独立 JSON 规范（纯英文 api_id，共 12 个）
│       ├── db_org_daily_task_query.json            # [elyms] YUPS-十件事完成情况查询接口 (/api/skill/deposit/remind/query)
│       ├── db_org_daily_task_save.json             # [elyms] YUPS-十件事完成情况新增接口 (/api/skill/deposit/remind/add)
│       ├── dcrm_org_featured_task_count.json       # [elyms] DCRM-精选客户-机构级-已联系客户任务数 (ZHDCRMXX7182168734)
│       ├── dcrm_org_featured_manager_stats.json    # [elyms] DCRM-精选客户-机构级-客户经理每人已联系 (ZHDCRMXX2127667362)
│       ├── dcrm_org_deposit_relay.json             # [elyms] DCRM-存款接力棒-机构级 (ZHDCRMXX2659922844)
│       ├── dcrm_org_deposit_relay_plan.json        # [elyms] DCRM-存款接力棒指定时间窗口做方案 (ZHDCRMXX6504583052)
│       ├── dcrm_mgr_featured_task_count.json       # [elyms] DCRM-精选客户-个人级-已联系任务数 (ZHDCRMXX9804572076)
│       ├── dcrm_mgr_deposit_relay.json             # [elyms] DCRM-存款接力棒-个人级 (ZHDCRMXX9538096809)
│       ├── dcrm_mgr_deposit_relay_uncontacted.json # [elyms] DCRM-存款接力棒-未联系客户详情 (ZHDCRMXX1970371710)
│       ├── yups_org_asset_allocation_usage.json    # [elyms] YM-资产配置使用次数查询-机构级 (queryAssetAllocationWeek)
│       ├── yups_org_smart_account_usage.json       # [elyms] YM-智能客户辅助使用次数查询-机构级 (queryTodoScheduleDay)
│       └── dcrm_ym_org_ai_coach_usage.json         # [yms]   DCRM-YM-智能体陪练使用次数查询 (countTrainByOrg)
└── scripts/
    ├── _bootstrap.py                  # 【运行引导层】自动切换 .venv（缺少 requests 时智能回退当前 python3）
    ├── router_config.py               # 【宿主参数层】解析 ROUTER_CONFIG_VARIABLES (questionId / usap / eimoOrgNo)
    ├── api_caller.py                  # 【通用请求层】零业务逻辑 HTTP CLI（多环境解析 / 重试 / 大响应落盘）
    └── task_evaluator.py              # 【业务规则层】角色探测 → 问题匹配 → 接口分流与话术生成
```

---

## 二、 核心业务逻辑全流程梳理（判断角色 → 判断是否命中预设问题 → 调用对应接口）

`scripts/task_evaluator.py` 执行完整调度链路如下：

```text
┌──────────────────────────────────────────────────────────────────────────────────────────┐
│ 0. 读取运行时参数 (router_config.py)                                                     │
│    CLI (--org-id/--staff-id/--params) > ROUTER_CONFIG_VARIABLES                             │
│    提取 questionId、usap(→ idUsap/usap/staffId)、eimoOrgNo(→ codEimoOrg/eimoOrgNo/orgId) │
│    * idUsap 或 codEimoOrg 为空 -> 直接输出：员工或机构信息有误，请稍后重试。              │
└────────────────────────────────────────────┬─────────────────────────────────────────────┘
                                             ▼
┌──────────────────────────────────────────────────────────────────────────────────────────┐
│ 1. 判断角色（唯一探测入口：精选线索机构级接口 ZHDCRMXX7182168734）                        │
│    ├─ resCode="0"                                    -> 网点主任                         │
│    ├─ resCode=3200 且 resMessage="当前用户非营销人角色" -> 客户经理                        │
│    ├─ resCode=3200 且 "错误的员工号"                   -> 您当前角色无法查询相关内容，请联系对应角色人员使用 │
│    ├─ resCode=3200 且 "找不到eimo机构号对应dcrm机构号！" -> 机构信息有误，请稍后重试         │
│    ├─ 其他 resCode=3200                               -> 输出：员工或机构信息有误，请稍后重试。 │
│    └─ 无业务码且接口不可用                            -> 输出：暂时无法获取触客数据...    │
└──────────────────────────┬────────────────────────────────────────┬──────────────────────┘
                           │                                        │
                           ▼ 【网点主任 (6 类预设问题)】            ▼ 【客户经理 (3 类预设问题)】
┌──────────────────────────────────────────────────────────┐  ┌────────────────────────────────────────────┐
│ 1) 查询今日网点必办十件事完成情况                        │  │ 1) 我今天有哪些定期到期客户需要联系        │
│    └─ 保持原十件事逻辑：先查 db_org_daily_task_query；   │  │    └─ 调 ZHDCRMXX1970371710                │
│       命中直接返回；仅首次为空时采数并调 save 接口落库   │  │    └─ 返回：<result><depositRelayForm>...  │
│    └─ 返回：<result><depositForm>[x1,...,x10]</...>      │  │                                            │
│                                                          │  │ 2) 帮我查询今日精选客户完成情况            │
│ 2) 我今天有哪些定期到期客户需要联系                      │  │    └─ 调 ZHDCRMXX9804572076                │
│    └─ 调 ZHDCRMXX1970371710                              │  │    └─ 返回：您今日总精选客户任务数为x，    │
│    └─ 返回：<result><depositRelayForm>[...]</...>        │  │            已联系精选客户任务数为x         │
│                                                          │  │                                            │
│ 3) 帮我查询今日精选客户完成情况                          │  │ 3) 帮我查询今日存款接力棒完成情况          │
│    └─ 调 ZHDCRMXX9804572076                              │  │    └─ 调 ZHDCRMXX9538096809                │
│    └─ 返回：您今日总精选客户任务数为x，已联系精选客户任务数为x │ │    └─ 返回：您今日到期已联系线索数为x，    │
│                                                          │  │            到期金额汇总为x万元           │
│ 4) 帮我查询今日存款接力棒完成情况                        │  │                                            │
│    └─ 调 ZHDCRMXX9538096809                              │  │ * 注：客户经理误问机构级或十件事时，     │
│    └─ 返回：您今日到期已联系线索数为x，到期金额汇总为x万元│  │   返回：您当前角色无法查询相关内容，     │
│                                                          │  │   请联系对应角色人员使用。             │
│ 5) 帮我查询xx机构下今日所有客户经理的精选客户完成情况    │  └────────────────────────────────────────────┘
│    └─ 直接复用探测接口 ZHDCRMXX7182168734 返回结果       │
│    └─ 返回：您所在机构今日总精选客户任务数为x，          │
│            已联系精选客户任务数为x                       │
│                                                          │
│ 6) 帮我查询xx机构下今日所有客户经理的存款接力棒完成情况  │
│    └─ 调 ZHDCRMXX2659922844                              │
│    └─ 返回：您所在机构今日到期已联系线索数为x，          │
│            到期金额汇总为x万元                           │
└──────────────────────────────────────────────────────────┘
```

### 【角色 × 预设问题】对照表（另兼容两项合问 `personal_summary` / `org_summary` 与 `auto`）

| 识别角色 | 预设问题（支持近义模糊匹配） | `--intent` | 调用接口（`api_id` / 交易码） | 最终返回内容（无额外总结、不带角色字段） |
| :--- | :--- | :--- | :--- | :--- |
| **网点主任** | 查询今日网点必办十件事完成情况 *(或宽泛 `auto`)* | `ten_tasks` | `db_org_daily_task_query` → 首次空则采 1~10 项机构级接口 → `db_org_daily_task_save` | `<result><depositForm>[x1,...,x10]</depositForm></result>` + `【触客提示】已完成` 统计及下一步提示 |
| **网点主任** | 我今天有哪些定期到期客户需要联系 | `deposit_relay_uncontacted` | `dcrm_mgr_deposit_relay_uncontacted` (`ZHDCRMXX1970371710`) | `<result><depositRelayForm>[...]</depositRelayForm></result>` |
| **网点主任** | 帮我查询今日精选客户完成情况 | `personal_featured` | `dcrm_mgr_featured_task_count` (`ZHDCRMXX9804572076`) | `您今日总精选客户任务数为{allCount}，已联系精选客户任务数为{contactCount}` |
| **网点主任** | 帮我查询今日存款接力棒完成情况 | `personal_deposit_relay` | `dcrm_mgr_deposit_relay` (`ZHDCRMXX9538096809`) | `您今日到期已联系线索数为{num}，到期金额汇总为{totalCrbal}万元` |
| **网点主任** | 帮我查询xx机构下今日所有客户经理的精选客户完成情况 | `org_featured` | 复用探测接口 `dcrm_org_featured_task_count` (`ZHDCRMXX7182168734`) | `您所在机构今日总精选客户任务数为{allCount}，已联系精选客户任务数为{contactCount}` |
| **网点主任** | 帮我查询xx机构下今日所有客户经理的存款接力棒完成情况 | `org_deposit_relay` | `dcrm_org_deposit_relay` (`ZHDCRMXX2659922844`) | `您所在机构今日到期已联系线索数为{num}，到期金额汇总为{totalCrbal}万元` |
| **客户经理** | 我今天有哪些定期到期客户需要联系 | `deposit_relay_uncontacted` | `dcrm_mgr_deposit_relay_uncontacted` (`ZHDCRMXX1970371710`) | `<result><depositRelayForm>[...]</depositRelayForm></result>` |
| **客户经理** | 帮我查询今日精选客户完成情况 | `personal_featured` | `dcrm_mgr_featured_task_count` (`ZHDCRMXX9804572076`) | `您今日总精选客户任务数为{allCount}，已联系精选客户任务数为{contactCount}` |
| **客户经理** | 帮我查询今日存款接力棒完成情况 | `personal_deposit_relay` | `dcrm_mgr_deposit_relay` (`ZHDCRMXX9538096809`) | `您今日到期已联系线索数为{num}，到期金额汇总为{totalCrbal}万元` |
| **客户经理** | 误问机构级或十件事（`org_*` / `ten_tasks`） | `permission_denied` | 不越权调用机构接口 | `您当前角色无法查询相关内容，请联系对应角色人员使用。` |
| **网点主任 / 客户经理** | 一句话同时问“精选客户和存款接力棒完成情况” *(含 `auto` 客户经理兜底)* | `personal_summary` / `org_summary` | 对应个人级两接口 / 机构级两接口 | 上述对应两行标准话术直接拼接输出 |

> 注：`totalCrbal` 为 `null` 或空时统一格式化为 `0万元`；非空数值自动补全 `万元` 后缀（已带单位时保持原样）。

---

## 三、 网点主任·每日必办十件事判定规则（保持不变）

默认最终输出为 10 位数组标签（`0` 代表未完成，`1` 代表已完成）并附带真实完成统计与下一步可选提示：
```text
<result><depositForm>[x1,x2,x3,x4,x5,x6,x7,x8,x9,x10]</depositForm></result>

【触客提示】已完成。
当前十件事状态为：已完成 X 项、未完成 Y 项。

下一步可选：

- 发送 “汇总今日完成情况”
```

| 序号 | 事项名称 | 数据来源（`api_id` / 接口编号） | 判定规则 | 来源标记（`complete_source`） |
| :---: | :--- | :--- | :--- | :---: |
| **1** | 做好厅堂服务，打造客户口碑 | 无（默认完成） | 默认判定完成（`1`） | `1`（默认） |
| **2** | 做好工作安排，振奋团队精神 | 1. `dcrm_org_featured_task_count` (`ZHDCRMXX7182168734`)<br>2. `dcrm_org_featured_manager_stats` (`ZHDCRMXX2127667362`)<br>3. `dcrm_org_deposit_relay` (`ZHDCRMXX2659922844`) | **三者满足任一即完成**（`txtTask` 仅汇总写入第 1、3 个机构汇总接口，第 2 个多条明细接口不写入 `txtTask`）：<br>1. 机构级 `data.contactCount > 0`；<br>2. 经理明细 `data[].contactCount` 任一人 `> 0`；<br>3. 存款接力棒 `data.num > 0` | `2`（接口/`02`） |
| **3** | 及时分析复盘，梳理改进举措 | 无（默认完成） | 默认判定完成（`1`） | `1`（默认） |
| **4** | 组织产品学习，加强场景演练 | `dcrm_ym_org_ai_coach_usage` (`countTrainByOrg`) | `data.cntTrain > 0` | `2`（接口） |
| **5** | 强化专业能力，做好财富服务 | 1. `yups_org_asset_allocation_usage` (`queryAssetAllocationWeek`)<br>2. `dcrm_org_deposit_relay_plan` (`ZHDCRMXX6504583052`) | **二者满足其一即完成**：<br>1. `data.cnt > 0`；<br>2. `data.count > 0` | `2`（接口） |
| **6** | 做好存量维护，落地营销线索 | `yups_org_smart_account_usage` (`queryTodoScheduleDay`) | `data.cnt > 0` | `2`（接口） |
| **7** | 丰富客户标签，及时建立台账 | 无（默认完成） | 默认判定完成（`1`） | `1`（默认） |
| **8** | 积极外拓营销，抓住重点客群 | 无（默认完成） | 默认判定完成（`1`） | `1`（默认） |
| **9** | 立足网点特色，开展客户活动 | 无（默认完成） | 默认判定完成（`1`） | `1`（默认） |
| **10** | 加强全员联动，提升团队产能 | 无（默认完成） | 默认判定完成（`1`） | `1`（默认） |

> **落库与前端补录机制**：仅在首次 `db_org_daily_task_query` 查询为空并完成业务接口采集判定后，本 Skill 才调用 `db_org_daily_task_save` 执行首次落库；后续用户补录由前端界面交互后直接落库（不经过本 Skill），下次再调用本 Skill 时会先查库并直接返回最新结果。

---

## 四、 多环境切换、容错重试与异常机制

### 1. 多环境配置与三层优先级解析
全部接口 JSON（`references/apis/*.json`）只保留 `"service"` 分组名和相对 `"url"` 路径，彻底与测试/生产域名解耦。基础前缀与公共请求头集中在 [references/api_envs.json](references/api_envs.json)（当前默认 `active_env="test"`）：
- `elyms`（11 个接口，含 2 个 YUPS 十件事查询/新增落库接口）：测试前缀 `http://ym-dev.test.abc/elyms-test` ｜ 生产前缀 `http://ym.abc/elyms`
- `yms`（1 个接口，智能陪练）：测试前缀 `http://ym-dev.dcrm.test.abc/yms-test` ｜ 生产前缀 `http://ym.dcrm.abc/yms`

**URL 解析优先级（从高到低）**：
1. 服务级环境变量：`SKILL_API_BASE_URL_<SERVICE>`（如 `SKILL_API_BASE_URL_ELYMS`、`SKILL_API_BASE_URL_YMS`）
2. 批量映射环境变量：`SKILL_API_BASE_URLS`（JSON 对象，如 `'{"elyms":"https://...","yms":"https://..."}'`）
3. 环境配置文件：[references/api_envs.json](references/api_envs.json) 中的 `envs[SKILL_API_ENV 或 active_env][service]`

### 2. 重试、静默降级与熔断保护
- **未配置占位保护**：`task_evaluator.py`（`_is_spec_unconfigured`）会在发请求前用纯标准库检查当前环境地址是否为空；若存在未配置地址的接口则标记 `PLACEHOLDER_UNCONFIGURED` 跳过无效请求，不阻塞其他接口运行。
- **网络重试策略**：
  - `api_caller.py` 对幂等方法配置 `urllib3.Retry`（最多 3 次退避重试，状态码 `429/500/502/503/504`）；
  - `task_evaluator.py` 对查询类 `POST` 在超时（`TIMEOUT`）、网络异常（`REQUEST_ERROR`）或非 `400/401/403/404` 的 HTTP 错误时额外重试 1 次。
- **故障静默降级与统一提示红线**：
  - 除初始角色探测及个人/机构入参校验失败（如 `resCode=3200` 中 `"错误的员工号"` 输出 `您当前角色无法查询相关内容，请联系对应角色人员使用`，`"找不到eimo机构号对应dcrm机构号！"` 输出 `机构信息有误，请稍后重试`，其余 `resCode=3200` 输出 `员工或机构信息有误，请稍后重试。`）外，严禁向用户透传底层 HTTP/网络技术异常；
  - **探测接口或单查询分支**（未联系客户明细、个人/机构精选客户、个人/机构存款接力棒）重试后仍不可用时，统一输出 `暂时无法获取触客数据，请稍后重试`（两项合问仅单项失败时保留成功项、失败项提示无法获取；均失败时输出该统一提示）；
  - **网点必办十件事（`ten_tasks`）** 保持不变：任一采集接口重试后仍报错或未配置时，仅判定该单接口未完成（`0`），不影响其余接口继续调用，同时遵循事项 2、5“任一满足即完成”规则继续判定。
- **依赖缺失熔断**：运行环境缺失 `requests` 时返回 `DEPENDENCY_ERROR`，触发 Fail-Fast 停止。
- **大响应落盘**：`api_caller.py` 响应超过 `3000` 字符自动写入 `./output/api_response.json` 并返回 `saved_to` 摘要，`task_evaluator.py` 自动从 `saved_to` 读取解析，防止大模型上下文溢出。

---

## 五、 常用运行与真实接口调试命令

```bash
PY="<skill-root>/scripts/.venv/bin/python3"; [ -x "$PY" ] || PY="<skill-root>/scripts/.venv/bin/python"; [ -x "$PY" ] || PY="python3"

# 1. 查看全部 12 个接口清单与当前环境解析 URL
"$PY" -B "<skill-root>/scripts/api_caller.py" --list-apis

# 2. 查看从 ROUTER_CONFIG_VARIABLES 提取出的运行时参数
"$PY" -B "<skill-root>/scripts/router_config.py"

# 3. 真实调用全分支演练（依赖宿主 ROUTER_CONFIG_VARIABLES，或用 --params 手动传真实工号/机构号）
"$PY" -B "<skill-root>/scripts/task_evaluator.py" --params '{"usap":"<真实usap>","eimoOrgNo":"<真实eimoOrgNo>"}' --question "查询今日网点必办十件事完成情况"
"$PY" -B "<skill-root>/scripts/task_evaluator.py" --params '{"usap":"<真实usap>","eimoOrgNo":"<真实eimoOrgNo>"}' --question "我今天有哪些定期到期客户需要联系"
"$PY" -B "<skill-root>/scripts/task_evaluator.py" --params '{"usap":"<真实usap>","eimoOrgNo":"<真实eimoOrgNo>"}' --question "帮我查询今日精选客户完成情况"
"$PY" -B "<skill-root>/scripts/task_evaluator.py" --params '{"usap":"<真实usap>","eimoOrgNo":"<真实eimoOrgNo>"}' --question "帮我查询今日存款接力棒完成情况"
"$PY" -B "<skill-root>/scripts/task_evaluator.py" --params '{"usap":"<真实usap>","eimoOrgNo":"<真实eimoOrgNo>"}' --question "帮我查询xx机构下今日所有客户经理的精选客户完成情况"
"$PY" -B "<skill-root>/scripts/task_evaluator.py" --params '{"usap":"<真实usap>","eimoOrgNo":"<真实eimoOrgNo>"}' --question "帮我查询xx机构下今日所有客户经理的存款接力棒完成情况"
```
