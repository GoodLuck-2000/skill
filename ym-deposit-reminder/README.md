# 网点每日必办十件事·触客提示 Skill (`ym-deposit-reminder`)

> 当前版本：`0.0.16`  
> 本工程实现了**宿主运行时参数提取**、**通用 HTTP 调用能力**、**多环境服务分组配置**、**英文 `api_id` 单接口 JSON 规范**与**存款触客角色分流业务规则**的分层解耦。

---

## 一、 目录结构

```text
ym-deposit-reminder/
├── SKILL.md                           # 主调度指令（路径定位 + 异常熔断 + 业务红线 + 固定输出格式）
├── README.md                          # 本文档：完整业务逻辑梳理、架构说明与运行/迁移指南
├── requirements.txt                   # 运行依赖清单（仅 requests>=2.31.0，缺失触发 DEPENDENCY_ERROR）
├── references/
│   ├── api_envs.json                  # 多环境（test/prod）服务分组根域名与公共请求头（common_headers）
│   ├── api_spec.md                    # 接口契约规范与 13 个模块接口字段说明
│   └── apis/                          # 单接口独立 JSON 规范（纯英文 api_id，共 13 个）
│       ├── db_org_daily_task_query.json            # [db]    网点每日必办十件事-数据库查询接口（暂定占位）
│       ├── db_org_daily_task_save.json             # [db]    网点每日必办十件事-数据库存储落库接口（暂定占位）
│       ├── dcrm_org_featured_task_count.json       # [elyms] DCRM-精选客户-机构级-已联系客户任务数 (ZHDCRMXX7182168734)
│       ├── dcrm_org_featured_manager_stats.json    # [elyms] DCRM-精选客户-机构级-客户经理每人已联系 (ZHDCRMXX2127667362)
│       ├── dcrm_org_deposit_relay.json             # [elyms] DCRM-存款接力棒-机构级 (ZHDCRMXX2659922844)
│       ├── dcrm_org_deposit_relay_plan.json        # [elyms] DCRM-存款接力棒指定时间窗口做方案 (ZHDCRMXX6504583052)
│       ├── dcrm_mgr_featured_task_count.json       # [elyms] DCRM-精选客户-客户经理级-已联系任务数 (ZHDCRMXX9804572076)
│       ├── dcrm_mgr_deposit_relay.json             # [elyms] DCRM-存款接力棒-客户经理级 (ZHDCRMXX9538096809)
│       ├── dcrm_mgr_deposit_relay_uncontacted.json # [elyms] DCRM-存款接力棒-客户经理级未联系客户详情 (ZHDCRMXX1970371710)
│       ├── yups_org_asset_allocation_usage.json    # [elyms] YM-资产配置使用次数查询-机构级 (queryAssetAllocationWeek)
│       ├── yups_org_smart_account_usage.json       # [elyms] YM-智能客户辅助使用次数查询-机构级 (queryTodoScheduleDay)
│       ├── dcrm_ym_org_ai_coach_usage.json         # [yms]   DCRM-YM-智能体陪练使用次数查询 (countTrainByOrg)
│       └── mtp_org_outreach_checkin.json           # [mtp]   MTP-外拓打卡记录查询接口（暂定占位）
└── scripts/
    ├── router_config.py               # 【宿主参数层】解析 ROUTER_CONFIG_VARIABLES (questionId / usap / eimoOrgNo)
    ├── api_caller.py                  # 【通用请求层】零业务逻辑 HTTP CLI（多环境解析 / 重试 / 大响应落盘）
    └── task_evaluator.py              # 【业务规则层】角色分流、意图识别、十件事判定、数据库先查后落库、格式化输出
```

---

## 二、 核心业务逻辑全流程梳理

`scripts/task_evaluator.py` 串联了从**参数读取 → 意图识别 → 初始角色探测 → 角色分支处理 → 数据库读写/业务聚合 → 固定结果输出**的完整闭环：

```mermaid
flowchart TD
    A["1. 提取参数 (router_config.py)<br/>CLI参数 > ROUTER_CONFIG_VARIABLES > Mock默认值<br/>questionId / usap→idUsap / eimoOrgNo→codEimoOrg"] --> B{"非Mock下 idUsap 与<br/>codEimoOrg 是否均非空?"}
    B -->|否| ERR0["直接拦截终止<br/>输出: 上送用户信息有误，请重试"]
    B -->|是| C["2. 识别提问意图 (--question / --intent)<br/>定期到期未联系详情 / 精选与接力棒汇总 / 十件事"]
    C --> D["3. 初始角色探测 (唯一入口)<br/>调用 dcrm_org_featured_task_count (ZHDCRMXX7182168734)"]

    D --> E{"_classify_featured_probe_role<br/>检查 resCode 与 resMessage"}

    E -->|"resCode!=成功且含 '非营销人角色'"| MGR{"判定角色: 客户经理<br/>按提问意图二选一"}
    MGR -->|"意图: deposit_relay_uncontacted<br/>(我今天有哪些定期到期客户需要联系)"| M1["调 dcrm_mgr_deposit_relay_uncontacted<br/>(ZHDCRMXX1970371710, current=1, size=200)<br/>仅输出 &lt;result&gt;&lt;depositRelayForm&gt;[...]&lt;/depositRelayForm&gt;&lt;/result&gt;"]
    MGR -->|"意图: manager_summary / 默认<br/>(查询精选客户、存款接力棒完成情况)"| M2["调 dcrm_mgr_featured_task_count (ZHDCRMXX9804572076)<br/>+ dcrm_mgr_deposit_relay (ZHDCRMXX9538096809)<br/>输出客户经理两项汇总 Markdown 文案"]

    E -->|"其他非成功 resCode<br/>(如 错误的员工号 / 找不到eimo机构号对应dcrm机构号)"| ERR1["直接终止后续流程<br/>输出: 上送用户信息有误，请重试"]
    E -->|"无业务码且请求失败"| ERR2["探测不可用<br/>输出: 暂时无法获取触客数据，请稍后重试"]

    E -->|"resCode='0'/成功<br/>(网点主任)"| DBQ["4. 每次均先调数据库查询接口<br/>db_org_daily_task_query<br/>检查今日十件事是否已有记录"]
    DBQ --> HIT{"今日是否已有<br/>完整10项记录?"}
    HIT -->|"是（前端补录已直接入库，<br/>不再调业务接口或写库）"| OUT["5. 直接按库内记录输出固定格式<br/>&lt;result&gt;&lt;depositForm&gt;[x1,...,x10]&lt;/depositForm&gt;&lt;/result&gt;"]
    HIT -->|"否（仅首次查询为空时触发）"| T2{"6. 事项2短路复核:<br/>ZHDCRMXX7182168734<br/>contactCount &gt; 0 ?"}

    T2 -->|是| OTHER["跳过经理明细与接力棒机构接口<br/>继续调事项 4 / 5 / 6 / 8 接口"]
    T2 -->|否| T2B["继调 dcrm_org_featured_manager_stats<br/>(ZHDCRMXX2127667362) 查是否任一经理 &gt; 0"]
    T2B -->|仍均<=0| T2C["兜底调 dcrm_org_deposit_relay<br/>(ZHDCRMXX2659922844) 查 num &gt; 0"] --> OTHER
    T2B -->|任一人>0| OTHER

    OTHER --> EVAL["7. 聚合判定1~10项<br/>事项 1/3/7/9/10 默认为1"]
    EVAL --> DBS["8. 调数据库存储接口<br/>db_org_daily_task_save 首次落库"] --> OUT
```

### 1. 运行时参数获取与校验（`router_config.py` + `task_evaluator.py`）
- **多源读取**：从环境变量 `ROUTER_CONFIG_VARIABLES`（兼容 `CONFIG_VARIABLES` / `config_variables`）解析外层键值对与 `commonParam` 同级/内部参数。
- **参数优先级**：命令行显式入参（`--org-id`、`--staff-id`、`--params`） > `ROUTER_CONFIG_VARIABLES` 提取值 > 仅 `--mock` 模式允许的占位默认值（`orgId="0088"`、`staffId="10086"`）。
- **核心参数映射**：
  - `questionId` → 上下文 `questionId`（与归档共用同级来源）
  - `usap` → 自动注入请求参数 `idUsap`、`usap`、`staffId`
  - `eimoOrgNo` → 自动注入请求参数 `codEimoOrg`、`eimoOrgNo`、`orgId`
- **强校验拦截**：真实调用（非 `--mock`）下，只要 `idUsap` 或 `codEimoOrg` 为空，立即返回 `上送用户信息有误，请重试`，杜绝拿接口文档中的示例工号/机构号误发请求。

### 2. 问题意图识别规则（`detect_user_intent`）
除显式指定 `--intent`（`ten_tasks` / `deposit_relay_uncontacted` / `manager_summary`）外，按 `--question` 文本关键词自动判定：
1. 含 `定期到期`、`需要联系`、`未联系`、`待联系`、`客户详情`、`客户明细`、`有哪些` 且不含 `十件事` → **`deposit_relay_uncontacted`**
2. 含 `十件事`、`必办` → **`ten_tasks`**
3. 含 `精选`、`接力棒`、`完成情况` → **`manager_summary`**
4. 其他默认 → **`auto`**

### 3. 初始角色探测与三路分流
流程固定**第一步**调用精选客户机构级接口 `dcrm_org_featured_task_count`（`ZHDCRMXX7182168734`）：
- **网点主任**（`resCode` 为 `"0"`/`0` 等成功码）：
  - **每次必先查库**：首先调用 `db_org_daily_task_query` 查询当天数据库记录。只要查到非空完整记录，就直接按库内数据生成 `<result><depositForm>[...]</depositForm></result>` 返回，不再重算业务接口、也不再调存储接口；
  - **仅首次查库为空时才落库**：只有首次查询数据库为空时，才按业务接口采集判定 1~10 项并调用一次 `db_org_daily_task_save` 落库；
  - **前端补录闭环**：网点后续手工补录不通过本 Skill，由前端页面交互后直接更新落库；下次再调本 Skill 时先查数据库即可拿到补录后的最新状态。
- **客户经理**（`resCode != 0` 如 `3200`，且 `resMessage` 包含 `"非营销人角色"`）：**不查询网点十件事数据库**，按提问意图分流执行个人级接口：
  - **定期到期未联系详情**（`deposit_relay_uncontacted`）：调用 `dcrm_mgr_deposit_relay_uncontacted`（`ZHDCRMXX1970371710`，`current="1"`, `size="200"`），提取 `crbalLvl`（兼容 `crbballLv` 等字段）与 `custName`，严格仅输出 `<result><depositRelayForm>[...]</depositRelayForm></result>`。
  - **两项完成情况汇总**（`manager_summary` / 默认）：调用 `dcrm_mgr_featured_task_count`（`ZHDCRMXX9804572076`）与 `dcrm_mgr_deposit_relay`（`ZHDCRMXX9538096809`），输出精选线索（`allCount`/`contactCount`）与存款接力棒（`num`/`totalCrbal`）两项进展汇总文案。
- **信息有误**（其他 `resCode=3200`，如 `"错误的员工号"`、`"找不到eimo机构号对应dcrm机构号"`；客户经理子接口返回同理）：直接终止流程，输出 `上送用户信息有误，请重试`。

---

## 三、 网点主任·每日必办十件事判定规则

默认最终输出严格为 10 位数组标签（`0` 代表未完成，`1` 代表已完成，无任何总结性文字）：
```text
<result><depositForm>[x1,x2,x3,x4,x5,x6,x7,x8,x9,x10]</depositForm></result>
```

| 序号 | 事项名称 | 数据来源（`api_id` / 接口编号） | 判定规则 | 来源标记（`complete_source`） |
| :---: | :--- | :--- | :--- | :---: |
| **1** | 做好厅堂服务，打造客户口碑 | 无（默认完成） | 默认判定完成（`1`） | `1`（默认） |
| **2** | 做好工作安排，振奋团队精神 | 1. `dcrm_org_featured_task_count` (`ZHDCRMXX7182168734`)<br>2. `dcrm_org_featured_manager_stats` (`ZHDCRMXX2127667362`)<br>3. `dcrm_org_deposit_relay` (`ZHDCRMXX2659922844`) | **三者满足任一即完成（短路依次核对）**：<br>1. 机构级 `data.contactCount > 0`；<br>2. 若 `<= 0`，查经理明细 `data[].contactCount` 任一人 `> 0`；<br>3. 若仍均 `<= 0`，查存款接力棒 `data.num > 0` | `2`（接口） |
| **3** | 及时分析复盘，梳理改进举措 | 无（默认完成） | 默认判定完成（`1`） | `1`（默认） |
| **4** | 组织产品学习，加强场景演练 | `dcrm_ym_org_ai_coach_usage` (`countTrainByOrg`) | `data.cntTrain > 0` | `2`（接口） |
| **5** | 强化专业能力，做好财富服务 | 1. `yups_org_asset_allocation_usage` (`queryAssetAllocationWeek`)<br>2. `dcrm_org_deposit_relay_plan` (`ZHDCRMXX6504583052`) | **二者满足其一即完成**：<br>1. `data.cnt > 0`；<br>2. `data.count > 0` | `2`（接口） |
| **6** | 做好存量维护，落地营销线索 | `yups_org_smart_account_usage` (`queryTodoScheduleDay`) | `data.cnt > 0` | `2`（接口） |
| **7** | 丰富客户标签，及时建立台账 | 无（默认完成） | 默认判定完成（`1`） | `1`（默认） |
| **8** | 积极外拓营销，抓住重点客群 | `mtp_org_outreach_checkin` *(暂定)* | `data.outreachCheckinCount > 0` | `2`（接口） |
| **9** | 立足网点特色，开展客户活动 | 无（默认完成） | 默认判定完成（`1`） | `1`（默认） |
| **10** | 加强全员联动，提升团队产能 | 无（默认完成） | 默认判定完成（`1`） | `1`（默认） |

> **落库与前端补录机制**：仅在首次 `db_org_daily_task_query` 查询为空并完成业务接口采集判定后，本 Skill 才调用 `db_org_daily_task_save` 执行首次落库；后续用户补录由前端界面交互后直接落库（不经过本 Skill），下次再调用本 Skill 时会先查库并直接返回最新结果。

---

## 四、 多环境切换、容错重试与异常机制

### 1. 多环境配置与三层优先级解析
全部接口 JSON（`references/apis/*.json`）只保留 `"service"` 分组名和相对 `"url"` 路径，彻底与测试/生产域名解耦。基础前缀与公共请求头集中在 [references/api_envs.json](references/api_envs.json)（当前默认 `active_env="test"`）：
- `elyms`（9 个接口）：测试前缀 `http://ym-dev.test.abc/elyms-test`
- `yms`（1 个接口，智能陪练）：测试前缀 `http://ym-dev.dcrm.test.abc/yms-test`
- `mtp`（1 个暂定接口）与 `db`（2 个暂定接口）：当前测试/生产均为空字符串 `""` 占位，`envs.prod` 预留空位

**URL 解析优先级（从高到低）**：
1. 服务级环境变量：`SKILL_API_BASE_URL_<SERVICE>`（如 `SKILL_API_BASE_URL_ELYMS`、`SKILL_API_BASE_URL_YMS`）
2. 批量映射环境变量：`SKILL_API_BASE_URLS`（JSON 对象，如 `'{"elyms":"https://...","yms":"https://..."}'`）
3. 环境配置文件：[references/api_envs.json](references/api_envs.json) 中的 `envs[SKILL_API_ENV 或 active_env][service]`

### 2. 重试、静默降级与熔断保护
- **未配置占位保护**：`task_evaluator.py`（`_is_spec_unconfigured`）会在发请求前用纯标准库检查当前环境地址是否为空；对于尚未提供真实地址的 `db_*` / `mtp_*` 接口，直接标记 `PLACEHOLDER_UNCONFIGURED` 跳过网络请求，不阻塞已定稿接口运行。
- **网络重试策略**：
  - `api_caller.py` 对幂等方法配置 `urllib3.Retry`（最多 3 次退避重试，状态码 `429/500/502/503/504`）；
  - `task_evaluator.py` 对查询类 `POST` 在超时（`TIMEOUT`）、网络异常（`REQUEST_ERROR`）或非 `400/401/403/404` 的 HTTP 错误时额外重试 1 次。
- **故障静默聚合红线**：除初始角色探测（`resCode=3200` 校验失败）外，业务指标接口重试后仍报错或未配置时，**严禁向用户透传技术异常**，直接将该单接口判定为未完成（`0`），同时遵循事项 2、5“任一满足即完成”规则继续判定（只要同一事项下还有其他任一子接口返回 `> 0`，整件事依然判定为 `1`）。
- **依赖缺失熔断**：运行环境缺失 `requests` 时返回 `DEPENDENCY_ERROR`，触发 Fail-Fast 停止。
- **大响应落盘**：`api_caller.py` 响应超过 `3000` 字符自动写入 `./output/api_response.json` 并返回 `saved_to` 摘要，`task_evaluator.py` 自动从 `saved_to` 读取解析，防止大模型上下文溢出。

---

## 五、 接口对接现状（共 13 个，已定稿 10 个 / 待补充 3 个）

- **已定稿（10 个，对应 [references/api_spec.md](references/api_spec.md)）**：
  - 网点主任 & 探测：`dcrm_org_featured_task_count`、`dcrm_org_featured_manager_stats`、`dcrm_org_deposit_relay`、`dcrm_org_deposit_relay_plan`、`dcrm_ym_org_ai_coach_usage`、`yups_org_asset_allocation_usage`、`yups_org_smart_account_usage`
  - 客户经理：`dcrm_mgr_featured_task_count`、`dcrm_mgr_deposit_relay`、`dcrm_mgr_deposit_relay_uncontacted`
- **待补充真实契约与环境地址（3 个暂定占位）**：
  - `db_org_daily_task_query`（今日十件事数据库查询）
  - `db_org_daily_task_save`（今日十件事数据库存储落库）
  - `mtp_org_outreach_checkin`（MTP 外拓打卡记录查询）

---

## 六、 常用运行命令

> 优先使用 `<skill-root>/scripts/.venv/bin/python`，不存在时自动回退系统 `python3 -B`（禁用 `__pycache__`，严禁加 `-I`）。

```bash
PY="<skill-root>/scripts/.venv/bin/python"; [ -x "$PY" ] || PY="python3"

# 1. 查看全部 13 个接口清单、服务分组与当前环境解析 URL
"$PY" -B "<skill-root>/scripts/api_caller.py" --list-apis

# 2. 查看从 ROUTER_CONFIG_VARIABLES 提取出的运行时参数
"$PY" -B "<skill-root>/scripts/router_config.py"

# 3. 执行完整业务主流程（真实调用需保证 ROUTER_CONFIG_VARIABLES 含有效 usap 与 eimoOrgNo）
"$PY" -B "<skill-root>/scripts/task_evaluator.py" --question "<用户原始提问>"

# 4. 离线 Mock 全分支演练
"$PY" -B "<skill-root>/scripts/task_evaluator.py" --mock
"$PY" -B "<skill-root>/scripts/task_evaluator.py" --mock --mock-role error
"$PY" -B "<skill-root>/scripts/task_evaluator.py" --mock --mock-role manager --question "我今天有哪些定期到期客户需要联系"
"$PY" -B "<skill-root>/scripts/task_evaluator.py" --mock --mock-role manager --question "帮我查询今日精选客户、存款接力棒完成情况"

# 5. 查看完整结构化 JSON 调试详情（含角色探测、DB 查询/落库及各事项明细）
"$PY" -B "<skill-root>/scripts/task_evaluator.py" --mock --json

# 6. 切换生产环境验证（无需改动单接口 JSON）
SKILL_API_ENV=prod "$PY" -B "<skill-root>/scripts/api_caller.py" --list-apis
```

---

## 七、 将通用接口调用模块迁移到其他 Skill

只需复制以下最小文件集合（**无需改动任何业务逻辑**）：
1. 复制 `scripts/api_caller.py` 与 `requirements.txt` 到 `<new-skill>/`。
2. 在 `<new-skill>/references/api_envs.json` 配置各服务的测试/生产根域名，并在 `<new-skill>/references/apis/` 下新增对应 `service` + 相对路径的 `<api_id>.json`。
3. 在新 Skill 的 `SKILL.md` 中引用 `references/api_spec.md` 的调用与错误处理规范即可。
