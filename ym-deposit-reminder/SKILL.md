---
name: ym-deposit-reminder
version: 0.0.16
description: "银行“红字网点”每日必办十件事的存款触客提醒与角色分流督办技能。支持按用户提问（十件事完成情况、我今天有哪些定期到期客户需要联系、帮我查询今日精选客户和存款接力棒完成情况）与角色分流输出：自动从 ROUTER_CONFIG_VARIABLES（commonParam 同级）提取 questionId、usap（→ data.idUsap）与 eimoOrgNo（→ data.codEimoOrg），先调精选客户机构级接口 ZHDCRMXX7182168734：resCode='0' 判为网点主任，先查库命中则直接输出，否则采集各业务接口并落库，严格输出 <result><depositForm>[x1,...,x10]</depositForm></result>；resCode=3200 且 resMessage='当前用户非营销人角色' 判为客户经理，按提问分别输出 <result><depositRelayForm>[...]</depositRelayForm></result> 或精选线索与存款接力棒两项汇总；其他 resCode=3200 错误输出“上送用户信息有误，请重试”。"
---

# 网点每日必办十件事触客提示技能 (`ym-deposit-reminder`)

## 零、 路径解析、执行器回退与异常熔断规则（最高优先级，必遵守）

1. **路径占位符 `<skill-root>`**：由宿主实际读取本 `SKILL.md` 的真实 `file_path` 去掉文件名确定（非 `references/`）。调用任何脚本或读取内部资源前，必须将 `<skill-root>` 替换为真实完整路径并用双引号包裹；若无法定位 `<skill-root>` 或确认执行器映射，**立即停止并报告**。
2. **统一脚本调用规范（优先 `.venv`，不存在则回退 `python3`，仅加 `-B` 严禁 `-I`）**：所有脚本必须通过下方单行写法调用（禁用 `__pycache__`，严禁添加 `-I` 屏蔽用户级 `site-packages`）：
   `PY="<skill-root>/scripts/.venv/bin/python"; [ -x "$PY" ] || PY="python3"; "$PY" -B "<skill-root>/scripts/<脚本名>.py" <参数>`
3. **环境异常 Fail-Fast 熔断红线**：当命令执行报错（如返回 `DEPENDENCY_ERROR`、`ModuleNotFoundError`、解释器不存在、权限不足或依赖缺失）时，**必须立即停止执行，并直接向用户/系统报告“Skill 运行环境不可用”及具体报错摘要**。严禁自行编写替代脚本、严禁擅自执行 `pip install` 或四处扫描猜路径。

## 一、 架构分层与插拔式设计

本 Skill 将**通用 HTTP 调用能力**、**宿主参数提取**、**单接口 JSON 规范**与**存款业务判定规则**彻底解耦：

1. **通用接口调用层（零业务逻辑，可直接迁移到任意其他 Skill）**：
   - `requirements.txt`：声明最小运行依赖 `requests>=2.31.0`（运行环境缺失时直接按上方熔断规则停止并报告 `DEPENDENCY_ERROR`）。
   - `scripts/api_caller.py`：纯通用 HTTP CLI 请求脚本，支持 `--api-id`（规范驱动）和 `--url`/`--endpoint`（直传）两种调用模式（内部路径基于 `__file__` 动态定位，不依赖当前 `cwd`）。
   - `references/api_envs.json`：集中管理多环境（`test`/`prod`）服务分组根地址（`elyms`、`yms`、`mtp`、`db`）与公共 `common_headers`，切换环境或迁移生产零改接口文件。
   - `references/api_spec.md` & `references/apis/<api_id>.json`：接口总览与按英文 `api_id` 拆分的标准 JSON 定义（含 `service` 分组与相对 `url` 路径，中文名称保留在 `name` 字段）。
2. **宿主上下文与业务判定层（属于当前网点业务）**：
   - 本文件（`SKILL.md`）：定义参数提取、角色识别分流流程、《网点每日必办十件事》判定标准与最终输出红线。
   - `scripts/router_config.py`：从宿主环境变量 `ROUTER_CONFIG_VARIABLES`（与归档获取 `questionId` 同级的 `commonParam` 下）提取 `questionId`、`usap`（用户号）和 `eimoOrgNo`（用户机构号）。
   - `scripts/task_evaluator.py`：业务判定、角色与问题意图分流、以及输出格式化入口，通过 `--api-id` 插拔调用 `api_caller.py`（网点主任输出 `<result><depositForm>[...]</depositForm></result>`；客户经理按提问输出 `<result><depositRelayForm>[...]</depositRelayForm></result>` 或精选线索+存款接力棒汇总）。

---

## 二、 通用 HTTP 接口调用规范与运行时参数提取（必遵守）

### 1. 调用前必先核对接口规范
发起任何接口请求前，**必须先查阅 [references/api_spec.md](references/api_spec.md) 及对应的 [references/apis/<api_id>.json](references/apis)**（或使用统一调用模板运行 `api_caller.py --list-apis` 查看可用 `api_id` 列表），核对 `desc` 中的必填入参与暂定出参字段，严禁凭空猜测字段名。

### 2. 宿主运行时参数（`questionId` / `usap` / `eimoOrgNo`）与环境变量
- **自动读取 `ROUTER_CONFIG_VARIABLES`**：宿主环境会在 `ROUTER_CONFIG_VARIABLES`（或 `config_variables`）中注入 `commonParam`（含归档使用的 `questionId` 以及同级参数 `usap`、`eimoOrgNo`）。`task_evaluator.py` 会通过 `router_config.py` 自动提取：
  - `questionId`：任务/问题 ID；
  - `usap`：用户号（自动注入入参 `idUsap`、`usap` 及 `staffId`）；
  - `eimoOrgNo`：用户机构号（自动注入入参 `codEimoOrg`、`eimoOrgNo` 及 `orgId`）。
  - **严禁直接拿接口文档中的示例 ID（如 `100420638`、`112401`）调用真实接口**；真实调用时若未提取到非空 `idUsap` 或 `codEimoOrg`，脚本将直接拦截并输出 `上送用户信息有误，请重试`。
  - 优先级：命令行显式入参（`--org-id` / `--staff-id` / `--params`） > `ROUTER_CONFIG_VARIABLES` 提取值 > 接口规范默认占位值。
  - 若需单独查看提取出的运行时参数，可执行：
    `PY="<skill-root>/scripts/.venv/bin/python"; [ -x "$PY" ] || PY="python3"; "$PY" -B "<skill-root>/scripts/router_config.py"`
- **多环境与可选环境变量**：接口根地址集中配置在 [references/api_envs.json](references/api_envs.json)（默认 `active_env="test"`），支持以下三层动态覆盖（优先级由高到低）：
  1. `SKILL_API_BASE_URL_<SERVICE>`（如 `SKILL_API_BASE_URL_ELYMS`、`SKILL_API_BASE_URL_YMS`）或 `SKILL_API_BASE_URLS`（JSON 映射）；
  2. `SKILL_API_ENV`（如 `prod`/`test`，覆盖 `api_envs.json` 的 `active_env`）；
  3. 其余通用变量：`SKILL_API_BASE_URL`、`SKILL_API_TOKEN`、`SKILL_API_SSL_VERIFY`、`SKILL_API_ENVS_FILE`。

```bash
# 通过英文 api_id 调用指定接口（优先 .venv，不存在则自动回退系统 python3 -B）
PY="<skill-root>/scripts/.venv/bin/python"; [ -x "$PY" ] || PY="python3"
"$PY" -B "<skill-root>/scripts/api_caller.py" --api-id dcrm_org_deposit_relay --body '{"orgId":"0088","queryDate":"2026-11-26"}'
```

### 3. 防上下文撑爆与接口报错判定红线（必遵守）
- **大响应保护**：`api_caller.py` 超过 `3000` 字符或传入 `--output` 时自动落盘到 `./output/api_response.json`，返回 `saved_to` 摘要；**返回 `saved_to` 时严禁全量打印文件内容**，需用脚本按需提取或交给 `task_evaluator.py --api-id <api_id> --response-file <saved_to>` 判定。
- **报错重试与单接口判定未完成（硬性红线）**：
  - `api_caller.py` 对幂等方法自动重试；对于查询类 `POST` 接口若返回 `TIMEOUT` / `5xx` / 网络错误，最多额外重试 `1` 次（`401`/`403` 无需重试）。
  - **重试后若依然报错，严禁将 HTTP 状态码、超时、异常堆栈或接口报错详情如实反馈给用户！必须直接将该单个接口的结果判定为「未完成」，再严格按照各事项自身规则聚合判定该事项最终是 `🟢 已完成` 还是 `🟡 未完成`**：
    - 仅依赖单一接口的事项（事项 4、6、8）：该接口未完成，整件事即判定为 `🟡 未完成`；
    - 依赖多个接口且规则为“**任一满足即完成**”的事项（事项 2 依赖 3 个接口、事项 5 依赖 2 个接口）：**某个子接口报错判定未完成，不会直接导致该事项未完成；只要同事项下还有其他任一接口已完成（`> 0`），该事项依然判定为 `1`（已完成）**，仅当所依赖的全部接口均未完成或返回 `0` 时才判定 `0`（未完成）。

---

## 三、 核心业务调度流程（严格按问题意图与角色分流执行，必遵守）

```mermaid
flowchart TD
    A[开始: 解析 ROUTER_CONFIG_VARIABLES<br/>questionId / usap->idUsap / eimoOrgNo->codEimoOrg<br/>及用户原始问题 --question] --> B[步骤1: 初始角色探测<br/>调用 dcrm_org_featured_task_count<br/>ZHDCRMXX7182168734]
    B --> C{resCode 与 resMessage?}
    C -->|resCode=3200 且 非营销人角色| MGR{判定角色: 客户经理<br/>按问题意图分流}
    MGR -->|我今天有哪些定期到期客户需要联系| M1[调 ZHDCRMXX1970371710<br/>输出 &lt;result&gt;&lt;depositRelayForm&gt;[...]&lt;/depositRelayForm&gt;&lt;/result&gt;]
    MGR -->|查询精选客户与存款接力棒完成情况| M2[调 ZHDCRMXX9804572076 + ZHDCRMXX9538096809<br/>输出两项完成情况汇总]
    C -->|resCode=3200 且 找不到机构号/错误员工号| ERR[直接终止后续流程<br/>输出: 上送用户信息有误，请重试]
    C -->|resCode=0| F[判定角色: 网点主任<br/>先调数据库查询接口 db_org_daily_task_query]
    F --> G{今日是否已有<br/>十件事完成记录?}
    G -->|是: 直接返回| J[按库内最新记录输出:<br/>&lt;result&gt;&lt;depositForm&gt;[...]&lt;/depositForm&gt;&lt;/result&gt;]
    G -->|否: 仅首次为空才采数落库| H[复核事项2: contactCount&gt;0 直接完成;<br/>&lt;=0 继调 ZHDCRMXX2127667362 与 ZHDCRMXX2659922844;<br/>并调事项4/5/6/8对应机构级接口]
    H --> I[调用数据库存储接口 db_org_daily_task_save 首次落库]
    I --> J
```

### 1. 读取运行时参数并执行初始角色探测

自动读取 `ROUTER_CONFIG_VARIABLES`（提取 `questionId`、`usap` → `idUsap`、`eimoOrgNo` → `codEimoOrg`）并与用户提问 `--question` 传入脚本（真实调用时 `idUsap` 与 `codEimoOrg` 均不可为空，缺失则直接输出 `上送用户信息有误，请重试`），**第一步先调用精选客户机构级接口 `dcrm_org_featured_task_count`（`ZHDCRMXX7182168734`）**：
1. **`resCode = "0"`（网点主任）**：
   - 适用于提问“查询今日网点必办十件事完成情况”等网点督办场景。
   - **先查库（查到直接返回，不再写库）**：每次调用均先调 `db_org_daily_task_query` 查询今日落库记录；只要数据库已有记录，就直接按库内最新结果填充 `<result><depositForm>[...]</depositForm></result>` 返回，不再触发落库（用户补录直接通过前端交互落库，不经过本 Skill）；
   - **仅首次查库为空时采集并落库**：仅当首次查询数据库为空记录时，才执行后续业务接口采集与判定，并在结束后调一次 `db_org_daily_task_save` 落库：
     - 事项 2 优先检查 `dcrm_org_featured_task_count` 返回的 `data.contactCount`（字符串数字如 `"28"`）：若 `> 0` 则事项 2 直接判定完成（`1`）；若 `<= 0` 则继调 `dcrm_org_featured_manager_stats`（`ZHDCRMXX2127667362`，`data` 为列表 `[...]`，检查 `contactCount > 0`），若仍均 `<= 0` 再兜底查 `dcrm_org_deposit_relay`（`ZHDCRMXX2659922844`，`data.num > 0`）；
     - 事项 4（`countTrainByOrg` 的 `data.cntTrain > 0`）、事项 5（`queryAssetAllocationWeek` 的 `data.cnt > 0` 或 `ZHDCRMXX6504583052` 的 `data.count > 0`）、事项 6（`queryTodoScheduleDay` 的 `data.cnt > 0`）、事项 8（`mtp_org_outreach_checkin` 暂定），事项 1/3/7/9/10 默认为 `1`；
     - 采集判定完成后调用 `db_org_daily_task_save` 落库，最终**严格且仅输出 `<result><depositForm>[x1,x2,x3,x4,x5,x6,x7,x8,x9,x10]</depositForm></result>`**，不附带任何总结性句子。
2. **`resCode = 3200` 且 `resMessage = "当前用户非营销人角色"`（客户经理）**：
   - 不查询网点十件事数据库，**按用户提问意图分流**：
     - **【1】未联系定期到期客户详情**（触发问题如“我今天有哪些定期到期客户需要联系”）：调用 `dcrm_mgr_deposit_relay_uncontacted`（`ZHDCRMXX1970371710`，入参固定 `current="1"`, `size="200"`），**严格且仅输出 `<result><depositRelayForm>[...]</depositRelayForm></result>`**（每项仅含 `crbalLvl` 与 `custName`）。
     - **【2】精选线索与存款接力棒完成情况**（触发问题如“帮我查询今日精选客户、存款接力棒完成情况”）：同时调用 `dcrm_mgr_featured_task_count`（`ZHDCRMXX9804572076`）与 `dcrm_mgr_deposit_relay`（`ZHDCRMXX9538096809`），输出包含总精选任务数、已联系精选任务数、今日到期已联系线索数与到期金额汇总的汇总文案。
3. **其他 `resCode = 3200` 错误（如 `resMessage = "找不到eimo机构号对应dcrm机构号"` 或 `"错误的员工号"`）**：
   - **直接终止后续 Skill 规定流程，向用户输出 `上送用户信息有误，请重试`**。

---

## 四、 网点主任·十件事判定规则（最新版）

| 序号 | “红字网点”每日必办十件事 | 数据来源 | 最新判定标准 |
| :---: | :--- | :--- | :--- |
| **1** | **做好厅堂服务，打造客户口碑**<br>大堂经理对进店客户一杯水或茶、一句问候，提升厅堂服务，打造有温度的服务体验。厅堂出现客户异议或投诉，要快速处理，力争问题不升级。 | *无* | **默认√**（默认判定完成） |
| **2** | **做好工作安排，振奋团队精神**<br>每日晨会提前准备，明确当日核心工作，如做好定期到期客户联系工作，执行存款接力棒与精选客户精准营销线索，邀约和面访客户数量和具体对象等。 | DCRM（精选客户、存款接力棒） | **三个接口满足任意一个即判定完成（判定标准不变）**：<br>1. `dcrm_org_featured_task_count`：`data.contactCount > 0`<br>2. `dcrm_org_featured_manager_stats`：`data[].contactCount` 任一人 `> 0`<br>3. `dcrm_org_deposit_relay`：`data.num > 0` |
| **3** | **及时分析复盘，梳理改进举措**<br>盘点当日经营数据，对明显进步的指标做好经验总结。重点复盘分析未达成目标的原因，对到期流失客户要认真剖析原因，梳理出改进举措。 | *无* | **默认√**（默认判定完成） |
| **4** | **组织产品学习，加强场景演练**<br>组织学习存款和财富类产品特点、产品适用场景等，针对重点产品、营销场景进行营销演练。对学习内容开展随机抽查。 | DCRM-YM（智能体陪练） | `dcrm_ym_org_ai_coach_usage`：`data.cntTrain > 0` |
| **5** | **强化专业能力，做好财富服务**<br>学习“存款+”产品攻略等材料，每周至少要为一位管户客户出具资产配置建议书（简易版也可）。全员开口营销，对每一位进店客户根据业务场景精准匹配产品。大堂经理每日至少5次开口营销，1次转推荐。 | YM（资产配置）、DCRM（存款接力棒做方案） | **两个接口满足其一即判定完成**：<br>1. `yups_org_asset_allocation_usage`：`data.cnt > 0`<br>2. `dcrm_org_deposit_relay_plan`：`data.count > 0` |
| **6** | **做好存量维护，落地营销线索**<br>开展存量客户维护，筛选系统沉睡客户、活期大额客户、存款到期客户、理财到期客户，开展面访、电话维护等，用好DCRM“存款接力棒”功能与“每日精选客户”线索。 | YM（智能客户辅助） | `yups_org_smart_account_usage`：`data.cnt > 0` |
| **7** | **丰富客户标签，及时建立台账**<br>管户人员每日至少在DCRM系统、企业微信中给5个客户打标签，对所有产生意向的存款和财富类客户，当日登记、当日建档、当日跟进。 | *无* | **默认√**（默认判定完成） |
| **8** | **积极外拓营销，抓住重点客群**<br>对代发工资客户重点维护，每周至少上门服务1家客户，积极推荐我行优质产品，动员其归拢资金到我行。对网点周边1公里的商户尽力维护营销，定期上门服务。 | MTP（外拓打卡记录） | `mtp_org_outreach_checkin`：存在外拓活动（打卡记录 `> 0`） |
| **9** | **立足网点特色，开展客户活动**<br>围绕节日主题、资产配置、子女教育等主题，因地制宜开展网点客户活动。 | *无* | **默认√**（默认判定完成） |
| **10** | **加强全员联动，提升团队产能**<br>厅堂、柜面、客户经理岗位高效联动，柜面经理和大堂经理识别到高净值客户、大额动账资金客户要及时转介客户经理。 | *无* | **默认√**（默认判定完成） |

---

## 五、 执行方式与最终输出规范

### 1. 推荐执行命令（统一 `.venv` 优先回退 `python3 -B`，严禁加 `-I`）
```bash
# 全流程自动读取 ROUTER_CONFIG_VARIABLES 并结合用户提问自动角色/意图分流
PY="<skill-root>/scripts/.venv/bin/python"; [ -x "$PY" ] || PY="python3"
"$PY" -B "<skill-root>/scripts/task_evaluator.py" --question "<用户原始提问>"

# 离线 Mock 验证：网点主任 / 异常 / 客户经理两类问题
"$PY" -B "<skill-root>/scripts/task_evaluator.py" --mock
"$PY" -B "<skill-root>/scripts/task_evaluator.py" --mock --mock-role error
"$PY" -B "<skill-root>/scripts/task_evaluator.py" --mock --mock-role manager --question "我今天有哪些定期到期客户需要联系"
"$PY" -B "<skill-root>/scripts/task_evaluator.py" --mock --mock-role manager --question "帮我查询今日精选客户、存款接力棒完成情况"
```

### 2. 最终输出规范（按角色分流，硬性约束）

#### 分支 A：网点主任输出规范（仅输出固定格式标签，零总结）
十项数组按顺序严格对应第 1～10 件事的完成状态（`0` 代表未完成，`1` 代表已完成）：
```text
<result><depositForm>[1,1,1,0,1,1,1,0,1,1]</depositForm></result>
```
- **整条回复必须且仅输出脚本返回的这一串标签**，严格以 `<result>` 开头、以 `</result>` 结束；
- **严禁在前后追加任何其他文字**：不得出现问候语、开场白、任何总结性句子、解释说明、表格、进度统计、补录追问、Markdown 代码块围栏（```` ``` ```` / ```` ```xml ```` / ```` ```html ````）或外层页面标签。

#### 分支 B：客户经理输出规范（按提问意图二选一）
当判定为**客户经理**时，**严禁输出 `<result><depositForm>...</depositForm></result>` 或十件事列表**：
1. **未联系定期到期客户详情**（触发问题如“我今天有哪些定期到期客户需要联系”）：
   - **整条回复必须且仅输出脚本返回的 `<result><depositRelayForm>[...]</depositRelayForm></result>`**，严格以 `<result>` 开头、以 `</result>` 结束，不包裹代码块、不附带任何总结性句子：
```text
<result><depositRelayForm>[
  {
    "crbalLvl": "02",
    "custName": "客***"
  }
]</depositRelayForm></result>
```
2. **精选线索与存款接力棒完成情况**（触发问题如“帮我查询今日精选客户、存款接力棒完成情况”）：
   - 直接输出包含总精选客户任务数、已联系精选客户任务数、今日到期已联系线索数与到期金额汇总的进展文案：
```markdown
### 📋 【客户经理今日触客进展】
> **角色识别**：客户经理 &nbsp;|&nbsp; **机构**：<机构号> &nbsp;|&nbsp; **工号**：<工号> &nbsp;|&nbsp; **日期**：<查询日期>

1. **精选线索**：今日总精选客户任务数为 **<allCount>**，已联系精选客户任务数为 **<contactCount>**。
2. **存款接力棒**：今日到期已联系线索数为 **<num>**，到期金额汇总为 **<totalCrbal 或 暂无>**。
```
