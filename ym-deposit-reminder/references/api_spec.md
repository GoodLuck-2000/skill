# 接口文档与单接口 JSON 规范 (`api_spec.md`)

> 本文档分为两部分：
> 1. **通用单接口 JSON 规范 (`references/apis/<api_id>.json`) 与调用约定**（可随 `scripts/api_caller.py` 与 `requirements.txt` 一起迁移到任意新 Skill）；
> 2. **当前业务 Skill（`ym-deposit-reminder`）的 13 个模块接口清单与角色分流映射**。
>
> ⚠️ **字段暂定说明**：其中 10 个接口已按契约文档定稿，另有 3 个接口（2 个数据库接口 + 1 个 MTP 接口）请求/响应字段名仍为暂定命名，待后端接口开发定稿后，请按各 JSON 文件内 `desc` 注释及 `task_evaluator.py` 中的 `# TODO(接口定稿)` 标记直接替换填充。

---

## 一、单接口 JSON 规范 (`references/apis/<api_id>.json`)

每个接口独立维护一个 JSON 文件：**文件名（不含 `.json`）使用纯英文 `api_id`**（按 `<module>_<scope>_<name>.json` 命名，避免跨平台/压缩包中文编码问题），完整中文模块与接口名称保留在 JSON 内的 `"name"` 字段中。

### 标准格式示例

```json
{
  "name": "查询机构存款余额",
  "summary": "按机构号与日期查询指定币种的存款余额",
  "method": "POST",
  "url": "https://api.example.com/v1/deposit/balance",
  "headers": {
    "Content-Type": "application/json",
    "Authorization": "Bearer {{SKILL_API_TOKEN}}",
    "X-Channel-Id": "DIGITAL_EMP"
  },
  "params": {
    "version": "1.0"
  },
  "body_type": "json",
  "body": {
    "orgCode": "0001",
    "date": "2026-11-24",
    "currency": "CNY"
  },
  "response": {
    "code": "0000",
    "msg": "success",
    "data": {
      "balance": 12500.5,
      "unit": "万元"
    }
  },
  "desc": {
    "params.version": "固定 1.0",
    "orgCode": "必填，动态传，机构号",
    "date": "必填，动态传，格式 YYYY-MM-DD",
    "currency": "选填，默认 CNY",
    "response.data.balance": "存款余额数值"
  }
}
```

---

## 二、多环境配置（`api_envs.json`）与通用环境变量

> **集中配置与三层覆盖（无需改写 13 份单接口 JSON）**：
> - 各接口 JSON 通过 `"service"`（如 `elyms`、`yms`、`mtp`、`db`）+ 相对 `"url"` 解耦；环境根前缀与 `common_headers` 统一写在 [references/api_envs.json](api_envs.json)。
> - 解析优先级：`SKILL_API_BASE_URL_<SERVICE>` > `SKILL_API_BASE_URLS` > `api_envs.json` 中 `envs[SKILL_API_ENV 或 active_env][service]` > 单接口自带完整 URL / `SKILL_API_BASE_URL`。

| 环境变量 | 必填 | 默认值 | 说明 |
| :--- | :---: | :--- | :--- |
| `ROUTER_CONFIG_VARIABLES` | 否 | 空 | 宿主注入的公共参数 JSON；`scripts/router_config.py` 从 `commonParam` 同级自动提取 `questionId`、`usap`（用户号 → 自动映射 `idUsap`/`usap`/`staffId`）与 `eimoOrgNo`（用户机构号 → 自动映射 `codEimoOrg`/`eimoOrgNo`/`orgId`） |
| `SKILL_API_ENV` | 否 | `test` | 覆盖 `api_envs.json` 的 `active_env`（如 `prod`、`test`） |
| `SKILL_API_BASE_URL_<SVC>` | 否 | 空 | 按服务分组覆盖根前缀，如 `SKILL_API_BASE_URL_ELYMS`、`SKILL_API_BASE_URL_YMS` |
| `SKILL_API_BASE_URLS` | 否 | 空 | JSON 对象一次性覆盖多个服务根前缀，如 `'{"elyms":"https://...","yms":"https://..."}'` |
| `SKILL_API_ENVS_FILE` | 否 | 空 | 指定自定义 `api_envs.json` 文件路径 |
| `SKILL_API_BASE_URL` | 否 | 空 | 全局基础域名，仅用于无 `service` 分组的相对路径或 `--endpoint` 直传模式 |
| `SKILL_API_TOKEN` | 否 | 空 | Bearer 鉴权凭证，替换 `{{SKILL_API_TOKEN}}` 或自动注入 `Authorization` |
| `SKILL_API_SSL_VERIFY` | 否 | `true` | `true`、`false` 或内网 CA 证书路径（如 `./certs/bank_ca.pem`） |

常用命令（优先 `.venv` 回退系统 `python3 -B`，严禁 `-I` 或擅自 `pip install`）：
```bash
PY="<skill-root>/scripts/.venv/bin/python"; [ -x "$PY" ] || PY="python3"
# 1. 列出全部可用接口索引（轻量摘要，含英文 api_id 与中文 name）
"$PY" -B "<skill-root>/scripts/api_caller.py" --list-apis

# 2. 按 api_id 调用指定接口并动态覆盖入参
"$PY" -B "<skill-root>/scripts/api_caller.py" --api-id dcrm_org_deposit_relay --body '{"orgId":"0088","queryDate":"2026-11-26"}'
```

---

## 三、本业务 Skill 接口清单（共 13 个，英文 `api_id`）

### 1. 模块接口明细表

| 所属模块 | 英文 `api_id`（规范文件） | 中文接口名称（JSON 内 `name`） | 用途 / 所属步骤 | 核心判定字段（含已定稿与暂定字段） |
| :--- | :--- | :--- | :--- | :--- |
| **DB** | [`db_org_daily_task_query`](apis/db_org_daily_task_query.json) | 网点每日必办十件事-数据库查询接口 | 网点主任第一步 · 查询今日十件事落库记录 *(暂定)* | `data.exists` / `data.taskStatuses` *(暂定)* |
| **DB** | [`db_org_daily_task_save`](apis/db_org_daily_task_save.json) | 网点每日必办十件事-数据库存储落库接口 | 网点主任采集判定后 · 落库存储今日十件事 *(暂定)* | `data.saved` / `data.recordId` *(暂定)* |
| **DCRM** | [`dcrm_org_featured_task_count`](apis/dcrm_org_featured_task_count.json) | DCRM-精选客户-机构级接口-已联系客户任务数 | **初始角色探测唯一入口**、机构整体精选客户查询 (`org_featured`) & 事项2条件1 *(ZHDCRMXX7182168734，已定稿)* | `resCode="0"` 网点主任（看 `data.allCount`/`data.contactCount`）；`resCode=3200` + `"当前用户非营销人角色"` 客户经理；其他 `resCode=3200` 输出 `员工或机构信息有误，请稍后重试。` |
| **DCRM** | [`dcrm_org_featured_manager_stats`](apis/dcrm_org_featured_manager_stats.json) | DCRM-精选客户-机构级接口-客户经理每人已联系 | 网点主任 · 事项2条件2（`ZHDCRMXX2127667362`，`contactCount<=0` 时调用，已定稿） | `data[].contactCount` (`ssoId`/`userName`/`contactCount`/`allCount`，任一人 `> 0`) |
| **DCRM** | [`dcrm_org_deposit_relay`](apis/dcrm_org_deposit_relay.json) | DCRM-存款接力棒-机构级接口 | 网点主任 · 机构整体存款接力棒查询 (`org_deposit_relay`) & 事项2条件3（`ZHDCRMXX2659922844`，已定稿） | `data.num` / `data.totalCrbal`（事项2要求 `> 0`） |
| **DCRM** | [`dcrm_mgr_deposit_relay`](apis/dcrm_mgr_deposit_relay.json) | DCRM-存款接力棒-个人级接口 | 网点主任/客户经理通用 · 个人存款接力棒完成情况 (`personal_deposit_relay` / `ZHDCRMXX9538096809`，已定稿） | `data.num` / `data.totalCrbal` |
| **DCRM** | [`dcrm_mgr_deposit_relay_uncontacted`](apis/dcrm_mgr_deposit_relay_uncontacted.json) | DCRM-存款接力棒-未联系客户详情接口 | 网点主任/客户经理通用 · 定期到期未联系客户列表 (`deposit_relay_uncontacted` / `ZHDCRMXX1970371710`，已定稿） | `data.records[]` (`crbalLvl` + `custName`) |
| **DCRM** | [`dcrm_mgr_featured_task_count`](apis/dcrm_mgr_featured_task_count.json) | DCRM-精选客户-个人级接口-已联系客户任务数 | 网点主任/客户经理通用 · 个人精选客户完成情况 (`personal_featured` / `ZHDCRMXX9804572076`，已定稿） | `data.contactCount` / `data.allCount` |
| **DCRM** | [`dcrm_org_deposit_relay_plan`](apis/dcrm_org_deposit_relay_plan.json) | DCRM-存款接力棒指定时间窗口内方案情况接口 | 网点主任专属 · 事项5条件2（`ZHDCRMXX6504583052`，已定稿） | `data.count` (`> 0`) |
| **DCRM-YM** | [`dcrm_ym_org_ai_coach_usage`](apis/dcrm_ym_org_ai_coach_usage.json) | DCRM-YM-智能体陪练使用次数查询接口 | 网点主任专属 · 事项4（`countTrainByOrg`，已定稿） | `data.cntTrain` (`> 0`) |
| **MTP** | [`mtp_org_outreach_checkin`](apis/mtp_org_outreach_checkin.json) | MTP-外拓打卡记录查询接口 | 网点主任专属 · 事项8 *(暂定)* | `data.outreachCheckinCount` (`> 0`) |
| **YM** | [`yups_org_asset_allocation_usage`](apis/yups_org_asset_allocation_usage.json) | YM-资产配置使用次数查询接口（机构级） | 网点主任专属 · 事项5条件1（`queryAssetAllocationWeek`，已定稿） | `data.cnt` (`> 0`) |
| **YM** | [`yups_org_smart_account_usage`](apis/yups_org_smart_account_usage.json) | YM-智能客户辅助使用次数查询接口（机构级） | 网点主任专属 · 事项6（`queryTodoScheduleDay`，已定稿） | `data.cnt` (`> 0`) |

### 2. 十件事与接口映射规则

- **默认判定完成（`1`，无需调接口）**：事项 **1、3、7、9、10**
- **接口判定**：
  - **事项 2**：`dcrm_org_featured_task_count`（`data.contactCount > 0`）、`dcrm_org_featured_manager_stats`（`data[].contactCount` 任一人 `> 0`）、`dcrm_org_deposit_relay`（`data.num > 0`，**三者满足任一即完成**）
  - **事项 4**：`dcrm_ym_org_ai_coach_usage`（`data.cntTrain > 0`）
  - **事项 5**：`yups_org_asset_allocation_usage`（`data.cnt > 0`）、`dcrm_org_deposit_relay_plan`（`data.count > 0`，**二者满足其一即完成**）
  - **事项 6**：`yups_org_smart_account_usage`（`data.cnt > 0`）
  - **事项 8**：`mtp_org_outreach_checkin`（`data.outreachCheckinCount > 0`）
