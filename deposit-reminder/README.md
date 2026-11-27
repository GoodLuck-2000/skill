# 网点每日必办十件事·触客提示 Skill (`deposit-reminder`)

本工程实现了**通用 HTTP 调用能力**、**英文 `api_id` 单接口 JSON 规范 (`references/apis/<api_id>.json`)** 与**存款触客角色分流业务规则**的彻底解耦。

---

## 目录结构

```text
deposit-reminder/
├── SKILL.md                           # 主调度指令（角色识别分流 + 十件事新规则 + 补录反问规范）
├── README.md                          # 工程说明与跨 Skill 迁移指南
├── requirements.txt                   # 运行依赖清单（仅 requests，沙箱按需 pip install）
├── references/
│   ├── api_spec.md                    # 接口契约规范（单接口 JSON 模板 + 10 个模块接口清单）
│   └── apis/                          # 单接口独立 JSON 文件目录（英文 api_id，中文名见各文件 name 字段）
│       ├── dcrm_org_deposit_relay.json            # DCRM-存款接力棒-机构级接口
│       ├── dcrm_org_featured_task_count.json      # DCRM-精选客户-机构级接口-已联系客户任务数
│       ├── dcrm_org_featured_manager_stats.json   # DCRM-精选客户-机构级接口-客户经理每人已联系
│       ├── dcrm_mgr_deposit_relay.json            # DCRM-存款接力棒-客户经理级接口
│       ├── dcrm_mgr_featured_task_count.json      # DCRM-精选客户-客户经理级接口-已联系客户任务数
│       ├── dcrm_org_deposit_relay_plan.json       # DCRM-存款接力棒特定时间内做方案情况
│       ├── dcrm_ym_org_ai_coach_usage.json        # DCRM-YM-智能体陪练使用次数查询接口
│       ├── mtp_org_outreach_checkin.json          # MTP-外拓打卡记录查询接口
│       ├── yups_org_asset_allocation_usage.json   # YUPS-资产配置使用次数查询接口-机构级
│       └── yups_org_smart_account_usage.json      # YUPS-智能管户辅助使用次数查询接口-机构级
└── scripts/
    ├── api_caller.py                  # 【通用可迁移层】纯通用 HTTP CLI 请求脚本（零业务逻辑）
    └── task_evaluator.py              # 【业务插件层】角色自动探测分流、十件事判定与表格生成
```

---

## 核心特性

1. **一接口一 JSON（英文 `api_id`）**：
   - `references/apis/` 下每个接口独立成文件，使用英文 `api_id` 命名以保障跨平台与命令行稳定性，中文模块与接口名称保留在 `"name"` 与 `"summary"` 中。
   - 请求与响应字段名已做好暂定占位命名并在 `desc` 中写明注释，待后端接口开发定稿后直接修改对应 JSON 文件与 `task_evaluator.py` 即可。
2. **角色智能分流与故障静默兜底**：
   - 初始先查 `dcrm_org_deposit_relay` 与 `dcrm_org_featured_task_count`。
   - **均等于 0（客户经理）**：仅调用 2 个客户经理级接口，严格只总结这两个接口返回内容，不输出十件事大表。
   - **任一 > 0（网点主任）**：调用除 2 个客户经理级外的其余所有机构级接口，严格按十件事固定规则（事项 1/3/7/9/10 默认完成，事项 2/4/5/6/8 依接口判定）输出三列表格，未全完成时末尾反问用户是否手工补录。
   - **报错处理**：业务查询若重试后仍报错，不向用户透传技术异常详情，直接将对应单个接口判定为未完成，并继续严格按所属事项规则聚合判定（多接口“任一满足即完成”的事项，只要其他任一接口已完成，整件事仍判定为 `🟢 已完成`）。
3. **业务与网络调用彻底解耦（可插拔）**：
   - `scripts/api_caller.py` 零业务耦合，支持 `--api-id`、`--url`/`--endpoint`、`--list-apis`、幂等重试、双超时、大响应自动落盘（`> 3000` 字符写入 `./output/api_response.json`）及结构化 JSON 报错；无需强依赖环境变量，提供完整 URL 即可直接调用。

---

## 常用运行命令

> 以下均在 `deposit-reminder/` 根目录执行；若沙箱尚未安装 `requests`，请先执行 `pip install -r requirements.txt`。

```powershell
# 1. 查看全部 10 个模块接口索引
python ./scripts/api_caller.py --list-apis

# 2. 直接调用单个接口（提供完整 url 时无需任何环境变量）
python ./scripts/api_caller.py --api-id dcrm_org_deposit_relay --body '{"orgId":"0088","queryDate":"2026-11-26"}'

# 3. 完整业务流程（自动探测角色并输出对应结果）
python ./scripts/task_evaluator.py --org "城南支行营业部" --staff-id "10086" --date "2026-11-26"

# 4. 离线 Mock 演练（分别预览 网点主任 / 客户经理 两条分支）
python ./scripts/task_evaluator.py --mock --org "城南支行营业部" --date "2026-11-26"
python ./scripts/task_evaluator.py --mock --mock-role manager --org "城南支行营业部" --staff-id "10086" --date "2026-11-26"

# 5. 用户手工补录后刷新十件事汇总卡片
python ./scripts/task_evaluator.py --mock --manual-json '{"4":"已组织线下演练"}'
```

---

## 如何将通用接口调用模块迁移到其他 Skill

只需复制以下最小文件集合（**无需改动任何代码**）：
1. 复制 `scripts/api_caller.py` 与 `requirements.txt` 到 `<new-skill>/`。
2. 在 `<new-skill>/references/apis/` 下按 `<模块>-<接口名称>.json` 标准格式新增业务接口 JSON 文件。
3. 在新 Skill 的 `SKILL.md` 中引用 `references/api_spec.md` 的调用与错误处理规范即可。
