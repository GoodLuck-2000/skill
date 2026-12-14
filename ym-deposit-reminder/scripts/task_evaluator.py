# -*- coding: utf-8 -*-
"""
网点每日必办十件事·业务规则判定插件 (Task Evaluator)
====================================================
定位：纯粹的业务规则评估与报表渲染层（与底层 HTTP 请求器彻底解耦）。

角色分流与调度逻辑（先认角色 -> 再定预设问题 -> 调用对应接口按模板原样输出）：
  1. 初始角色探测：先调用精选线索机构级接口 ZHDCRMXX7182168734 (dcrm_org_featured_task_count)：
     - resCode="0" -> 确定角色为【网点主任】；
     - resCode=3200 且 resMessage 含 "当前用户非营销人角色" -> 确定角色为【客户经理】；
     - resCode=3200 且 resMessage 含 "错误的员工号" -> 终止流程，输出 "您当前角色无法查询相关内容，请联系对应角色人员使用"；
     - resCode=3200 且 resMessage 含 "找不到eimo机构号对应dcrm机构号" -> 终止流程，输出 "机构信息有误，请稍后重试"；
     - 其他 resCode=3200 -> 直接终止流程，输出 "员工或机构信息有误，请稍后重试。"。
  2. 角色确定后，匹配用户预设问题（支持近义问法与 --intent）：
     - [网点主任 + 十件事] (ten_tasks / auto 默认):
       保持原有十件事逻辑：先查 db_org_daily_task_query，命中直接返回；仅首次为空时采集 1~10 项并调 db_org_daily_task_save 落库，
       输出 <result><depositForm>[...]</depositForm></result> 及真实完成统计与下一步可选提示。
     - [网点主任 / 客户经理 + 定期到期未联系客户详情] (deposit_relay_uncontacted):
       调 ZHDCRMXX1970371710 (dcrm_mgr_deposit_relay_uncontacted)，输出 <result><depositRelayForm>[...]</depositRelayForm></result>。
     - [网点主任 / 客户经理 + 个人精选客户完成情况] (personal_featured):
       调 ZHDCRMXX9804572076 (dcrm_mgr_featured_task_count)，输出 "您今日总精选客户任务数为x，已联系精选客户任务数为x"。
     - [网点主任 / 客户经理 + 个人存款接力棒完成情况] (personal_deposit_relay):
       调 ZHDCRMXX9538096809 (dcrm_mgr_deposit_relay)，输出 "您今日到期已联系线索数为x，到期金额汇总为x万元"。
     - [网点主任 + xx机构下所有客户经理精选客户完成情况] (org_featured):
       直接复用探测接口 ZHDCRMXX7182168734 (dcrm_org_featured_task_count) 结果，
       输出 "您所在机构今日总精选客户任务数为x，已联系精选客户任务数为x"。
     - [网点主任 + xx机构下所有客户经理存款接力棒完成情况] (org_deposit_relay):
       调 ZHDCRMXX2659922844 (dcrm_org_deposit_relay)，输出 "您所在机构今日到期已联系线索数为x，到期金额汇总为x万元"。
     - 兼容两项一起问（personal_summary / org_summary）：按以上标准话术并列两行输出。
  3. 运行时公共参数：优先从环境变量 ROUTER_CONFIG_VARIABLES（commonParam 同级）自动提取
     questionId、usap（用户号 -> 映射 idUsap/usap/staffId）与 eimoOrgNo（用户机构号 -> 映射 codEimoOrg/eimoOrgNo/orgId）。
"""

from __future__ import annotations

import argparse
from datetime import date, datetime, timedelta, timezone
import json
import os
import re
import subprocess
import sys
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parent))

from _bootstrap import ensure_venv

ensure_venv()

from router_config import resolve_runtime_params

SKILL_ROOT = Path(__file__).resolve().parent.parent
API_CALLER_PATH = Path(__file__).resolve().parent / "api_caller.py"
DEFAULT_APIS_DIR = SKILL_ROOT / "references" / "apis"

MSG_INVALID_USER_OR_ORG = "员工或机构信息有误，请稍后重试。"
MSG_INVALID_STAFF_ROLE = "您当前角色无法查询相关内容，请联系对应角色人员使用"
MSG_INVALID_ORG = "机构信息有误，请稍后重试"
MSG_PERMISSION_DENIED = "您当前角色无法查询相关内容，请联系对应角色人员使用。"
MSG_API_UNAVAILABLE = "暂时无法获取触客数据，请稍后重试"

# ------------------------------------------------------------------------------
# 接口 api_id 常量定义（英文文件名与 references/apis/<api_id>.json 一一对应）
# ------------------------------------------------------------------------------
API_ORG_DEPOSIT_RELAY = "dcrm_org_deposit_relay"                     # DCRM-存款接力棒-机构级接口
API_ORG_FEATURED_TASKS = "dcrm_org_featured_task_count"              # DCRM-精选客户-机构级接口-已联系客户任务数
API_ORG_FEATURED_MANAGERS = "dcrm_org_featured_manager_stats"        # DCRM-精选客户-机构级接口-客户经理每人已联系
API_MGR_DEPOSIT_RELAY = "dcrm_mgr_deposit_relay"                     # DCRM-存款接力棒-个人级接口（网点主任/客户经理通用）
API_MGR_DEPOSIT_RELAY_UNCONTACTED = "dcrm_mgr_deposit_relay_uncontacted"  # DCRM-存款接力棒-未联系客户详情接口（网点主任/客户经理通用）
API_MGR_FEATURED_TASKS = "dcrm_mgr_featured_task_count"              # DCRM-精选客户-个人级接口-已联系客户任务数（网点主任/客户经理通用）
API_ORG_RELAY_PLAN = "dcrm_org_deposit_relay_plan"                   # DCRM-存款接力棒指定时间窗口内方案情况接口
API_ORG_AI_COACH = "dcrm_ym_org_ai_coach_usage"                      # DCRM-YM-智能体陪练使用次数查询接口
API_ORG_ASSET_ALLOC = "yups_org_asset_allocation_usage"              # YM-资产配置使用次数查询接口（机构级）
API_ORG_SMART_ACCOUNT = "yups_org_smart_account_usage"               # YM-智能客户辅助使用次数查询接口（机构级）
API_DB_TASK_QUERY = "db_org_daily_task_query"                        # YUPS-十件事完成情况查询接口
API_DB_TASK_SAVE = "db_org_daily_task_save"                          # YUPS-十件事完成情况新增接口

PROBE_APIS = (API_ORG_FEATURED_TASKS,)
PERSONAL_LEVEL_APIS = (
    API_MGR_DEPOSIT_RELAY,
    API_MGR_FEATURED_TASKS,
    API_MGR_DEPOSIT_RELAY_UNCONTACTED,
)
MANAGER_ONLY_APIS = PERSONAL_LEVEL_APIS
DIRECTOR_BASE_APIS = (
    API_ORG_AI_COACH,
    API_ORG_ASSET_ALLOC,
    API_ORG_RELAY_PLAN,
    API_ORG_SMART_ACCOUNT,
)
DIRECTOR_EXTRA_APIS = (
    API_ORG_DEPOSIT_RELAY,
    API_ORG_FEATURED_MANAGERS,
) + DIRECTOR_BASE_APIS

# 业务规则元数据（与数据库主从表 daily_task_record / daily_task_detail 对齐）
TASK_METADATA: Dict[int, Dict[str, Any]] = {
    1: {
        "name": "做好厅堂服务，打造客户口碑",
        "desc": "大堂经理对进店客户一杯水或茶、一句问候，提升厅堂服务，打造有温度的服务体验。厅堂出现客户异议或投诉，要快速处理，力争问题不升级。",
        "title": "1. 做好厅堂服务，打造客户口碑。<br>大堂经理对进店客户一杯水或茶、一句问候，提升厅堂服务，打造有温度的服务体验。厅堂出现客户异议或投诉，要快速处理，力争问题不升级。",
        "source": "*无（默认√）*",
        "standard": "默认判定完成",
        "need_evidence": 0,
    },
    2: {
        "name": "做好工作安排，振奋团队精神",
        "desc": "每日晨会提前准备，明确当日核心工作，如做好定期到期客户联系工作，执行存款接力棒与精选客户精准营销线索，邀约和面访客户数量和具体对象等。",
        "title": "2. 做好工作安排，振奋团队精神。<br>每日晨会提前准备，明确当日核心工作，如做好定期到期客户联系工作，执行存款接力棒与精选客户精准营销线索，邀约和面访客户数量和具体对象等。",
        "source": "DCRM（存款接力棒、精选客户）",
        "standard": "三个接口满足任意一个即完成：<br>1. 存款接力棒机构级今日已联系＞0<br>2. 精选客户机构级已联系任务数＞0<br>3. 精选客户客户经理任一人已联系＞0",
        "need_evidence": 0,
    },
    3: {
        "name": "及时分析复盘，梳理改进举措",
        "desc": "盘点当日经营数据，对明显进步的指标做好经验总结。重点复盘分析未达成目标的原因，对到期流失客户要认真剖析原因，梳理出改进举措。",
        "title": "3. 及时分析复盘，梳理改进举措。<br>盘点当日经营数据，对明显进步的指标做好经验总结。重点复盘分析未达成目标的原因，对到期流失客户要认真剖析原因，梳理出改进举措。",
        "source": "*无（默认√）*",
        "standard": "默认判定完成",
        "need_evidence": 0,
    },
    4: {
        "name": "组织产品学习，加强场景演练",
        "desc": "组织学习存款和财富类产品特点、产品适用场景等，针对重点产品、营销场景进行营销演练。对学习内容开展随机抽查。",
        "title": "4. 组织产品学习，加强场景演练。<br>组织学习存款和财富类产品特点、产品适用场景等，针对重点产品、营销场景进行营销演练。对学习内容开展随机抽查。",
        "source": "DCRM-YM（智能体陪练）",
        "standard": "网点智能陪练使用次数＞0",
        "need_evidence": 1,
    },
    5: {
        "name": "强化专业能力，做好财富服务",
        "desc": "学习“存款+”产品攻略等材料，每周至少要为一位管户客户出具资产配置建议书（简易版也可）。全员开口营销，对每一位进店客户根据业务场景精准匹配产品。大堂经理每日至少5次开口营销，1次转推荐。",
        "title": "5. 强化专业能力，做好财富服务。<br>学习“存款+”产品攻略等材料，每周至少要为一位管户客户出具资产配置建议书（简易版也可）。全员开口营销，对每一位进店客户根据业务场景精准匹配产品。大堂经理每日至少5次开口营销，1次转推荐。",
        "source": "YUPS（资产配置）、DCRM（存款接力棒做方案）",
        "standard": "两个接口满足其一即完成：<br>1. 每周一资产配置使用次数＞0<br>2. 每周一存款接力棒特定时间做方案＞0",
        "need_evidence": 0,
    },
    6: {
        "name": "做好存量维护，落地营销线索",
        "desc": "开展存量客户维护，筛选系统沉睡客户、活期大额客户、存款到期客户、理财到期客户，开展面访、电话维护等，用好DCRM“存款接力棒”功能与“每日精选客户”线索。",
        "title": "6. 做好存量维护，落地营销线索。<br>开展存量客户维护，筛选系统沉睡客户、活期大额客户、存款到期客户、理财到期客户，开展面访、电话维护等，用好DCRM“存款接力棒”功能与“每日精选客户”线索。",
        "source": "YUPS（智能管户辅助）",
        "standard": "智能管户辅助使用次数＞0",
        "need_evidence": 0,
    },
    7: {
        "name": "丰富客户标签，及时建立台账",
        "desc": "管户人员每日至少在DCRM系统、企业微信中给5个客户打标签，对所有产生意向的存款和财富类客户，当日登记、当日建档、当日跟进。",
        "title": "7. 丰富客户标签，及时建立台账。<br>管户人员每日至少在DCRM系统、企业微信中给5个客户打标签，对所有产生意向的存款和财富类客户，当日登记、当日建档、当日跟进。",
        "source": "*无（默认√）*",
        "standard": "默认判定完成",
        "need_evidence": 0,
    },
    8: {
        "name": "积极外拓营销，抓住重点客群",
        "desc": "对代发工资客户重点维护，每周至少上门服务1家客户，积极推荐我行优质产品，动员其归拢资金到我行。对网点周边1公里的商户尽力维护营销，定期上门服务。",
        "title": "8. 积极外拓营销，抓住重点客群。<br>对代发工资客户重点维护，每周至少上门服务1家客户，积极推荐我行优质产品，动员其归拢资金到我行。对网点周边1公里的商户尽力维护营销，定期上门服务。",
        "source": "*无（默认√）*",
        "standard": "默认判定完成",
        "need_evidence": 0,
    },
    9: {
        "name": "立足网点特色，开展客户活动",
        "desc": "围绕节日主题、资产配置、子女教育等主题，因地制宜开展网点客户活动。",
        "title": "9. 立足网点特色，开展客户活动。<br>围绕节日主题、资产配置、子女教育等主题，因地制宜开展网点客户活动。",
        "source": "*无（默认√）*",
        "standard": "默认判定完成",
        "need_evidence": 0,
    },
    10: {
        "name": "加强全员联动，提升团队产能",
        "desc": "厅堂、柜面、客户经理岗位高效联动，柜面经理和大堂经理识别到高净值客户、大额动账资金客户要及时转介客户经理。",
        "title": "10. 加强全员联动，提升团队产能。<br>厅堂、柜面、客户经理岗位高效联动，柜面经理和大堂经理识别到高净值客户、大额动账资金客户要及时转介客户经理。",
        "source": "*无（默认√）*",
        "standard": "默认判定完成",
        "need_evidence": 0,
    },
}

API_ID_TO_TASK: Dict[str, int] = {
    API_ORG_DEPOSIT_RELAY: 2,
    API_ORG_FEATURED_TASKS: 2,
    API_ORG_FEATURED_MANAGERS: 2,
    API_ORG_AI_COACH: 4,
    API_ORG_ASSET_ALLOC: 5,
    API_ORG_RELAY_PLAN: 5,
    API_ORG_SMART_ACCOUNT: 6,
}

DEFAULT_COMPLETE_TASK_IDS = frozenset({1, 3, 7, 8, 9, 10})

_BEIJING_TZ = timezone(timedelta(hours=8))


def _beijing_today() -> date:
    """统一按东八区（UTC+8）获取当日日期，避免 UTC 容器在早间 0~8 点日期偏差。"""
    return datetime.now(_BEIJING_TZ).date()


def _configure_utf8_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8")
            except Exception:
                pass


def inject_context_params(request_body: Any, context_params: Optional[Dict[str, Any]]) -> Any:
    """将上下文参数递归注入请求载荷中（覆盖已定义的标量或列表占位字段，支持嵌套 data/queryData 结构）。"""
    if not context_params or not isinstance(request_body, dict):
        return request_body

    def _inject(obj: Any) -> Any:
        if isinstance(obj, dict):
            out: Dict[str, Any] = {}
            for k, v in obj.items():
                if k in context_params:
                    ctx_val = context_params[k]
                    if not isinstance(v, (dict, list)) or (isinstance(v, list) and isinstance(ctx_val, list)):
                        out[k] = ctx_val
                        continue
                out[k] = _inject(v)
            return out
        if isinstance(obj, list):
            return [_inject(item) for item in obj]
        return obj

    return _inject(json.loads(json.dumps(request_body)))


_SUCCESS_CODES = frozenset({"200", "0", "0000", "SUCCESS", "success"})


def _check_business_code(payload: Any) -> Tuple[bool, str]:
    """校验业务返回码（同时兼容 resCode/busCode 与 code 两种响应信封）。"""
    if not isinstance(payload, dict):
        return True, ""

    if "resCode" in payload and payload.get("resCode") is not None:
        res_code = str(payload.get("resCode")).strip()
        if res_code not in _SUCCESS_CODES:
            msg = str(payload.get("resMessage") or payload.get("message") or payload.get("msg") or "未知业务错误")
            return False, f"业务返回异常: resCode={res_code}, resMessage={msg}"
        bus_code = payload.get("busCode")
        if bus_code is not None and str(bus_code).strip() not in _SUCCESS_CODES:
            msg = str(payload.get("resMessage") or payload.get("message") or payload.get("msg") or "未知业务错误")
            return False, f"业务返回异常: busCode={bus_code}, resMessage={msg}"
        return True, ""

    biz_code = payload.get("code")
    if biz_code is not None and str(biz_code).strip() not in _SUCCESS_CODES:
        msg = payload.get("message") or payload.get("msg") or "未知业务错误"
        return False, f"业务返回异常: code={biz_code}, msg={msg}"
    return True, ""


def _extract_data_payload(api_res: Dict[str, Any]) -> Any:
    """从通用返回信封中提取业务 data 载荷（支持 dict 或 list）。"""
    raw = api_res.get("data", {})
    if isinstance(raw, dict) and "data" in raw:
        return raw.get("data")
    return raw


def _extract_data_dict(api_res: Dict[str, Any]) -> Dict[str, Any]:
    """从通用返回信封中提取业务 data 字典。"""
    payload = _extract_data_payload(api_res)
    return payload if isinstance(payload, dict) else {}


def _is_spec_unconfigured(spec: Dict[str, Any], apis_dir: Path) -> bool:
    """用纯标准库判断接口是否仍处于未配置占位状态（支持 api_envs.json 与环境变量覆盖）。"""
    raw_url = str(spec.get("url") or "").strip()
    service = str(spec.get("service") or "").strip()
    if service:
        svc_key = re.sub(r"[^A-Za-z0-9]+", "_", service).upper().strip("_")
        if svc_key and os.environ.get(f"SKILL_API_BASE_URL_{svc_key}", "").strip():
            return False
        raw_urls = os.environ.get("SKILL_API_BASE_URLS", "").strip()
        if raw_urls:
            try:
                urls_map = json.loads(raw_urls)
                if isinstance(urls_map, dict):
                    val = urls_map.get(service) or {str(k).lower(): v for k, v in urls_map.items()}.get(service.lower())
                    if val and str(val).strip():
                        return False
            except json.JSONDecodeError:
                pass

        envs_file = os.environ.get("SKILL_API_ENVS_FILE", "").strip()
        env_path = Path(envs_file) if envs_file else (apis_dir.parent / "api_envs.json")
        if env_path.is_file():
            try:
                env_cfg = json.loads(env_path.read_text(encoding="utf-8"))
                active_env = os.environ.get("SKILL_API_ENV", "").strip() or str(env_cfg.get("active_env") or "").strip()
                base_url = str(((env_cfg.get("envs") or {}).get(active_env) or {}).get(service) or "").strip()
                if base_url and not base_url.startswith("https://api.yourbank.com"):
                    return False
                if not base_url and raw_url.startswith(("http://", "https://")) and not raw_url.startswith("https://api.yourbank.com"):
                    return False
                return True
            except Exception:
                pass
        return not (raw_url.startswith(("http://", "https://")) and not raw_url.startswith("https://api.yourbank.com"))

    if os.environ.get("SKILL_API_BASE_URL", "").strip():
        return False
    return raw_url.startswith("https://api.yourbank.com")


def _to_number(value: Any, default: float = 0.0) -> float:
    try:
        return float(value) if value is not None else default
    except (TypeError, ValueError):
        return default


def invoke_api_caller_by_spec(
    api_id: str,
    apis_dir: Path,
    payload: Any = None,
    timeout: float = 15.0,
    ssl_verify_override: Optional[str] = None,
) -> Dict[str, Any]:
    """插拔式通过 `--api-id` 调用通用的 `./scripts/api_caller.py`。"""
    start = time.perf_counter()
    env = os.environ.copy()
    if ssl_verify_override is not None:
        env["SKILL_API_SSL_VERIFY"] = ssl_verify_override

    cmd = [
        sys.executable,
        "-B",
        str(API_CALLER_PATH),
        "--api-id",
        api_id,
        "--apis-dir",
        str(apis_dir),
        "--timeout",
        str(timeout),
    ]
    if payload is not None:
        cmd.extend(["--body", json.dumps(payload, ensure_ascii=False)])

    proc = subprocess.run(
        cmd,
        cwd=str(SKILL_ROOT),
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    elapsed_ms = round((time.perf_counter() - start) * 1000, 2)

    raw_stdout = (proc.stdout or "").strip()
    if not raw_stdout:
        return {
            "success": False,
            "status_code": 0,
            "data": None,
            "elapsed_ms": elapsed_ms,
            "error_type": "CALLER_PROCESS_ERROR",
            "error_message": (proc.stderr or f"api_caller.py 退出码 {proc.returncode} 且无输出")[:500],
            "is_mock": False,
        }

    try:
        caller_out = json.loads(raw_stdout)
    except json.JSONDecodeError as exc:
        return {
            "success": False,
            "status_code": 0,
            "data": None,
            "elapsed_ms": elapsed_ms,
            "error_type": "CALLER_OUTPUT_PARSE_ERROR",
            "error_message": f"无法解析 api_caller.py 输出: {exc}",
            "is_mock": False,
        }

    if not caller_out.get("ok"):
        return {
            "success": False,
            "status_code": caller_out.get("status_code") or 0,
            "data": None,
            "elapsed_ms": elapsed_ms,
            "error_type": caller_out.get("error_type", "API_ERROR"),
            "error_message": caller_out.get("error_message", "接口调用失败"),
            "error_detail": caller_out.get("error_detail", ""),
            "is_mock": False,
        }

    if "saved_to" in caller_out:
        saved_path = Path(caller_out["saved_to"])
        if not saved_path.is_absolute():
            saved_path = SKILL_ROOT / saved_path
        with saved_path.open("r", encoding="utf-8") as sf:
            response_data = json.load(sf)
    else:
        response_data = caller_out.get("data")

    biz_ok, biz_msg = _check_business_code(response_data)
    if not biz_ok:
        return {
            "success": False,
            "status_code": caller_out.get("status_code") or 200,
            "data": response_data,
            "elapsed_ms": elapsed_ms,
            "error_type": "BUSINESS_ERROR",
            "error_message": biz_msg,
            "is_mock": False,
        }

    return {
        "success": True,
        "status_code": caller_out.get("status_code") or 200,
        "data": response_data,
        "elapsed_ms": elapsed_ms,
        "error_type": "",
        "error_message": "",
        "is_mock": False,
    }


def fetch_spec_api(
    api_id: str,
    apis_dir: Path,
    context_params: Optional[Dict[str, Any]] = None,
    ssl_verify_override: Optional[str] = None,
    timeout: float = 15.0,
) -> Dict[str, Any]:
    """读取单接口 JSON 规范并委托 `api_caller.py` 发起真实 HTTP 请求（严禁回退样例数据）。"""
    spec_path = apis_dir / f"{api_id}.json"
    if not spec_path.is_file():
        return {
            "success": False,
            "status_code": 0,
            "data": None,
            "error_type": "CONFIG_ERROR",
            "error_message": f"未找到接口规范文件: {spec_path.as_posix()}",
            "is_mock": False,
        }

    spec = json.loads(spec_path.read_text(encoding="utf-8"))
    final_body = inject_context_params(spec.get("body", {}), context_params)

    if _is_spec_unconfigured(spec, apis_dir):
        return {
            "success": False,
            "status_code": 0,
            "data": None,
            "error_type": "PLACEHOLDER_UNCONFIGURED",
            "error_message": "接口地址尚未配置（暂定占位）",
            "is_mock": False,
        }

    api_res = invoke_api_caller_by_spec(
        api_id=api_id,
        apis_dir=apis_dir,
        payload=final_body,
        timeout=timeout,
        ssl_verify_override=ssl_verify_override,
    )

    if not api_res["success"] and api_res.get("error_type") == "DEPENDENCY_ERROR":
        raise RuntimeError(api_res.get("error_message") or "DEPENDENCY_ERROR: 缺少运行依赖")

    # 对查询类接口在超时或服务端/网络异常时最多额外重试 1 次；401/403/配置错误不重试
    if not api_res["success"]:
        status_code = api_res.get("status_code") or 0
        err_type = api_res.get("error_type", "")
        should_retry = (
            err_type in ("TIMEOUT", "REQUEST_ERROR")
            or (err_type == "HTTP_ERROR" and status_code not in (400, 401, 403, 404))
        )
        if should_retry:
            api_res = invoke_api_caller_by_spec(
                api_id=api_id,
                apis_dir=apis_dir,
                payload=final_body,
                timeout=timeout,
                ssl_verify_override=ssl_verify_override,
            )
            if not api_res["success"] and api_res.get("error_type") == "DEPENDENCY_ERROR":
                raise RuntimeError(api_res.get("error_message") or "DEPENDENCY_ERROR: 缺少运行依赖")

    return api_res


def _degraded_tag(api_res: Dict[str, Any]) -> str:
    del api_res
    return ""


def _make_task_result(
    task_id: int,
    *,
    status: int,
    complete_source: int,
    detail_info: str,
    txt_task: str = "",
    evidence_status: int = 0,
    evidence_files: Optional[List[Any]] = None,
) -> Dict[str, Any]:
    """构建与 YUPS 十件事明细表（detailList）及内部结构对齐的单项判定结果。"""
    meta = TASK_METADATA[task_id]
    files = list(evidence_files) if evidence_files else []
    norm_status = 1 if int(status) == 1 else 0
    return {
        "task_no": task_id,
        "task_id": task_id,
        "task_title": meta["name"],
        "task_desc": meta["desc"],
        "status": norm_status,
        "status_text": "🟢 已完成" if norm_status == 1 else "🟡 未完成",
        "complete_source": int(complete_source),
        "detail_info": detail_info,
        "txt_task": txt_task,
        "need_evidence": int(meta["need_evidence"]),
        "evidence_status": int(evidence_status),
        "evidence_files": files,
    }


def evaluate_task(task_id: int, api_map: Dict[str, Dict[str, Any]]) -> Dict[str, Any]:
    """
    判定网点主任视角下的十件事完成情况，返回与 YUPS 落库明细对齐的结构化字典。
    规则约定：单个接口重试后仍报错的，不向用户暴露技术错误，直接判定该接口结果为未完成；
    多接口“任一满足即完成”的事项（事项2、5），只要其余任一接口已完成，该事项仍判定为已完成（complete_source=2）；
    写入 txt_task 时仅汇总已实际调用且调通的接口结果（用中文分号“；”隔开），未调通接口不写入其中。
    """
    # 事项 1, 3, 7, 8, 9, 10：默认判定完成 (complete_source=1)
    if task_id in DEFAULT_COMPLETE_TASK_IDS:
        return _make_task_result(
            task_id,
            status=1,
            complete_source=1,
            detail_info="默认判定完成。",
        )

    # 事项 2：精选客户（机构总数>0，或客户经理列表任一人>0）或存款接力棒机构级>0，任一满足即完成
    if task_id == 2:
        r1 = api_map.get(API_ORG_DEPOSIT_RELAY, {"success": False})
        r2 = api_map.get(API_ORG_FEATURED_TASKS, {"success": False})
        r3 = api_map.get(API_ORG_FEATURED_MANAGERS, {"success": False})

        parts: List[str] = []
        txt_parts: List[str] = []
        any_ok = False

        if r2.get("success"):
            d2 = _extract_data_dict(r2)
            c2 = int(_to_number(d2.get("contactCount", d2.get("contactedFeaturedTaskCount", 0))))
            if c2 > 0:
                any_ok = True
            parts.append(f"精选客户机构今日已联系 {c2} 户{_degraded_tag(r2)}")
            txt_parts.append(f"本机构今日已联系精选客户任务数为{c2}")
        else:
            parts.append("精选客户机构已联系任务未完成")

        if API_ORG_FEATURED_MANAGERS in api_map:
            if r3.get("success"):
                payload3 = _extract_data_payload(r3)
                if isinstance(payload3, list):
                    mgrs = payload3
                elif isinstance(payload3, dict):
                    mgrs = payload3.get("records")
                    if not isinstance(mgrs, list):
                        mgrs = payload3.get("managerStats", [])
                else:
                    mgrs = []
                hit_mgrs = [
                    f"{m.get('userName') or m.get('ssoId') or m.get('ssold') or m.get('staffName') or m.get('staffId', '客户经理')}({int(_to_number(m.get('contactCount', m.get('contactedCount', 0))))}户)"
                    for m in (mgrs if isinstance(mgrs, list) else [])
                    if isinstance(m, dict) and _to_number(m.get("contactCount", m.get("contactedCount", 0))) > 0
                ]
                if hit_mgrs:
                    any_ok = True
                    parts.append(f"客户经理已联系已完成：{'、'.join(hit_mgrs)}{_degraded_tag(r3)}")
                else:
                    parts.append(f"客户经理每人已联系均<=0{_degraded_tag(r3)}")
            else:
                parts.append("客户经理每人已联系未完成")

        if API_ORG_DEPOSIT_RELAY in api_map:
            if r1.get("success"):
                d1 = _extract_data_dict(r1)
                c1 = int(_to_number(d1.get("num", d1.get("todayContactedCustomerCount", 0))))
                if c1 > 0:
                    any_ok = True
                parts.append(f"存款接力棒今日已联系 {c1} 户{_degraded_tag(r1)}")
                txt_parts.append(f"本机构今日已联系存款接力棒线索数为{c1}")
            else:
                parts.append("存款接力棒未完成")

        summary = "；".join(parts) + "。"
        return _make_task_result(
            task_id,
            status=1 if any_ok else 0,
            complete_source=2 if any_ok else 0,
            detail_info=summary,
            txt_task="；".join(txt_parts),
        )

    # 事项 4：DCRM-YM 网点智能陪练使用次数 > 0
    if task_id == 4:
        res = api_map.get(API_ORG_AI_COACH)
        if not res or not res.get("success"):
            return _make_task_result(
                task_id,
                status=0,
                complete_source=0,
                detail_info="网点智能陪练未查询到有效使用记录（未完成）。",
            )
        d4 = _extract_data_dict(res)
        cnt = int(_to_number(d4.get("cntTrain", d4.get("usageCount", 0))))
        txt = f"本机构今日智能陪练工具使用次数为{cnt}"
        if cnt > 0:
            return _make_task_result(
                task_id,
                status=1,
                complete_source=2,
                detail_info=f"网点智能陪练今日已使用 {cnt} 次。{_degraded_tag(res)}",
                txt_task=txt,
            )
        return _make_task_result(
            task_id,
            status=0,
            complete_source=0,
            detail_info=f"网点智能陪练今日使用 0 次（未完成，要求＞0）。{_degraded_tag(res)}",
            txt_task=txt,
        )

    # 事项 5：YUPS 资产配置使用次数 > 0 或 DCRM 特定时间内做方案 > 0，任一满足即完成
    if task_id == 5:
        r_asset = api_map.get(API_ORG_ASSET_ALLOC, {"success": False})
        r_plan = api_map.get(API_ORG_RELAY_PLAN, {"success": False})

        parts = []
        txt_parts = []
        any_ok = False

        if r_asset.get("success"):
            d_asset = _extract_data_dict(r_asset)
            c_asset = int(_to_number(d_asset.get("cnt", d_asset.get("usageCount", 0))))
            if c_asset > 0:
                any_ok = True
            parts.append(f"YM资产配置近一周使用 {c_asset} 次{_degraded_tag(r_asset)}")
            txt_parts.append(f"本机构近一周资产配置工具使用次数为{c_asset}")
        else:
            parts.append("YM资产配置未完成")

        if r_plan.get("success"):
            d_plan = _extract_data_dict(r_plan)
            c_plan = int(_to_number(d_plan.get("count", d_plan.get("planCreatedCount", 0))))
            if c_plan > 0:
                any_ok = True
            parts.append(f"DCRM存款接力棒近7天做方案 {c_plan} 次{_degraded_tag(r_plan)}")
            txt_parts.append(f"本机构近一周存款接力棒配置的产品方案数为{c_plan}")
        else:
            parts.append("DCRM存款接力棒近7天做方案未完成")

        summary = "；".join(parts) + "。"
        return _make_task_result(
            task_id,
            status=1 if any_ok else 0,
            complete_source=2 if any_ok else 0,
            detail_info=summary,
            txt_task="；".join(txt_parts),
        )

    # 事项 6：YUPS 智能管户辅助使用次数 > 0
    if task_id == 6:
        res = api_map.get(API_ORG_SMART_ACCOUNT)
        if not res or not res.get("success"):
            return _make_task_result(
                task_id,
                status=0,
                complete_source=0,
                detail_info="智能管户辅助未查询到有效使用记录（未完成）。",
            )
        d6 = _extract_data_dict(res)
        cnt = int(_to_number(d6.get("cnt", d6.get("usageCount", 0))))
        txt = f"本机构今日智能管户辅助工具使用次数为{cnt}"
        if cnt > 0:
            return _make_task_result(
                task_id,
                status=1,
                complete_source=2,
                detail_info=f"智能管户辅助今日已使用 {cnt} 次。{_degraded_tag(res)}",
                txt_task=txt,
            )
        return _make_task_result(
            task_id,
            status=0,
            complete_source=0,
            detail_info=f"智能管户辅助今日使用 0 次（未完成，要求＞0）。{_degraded_tag(res)}",
            txt_task=txt,
        )

    return _make_task_result(
        task_id,
        status=0,
        complete_source=0,
        detail_info="暂无匹配规则数据",
    )


def _extract_ten_task_statuses(results: List[Dict[str, Any]]) -> List[int]:
    """按 1~10 项顺序提取长度为 10 的 0/1 状态列表。"""
    res_map = {int(r.get("task_no") or r.get("task_id")): r for r in results}
    return [
        1 if int((res_map.get(tid) or {}).get("status", 0)) == 1 else 0
        for tid in range(1, 11)
    ]


def generate_deposit_form_result(results: List[Dict[str, Any]]) -> str:
    """生成网点主任视角的固定十项状态结果：<result><depositForm>[...]</depositForm></result>（0未完成，1已完成）。"""
    statuses = _extract_ten_task_statuses(results)
    return f"<result><depositForm>[{','.join(str(s) for s in statuses)}]</depositForm></result>"


def generate_ten_tasks_output(results: List[Dict[str, Any]]) -> str:
    """生成网点主任十件事最终输出：<result><depositForm> 标签 + 真实完成项统计与下一步提示。"""
    statuses = _extract_ten_task_statuses(results)
    deposit_form = f"<result><depositForm>[{','.join(str(s) for s in statuses)}]</depositForm></result>"
    completed_cnt = sum(statuses)
    pending_cnt = len(statuses) - completed_cnt
    return (
        f"{deposit_form}\n\n"
        f"【触客提示】已完成。\n"
        f"当前十件事状态为：已完成 {completed_cnt} 项、未完成 {pending_cnt} 项。\n\n"
        f"下一步可选：\n\n"
        f"- 发送 “汇总今日完成情况”"
    )


def generate_director_markdown_report(
    results: List[Dict[str, Any]],
    org_name: str,
    query_date: str,
) -> str:
    """生成网点主任视角的三列表格 Markdown 卡片（不含数据来源与完成标准列）。"""
    total_tasks = 10
    passed_count = sum(1 for r in results if int(r.get("status", 0)) == 1)
    pct = int((passed_count / total_tasks) * 100)

    bar_len = 10
    filled = int(bar_len * (passed_count / total_tasks))
    bar = "█" * filled + "░" * (bar_len - filled)

    lines = [
        "### 📋 【网点每日必办十件事·触客提醒】",
        (
            f"> **角色识别**：网点主任 &nbsp;|&nbsp; **机构**：{org_name} &nbsp;|&nbsp; **日期**：{query_date} "
            f"&nbsp;|&nbsp; **综合完成进度**：`{bar}` **{passed_count} / {total_tasks}** 项已完成（{pct}%）"
        ),
        "",
        "| “红字网点”每日必办十件事 | 今日完成情况 | 接口提取明细 / 触客督促提示 |",
        "| :--- | :---: | :--- |",
    ]

    res_map = {int(r.get("task_no") or r.get("task_id")): r for r in results}
    for tid in range(1, 11):
        meta = TASK_METADATA[tid]
        r = res_map.get(tid, {})
        lines.append(
            f"| {meta['title']} | {r.get('status_text', '⚪ 未配置')} | {r.get('detail_info', '未检测到判定结果')} |"
        )

    lines.extend(["", "---", "💡 **今日触客与督办建议**："])
    tips = [r for r in results if int(r.get("status", 0)) != 1]
    if tips:
        for idx, item in enumerate(tips, 1):
            tno = item.get("task_no") or item.get("task_id")
            lines.append(f"{idx}. **[事项 {tno}]** {item.get('detail_info', '')}")
    else:
        lines.append("🎉 今日必办十件事已全部完成！")

    return "\n".join(lines)


def generate_deposit_relay_form_result(relay_uncontacted_res: Dict[str, Any]) -> str:
    """生成未联系定期到期客户详情表单：<result><depositRelayForm>[...]</depositRelayForm></result>。"""
    items: List[Dict[str, str]] = []
    if relay_uncontacted_res and relay_uncontacted_res.get("success"):
        payload = _extract_data_payload(relay_uncontacted_res)
        if isinstance(payload, list):
            records = payload
        elif isinstance(payload, dict):
            records = payload.get("records")
            if not isinstance(records, list):
                records = []
        else:
            records = []
        for rec in records:
            if not isinstance(rec, dict):
                continue
            lvl = rec.get("crbalLvl") or ""
            name = rec.get("custName") or ""
            items.append({
                "crbalLvl": str(lvl),
                "custName": str(name),
            })
    return f"<result><depositRelayForm>{json.dumps(items, ensure_ascii=False, indent=2)}</depositRelayForm></result>"


def _format_wan_yuan(raw_crbal: Any) -> str:
    """将到期金额汇总格式化为 'x万元'（空/null 统一显示为 '0万元'）。"""
    if raw_crbal is None:
        return "0万元"
    text = str(raw_crbal).strip()
    if not text or text.lower() == "null":
        return "0万元"
    if text.endswith(("万元", "元")):
        return text
    return f"{text}万元"


def format_featured_report(featured_res: Dict[str, Any], *, is_org: bool = False) -> str:
    """按预设话术输出个人级 (ZHDCRMXX9804572076) 或机构级 (ZHDCRMXX7182168734) 精选客户完成情况。"""
    prefix = "您所在机构" if is_org else "您"
    if featured_res and featured_res.get("success"):
        d = _extract_data_dict(featured_res)
        if "contactCount" in d or "allCount" in d:
            done_cnt = int(_to_number(d.get("contactCount", 0)))
            all_cnt = int(_to_number(d.get("allCount", done_cnt)))
        else:
            done_cnt = int(_to_number(d.get("contactedFeaturedTaskCount", 0)))
            pending_cnt = int(_to_number(d.get("pendingFeaturedTaskCount", 0)))
            all_cnt = done_cnt + pending_cnt
        return f"{prefix}今日总精选客户任务数为{all_cnt}，已联系精选客户任务数为{done_cnt}"
    return f"{prefix}今日精选客户{MSG_API_UNAVAILABLE}"


def format_deposit_relay_report(relay_res: Dict[str, Any], *, is_org: bool = False) -> str:
    """按预设话术输出个人级 (ZHDCRMXX9538096809) 或机构级 (ZHDCRMXX2659922844) 存款接力棒完成情况。"""
    prefix = "您所在机构" if is_org else "您"
    if relay_res and relay_res.get("success"):
        d = _extract_data_dict(relay_res)
        num = int(_to_number(d.get("num", d.get("handledCount", d.get("todayContactedCustomerCount", 0)))))
        crbal_str = _format_wan_yuan(d.get("totalCrbal"))
        return f"{prefix}今日到期已联系线索数为{num}，到期金额汇总为{crbal_str}"
    return f"{prefix}今日存款接力棒{MSG_API_UNAVAILABLE}"


def generate_personal_summary_report(
    relay_res: Dict[str, Any],
    featured_res: Dict[str, Any],
    org_name: str = "",
    staff_id: str = "",
    query_date: str = "",
    role_label: str = "",
    *,
    is_org: bool = False,
) -> str:
    """并列输出精选客户与存款接力棒两项标准话术（不含用户角色）。"""
    del org_name, staff_id, query_date, role_label
    return "\n".join([
        format_featured_report(featured_res, is_org=is_org),
        format_deposit_relay_report(relay_res, is_org=is_org),
    ])


generate_manager_markdown_report = generate_personal_summary_report


def detect_user_intent(question: str = "", explicit_intent: str = "auto") -> str:
    """根据显式 --intent 或自然语言提问语义识别业务问题意图（覆盖全部个人级与机构级预设问题）。"""
    if explicit_intent and explicit_intent != "auto":
        return "personal_summary" if explicit_intent == "manager_summary" else explicit_intent
    q = (question or "").strip()
    if not q:
        return "auto"

    norm = re.sub(r"[\s，。？！、,.?!：:；;“”\"'‘’（）()]+", "", q).lower()

    # 1. 必办十件事
    if any(k in norm for k in ("十件事", "10件事", "十项", "10项", "必办", "红字网点", "depositform")):
        return "ten_tasks"

    # 2. 定期到期未联系客户名单详情
    uncontacted_action_markers = (
        "未联系", "待联系", "没联系", "还没联系", "尚未联系", "未触达", "待触达",
        "未跟进", "待跟进", "待回访", "需要联系", "要联系", "联系谁", "回访谁",
        "找谁", "给谁打", "名单", "列表", "明细", "详情", "depositrelayform",
    )
    uncontacted_subject_markers = ("定期", "到期", "存单", "客户", "接力棒", "有哪些", "哪几个", "哪几位", "谁")
    if any(a in norm for a in uncontacted_action_markers) and any(s in norm for s in uncontacted_subject_markers):
        return "deposit_relay_uncontacted"
    if any(p in norm for p in ("有哪些定期", "哪些定期", "哪些到期", "哪些客户", "定期有哪些", "到期有哪些")):
        return "deposit_relay_uncontacted"

    # 判断是否指定“机构/所有客户经理”口径
    is_org_scope = (
        any(m in norm for m in (
            "所有客户经理", "全部客户经理", "全行", "全网点", "机构下", "本机构",
            "所在机构", "网点下", "支行下", "全辖", "客户经理的", "每名客户经理",
            "每位客户经理", "全体客户经理", "各客户经理", "机构整体", "机构精选", "机构存款",
        ))
        or bool(re.search(r"[a-z0-9\u4e00-\u9fa5]{1,12}(机构|支行|网点)(下|内|所有|全部|今日|的)?", norm))
    )

    has_featured = any(k in norm for k in ("精选",))
    has_relay = any(k in norm for k in ("接力棒", "定期到期已联系"))

    # 3. 精选客户 与 存款接力棒：区分单问 vs 合问、机构级 vs 个人级
    if has_featured and has_relay:
        return "org_summary" if is_org_scope else "personal_summary"
    if has_featured:
        return "org_featured" if is_org_scope else "personal_featured"
    if has_relay:
        return "org_deposit_relay" if is_org_scope else "personal_deposit_relay"

    # 4. 泛化网点完成情况归入十件事；泛化触客/金额问句归入对应个人级查询
    if any(k in norm for k in ("网点", "支行", "每日")) and not any(k in norm for k in ("定期", "到期")):
        return "ten_tasks"

    if any(k in norm for k in ("金额", "到期金额")):
        return "org_deposit_relay" if is_org_scope else "personal_deposit_relay"

    if any(k in norm for k in ("已联系", "触客", "触达", "多少客户", "多少户", "多少个", "完成情况", "完成度")):
        return "org_summary" if is_org_scope else "personal_summary"

    if any(k in norm for k in ("定期", "到期")):
        return "deposit_relay_uncontacted"

    return "auto"


def resolve_effective_intent(role_kind: str, resolved_intent: str) -> str:
    """角色确定后，结合识别到的问题意图确定最终执行分支（客户经理越权问机构级或十件事时返回无权限）。"""
    if resolved_intent == "deposit_relay_uncontacted":
        return "deposit_relay_uncontacted"

    if role_kind == "director":
        if resolved_intent in (
            "personal_featured",
            "personal_deposit_relay",
            "org_featured",
            "org_deposit_relay",
            "personal_summary",
            "org_summary",
            "ten_tasks",
        ):
            return resolved_intent
        if resolved_intent == "manager_summary":
            return "personal_summary"
        return "ten_tasks"

    # 客户经理仅可执行个人级三个分支；误问机构级或十件事时统一返回无权限提示
    if resolved_intent in ("ten_tasks", "org_featured", "org_deposit_relay", "org_summary"):
        return "permission_denied"
    if resolved_intent == "personal_featured":
        return "personal_featured"
    if resolved_intent == "personal_deposit_relay":
        return "personal_deposit_relay"
    return "personal_summary"


def _extract_envelope_status(api_res: Dict[str, Any]) -> Tuple[Optional[str], str]:
    """从业务返回信封（或 error_detail JSON）中提取 resCode 与 resMessage。"""
    raw = api_res.get("data")
    if not isinstance(raw, dict):
        detail = api_res.get("error_detail")
        if isinstance(detail, str) and detail.strip().startswith("{"):
            try:
                parsed = json.loads(detail)
                if isinstance(parsed, dict):
                    raw = parsed
            except json.JSONDecodeError:
                raw = None
    if not isinstance(raw, dict):
        return None, ""
    res_code = raw.get("resCode")
    res_code_str = str(res_code).strip() if res_code is not None else None
    res_msg = str(raw.get("resMessage") or raw.get("message") or raw.get("msg") or "").strip()
    return res_code_str, res_msg


def _classify_featured_probe_role(probe_res: Dict[str, Any]) -> str:
    """
    依据精选客户机构级接口返回值判定用户角色与异常状态：
      - resCode="0"（或 0） -> director（网点主任）
      - resCode=3200（或非 0）且 resMessage 含 "当前用户非营销人角色" -> manager（客户经理）
      - resCode=3200（或非 0）且 resMessage 含 "错误的员工号" -> invalid_staff
      - resCode=3200（或非 0）且 resMessage 含 "找不到eimo机构号对应dcrm机构号" -> invalid_org
      - resCode=3200（或非 0）其他业务异常 -> invalid_input
      - 无 resCode 且请求失败 -> unavailable
    """
    res_code, res_msg = _extract_envelope_status(probe_res)
    if res_code is not None:
        if res_code in _SUCCESS_CODES:
            return "director"
        norm_msg = re.sub(r"\s+", "", res_msg).lower()
        if "非营销人角色" in res_msg:
            return "manager"
        if "错误的员工号" in res_msg:
            return "invalid_staff"
        if "找不到eimo机构号对应dcrm机构号" in norm_msg:
            return "invalid_org"
        return "invalid_input"
    if probe_res.get("success"):
        return "director"
    return "unavailable"


_INVALID_INPUT_PROMPT_MAP: Dict[str, Tuple[str, str]] = {
    "invalid_staff": ("INVALID_STAFF_ROLE", MSG_INVALID_STAFF_ROLE),
    "invalid_org": ("INVALID_ORG_INFO", MSG_INVALID_ORG),
    "invalid_input": ("INVALID_INPUT_INFO", MSG_INVALID_USER_OR_ORG),
}


def _resolve_invalid_input_error(role_kind: str) -> Optional[Tuple[str, str]]:
    """将员工号 / 机构号异常枚举映射为 (error_type, 标准对外提示语)。"""
    return _INVALID_INPUT_PROMPT_MAP.get(role_kind)


def _to_compact_date(raw_date: str) -> str:
    """将日期字符串标准化为 8 位紧凑格式 YYYYMMDD（如 2026-12-09 -> 20261209）。"""
    digits = re.sub(r"[^0-9]", "", raw_date or "")
    if len(digits) >= 8:
        return digits[:8]
    return _beijing_today().strftime("%Y%m%d")


def _parse_exec_sts_value(raw: Any) -> Optional[List[int]]:
    """将 codExecSts / depositForm 解析为长度为 10 的 0/1 状态列表。"""
    if isinstance(raw, list) and len(raw) == 10:
        return [1 if int(_to_number(v)) == 1 else 0 for v in raw]
    if isinstance(raw, str):
        m = re.search(r"\[([01,\s]+)\]", raw)
        if m:
            parsed_arr = [int(x.strip()) for x in m.group(1).split(",") if x.strip() in ("0", "1")]
            if len(parsed_arr) == 10:
                return parsed_arr
    return None


def _build_results_from_statuses(
    raw_statuses: List[int],
    detail_items: Any = None,
) -> List[Dict[str, Any]]:
    """基于长度为 10 的状态数组与可选明细列表构建统一 1~10 项判定结果。"""
    detail_map: Dict[int, Dict[str, Any]] = {}
    if isinstance(detail_items, list):
        for entry in detail_items:
            if isinstance(entry, dict):
                tid_val = (
                    entry.get("idTask")
                    or entry.get("taskNo")
                    or entry.get("task_no")
                    or entry.get("taskId")
                    or entry.get("task_id")
                )
                if tid_val is not None:
                    detail_map[int(_to_number(tid_val))] = entry

    results: List[Dict[str, Any]] = []
    for tid in range(1, 11):
        st = raw_statuses[tid - 1]
        entry = detail_map.get(tid, {})
        raw_src = entry.get("codCompleteSts") or entry.get("completeSource") or entry.get("complete_source")
        if raw_src is not None:
            complete_src = int(_to_number(raw_src))
        else:
            complete_src = 1 if (st == 1 and tid in DEFAULT_COMPLETE_TASK_IDS) else (2 if st == 1 else 0)
        txt_task = str(entry.get("txtTask") or "").strip()
        detail_info = str(entry.get("detailInfo") or entry.get("detail_info") or txt_task or "已从数据库读取今日十件事记录。")
        results.append(
            _make_task_result(
                tid,
                status=st,
                complete_source=complete_src,
                detail_info=detail_info,
                txt_task=txt_task,
            )
        )
    return results


def _build_add_detail_list(results: List[Dict[str, Any]]) -> List[Dict[str, str]]:
    """构建 YUPS 十件事新增接口 (/api/skill/deposit/remind/add) 所需的 01~10 明细列表。"""
    res_map = {int(r.get("task_no") or r.get("task_id")): r for r in results}
    detail_list: List[Dict[str, str]] = []
    for tid in range(1, 11):
        r = res_map.get(tid, {})
        status = 1 if int(r.get("status", 0)) == 1 else 0
        # 规则：默认完成项 (01/03/07/08/09/10) 固定 codCompleteSts="01"；
        # 需接口判定项 (02/04/05/06) 无论完成与否均固定 codCompleteSts="02"，完成状态由 indComplete 表达
        cod_complete_sts = "01" if tid in DEFAULT_COMPLETE_TASK_IDS else "02"
        entry: Dict[str, str] = {
            "idTask": f"{tid:02d}",
            "indComplete": str(status),
            "codCompleteSts": cod_complete_sts,
        }
        txt_task = str(r.get("txt_task") or "").strip()
        if txt_task:
            entry["txtTask"] = txt_task
        detail_list.append(entry)
    return detail_list


def _parse_db_query_response(db_res: Dict[str, Any]) -> Tuple[bool, Optional[List[Dict[str, Any]]]]:
    """解析 YUPS 十件事查询接口响应（优先匹配 data.records[0].codExecSts）；已有完整 10 项记录则返回 (True, results)。"""
    if not db_res or not db_res.get("success"):
        return False, None

    d = _extract_data_dict(db_res)
    if not d:
        return False, None
    if d.get("exists") is False or d.get("hasRecord") is False:
        return False, None

    records = d.get("records")
    if isinstance(records, list):
        for rec in records:
            if not isinstance(rec, dict):
                continue
            sts_arr = _parse_exec_sts_value(rec.get("codExecSts"))
            if sts_arr is not None:
                return True, _build_results_from_statuses(sts_arr, rec.get("detailList"))
        return False, None

    direct_sts = _parse_exec_sts_value(d.get("codExecSts") or d.get("taskStatuses") or d.get("statuses") or d.get("depositForm"))
    detail_items = d.get("detailList") or d.get("details") or d.get("items")
    if direct_sts is not None:
        return True, _build_results_from_statuses(direct_sts, detail_items)

    if isinstance(detail_items, list) and len(detail_items) >= 10:
        by_tid: Dict[int, Dict[str, Any]] = {}
        for entry in detail_items:
            if not isinstance(entry, dict):
                continue
            tid_val = entry.get("idTask") or entry.get("taskNo") or entry.get("task_no") or entry.get("taskId") or entry.get("task_id")
            if tid_val is not None:
                tid_int = int(_to_number(tid_val))
                if 1 <= tid_int <= 10:
                    by_tid[tid_int] = entry
        if len(by_tid) == 10:
            raw_sts = [
                1 if int(_to_number(by_tid[tid].get("indComplete", by_tid[tid].get("status", 0)))) == 1 else 0
                for tid in range(1, 11)
            ]
            return True, _build_results_from_statuses(raw_sts, detail_items)

    return False, None


def _unwrap_response_payload(raw_payload: Any) -> Dict[str, Any]:
    """兼容直接接口报文与 api_caller.py 输出信封两种结构。"""
    if isinstance(raw_payload, dict) and "ok" in raw_payload:
        if not raw_payload.get("ok"):
            return {
                "success": False,
                "status_code": raw_payload.get("status_code") or 0,
                "error_type": raw_payload.get("error_type", "API_ERROR"),
                "error_message": raw_payload.get("error_message", "接口调用失败"),
                "error_detail": raw_payload.get("error_detail", ""),
                "is_mock": False,
            }
        inner = raw_payload.get("data")
        biz_ok, biz_msg = _check_business_code(inner)
        if not biz_ok:
            return {
                "success": False,
                "status_code": raw_payload.get("status_code") or 200,
                "data": inner,
                "error_type": "BUSINESS_ERROR",
                "error_message": biz_msg,
                "is_mock": False,
            }
        return {
            "success": True,
            "status_code": raw_payload.get("status_code") or 200,
            "data": inner,
            "is_mock": False,
        }

    biz_ok, biz_msg = _check_business_code(raw_payload)
    if not biz_ok:
        return {
            "success": False,
            "status_code": 200,
            "data": raw_payload,
            "error_type": "BUSINESS_ERROR",
            "error_message": biz_msg,
            "is_mock": False,
        }
    return {"success": True, "status_code": 200, "data": raw_payload, "is_mock": False}


def _make_prompt_error_result(
    *,
    error_type: str,
    prompt_msg: str,
    role_label: str,
    intent_name: str,
    runtime_ctx_summary: Dict[str, Any],
    probe_res: Dict[str, Any],
    apis: Dict[str, Dict[str, Any]],
) -> Dict[str, Any]:
    """构建带标准提示话术的中断返回结构（handled_prompt=True，隐藏底层技术异常）。"""
    return {
        "ok": False,
        "handled_prompt": True,
        "error_type": error_type,
        "role": role_label,
        "intent": intent_name,
        "runtime_context": runtime_ctx_summary,
        "probe": {API_ORG_FEATURED_TASKS: probe_res},
        "apis": apis,
        "markdown": prompt_msg,
        "output": prompt_msg,
    }


def _check_single_api_failure(
    api_res: Dict[str, Any],
    *,
    role_label: str,
    intent_name: str,
    runtime_ctx_summary: Dict[str, Any],
    probe_res: Dict[str, Any],
    apis: Dict[str, Dict[str, Any]],
) -> Optional[Dict[str, Any]]:
    """检查非十件事单查询分支接口状态：区分员工号异常 / 机构号异常 / 其他入参异常与网络/HTTP不可用。"""
    invalid_err = _resolve_invalid_input_error(_classify_featured_probe_role(api_res))
    if invalid_err is not None:
        err_type, prompt_msg = invalid_err
        return _make_prompt_error_result(
            error_type=err_type,
            prompt_msg=prompt_msg,
            role_label=role_label,
            intent_name=intent_name,
            runtime_ctx_summary=runtime_ctx_summary,
            probe_res=probe_res,
            apis=apis,
        )
    if not api_res.get("success"):
        return _make_prompt_error_result(
            error_type="API_UNAVAILABLE",
            prompt_msg=MSG_API_UNAVAILABLE,
            role_label=role_label,
            intent_name=intent_name,
            runtime_ctx_summary=runtime_ctx_summary,
            probe_res=probe_res,
            apis=apis,
        )
    return None


def _run_personal_uncontacted_flow(
    apis_dir: Path,
    context_params: Dict[str, Any],
    runtime_ctx_summary: Dict[str, Any],
    probe_res: Dict[str, Any],
    role_label: str,
    *,
    ssl_verify_override: Optional[str],
    timeout: float,
) -> Dict[str, Any]:
    """网点主任与客户经理共用的定期到期未联系客户详情查询分支 (ZHDCRMXX1970371710)。"""
    r_uncontacted = fetch_spec_api(
        API_MGR_DEPOSIT_RELAY_UNCONTACTED,
        apis_dir,
        context_params=context_params,
        ssl_verify_override=ssl_verify_override,
        timeout=timeout,
    )
    err_out = _check_single_api_failure(
        r_uncontacted,
        role_label=role_label,
        intent_name="deposit_relay_uncontacted",
        runtime_ctx_summary=runtime_ctx_summary,
        probe_res=probe_res,
        apis={API_MGR_DEPOSIT_RELAY_UNCONTACTED: r_uncontacted},
    )
    if err_out is not None:
        return err_out
    relay_form = generate_deposit_relay_form_result(r_uncontacted)
    return {
        "ok": True,
        "role": role_label,
        "intent": "deposit_relay_uncontacted",
        "runtime_context": runtime_ctx_summary,
        "probe": {API_ORG_FEATURED_TASKS: probe_res},
        "personal_apis": {API_MGR_DEPOSIT_RELAY_UNCONTACTED: r_uncontacted},
        "deposit_relay_form": relay_form,
        "markdown": relay_form,
        "output": relay_form,
    }


def _run_featured_only_flow(
    apis_dir: Path,
    context_params: Dict[str, Any],
    runtime_ctx_summary: Dict[str, Any],
    probe_res: Dict[str, Any],
    role_label: str,
    *,
    is_org: bool,
    ssl_verify_override: Optional[str],
    timeout: float,
) -> Dict[str, Any]:
    """查询精选客户完成情况（个人级调 ZHDCRMXX9804572076；机构级直接复用探测结果 ZHDCRMXX7182168734）。"""
    if is_org:
        target_api = API_ORG_FEATURED_TASKS
        r_featured = probe_res
        intent_name = "org_featured"
    else:
        target_api = API_MGR_FEATURED_TASKS
        r_featured = fetch_spec_api(
            API_MGR_FEATURED_TASKS,
            apis_dir,
            context_params=context_params,
            ssl_verify_override=ssl_verify_override,
            timeout=timeout,
        )
        intent_name = "personal_featured"

    err_out = _check_single_api_failure(
        r_featured,
        role_label=role_label,
        intent_name=intent_name,
        runtime_ctx_summary=runtime_ctx_summary,
        probe_res=probe_res,
        apis={target_api: r_featured},
    )
    if err_out is not None:
        return err_out

    text = format_featured_report(r_featured, is_org=is_org)
    return {
        "ok": True,
        "role": role_label,
        "intent": intent_name,
        "runtime_context": runtime_ctx_summary,
        "probe": {API_ORG_FEATURED_TASKS: probe_res},
        "apis": {target_api: r_featured},
        "markdown": text,
        "output": text,
    }


def _run_deposit_relay_only_flow(
    apis_dir: Path,
    context_params: Dict[str, Any],
    runtime_ctx_summary: Dict[str, Any],
    probe_res: Dict[str, Any],
    role_label: str,
    *,
    is_org: bool,
    ssl_verify_override: Optional[str],
    timeout: float,
) -> Dict[str, Any]:
    """查询存款接力棒完成情况（个人级调 ZHDCRMXX9538096809；机构级调 ZHDCRMXX2659922844）。"""
    target_api = API_ORG_DEPOSIT_RELAY if is_org else API_MGR_DEPOSIT_RELAY
    intent_name = "org_deposit_relay" if is_org else "personal_deposit_relay"
    r_relay = fetch_spec_api(
        target_api,
        apis_dir,
        context_params=context_params,
        ssl_verify_override=ssl_verify_override,
        timeout=timeout,
    )
    err_out = _check_single_api_failure(
        r_relay,
        role_label=role_label,
        intent_name=intent_name,
        runtime_ctx_summary=runtime_ctx_summary,
        probe_res=probe_res,
        apis={target_api: r_relay},
    )
    if err_out is not None:
        return err_out

    text = format_deposit_relay_report(r_relay, is_org=is_org)
    return {
        "ok": True,
        "role": role_label,
        "intent": intent_name,
        "runtime_context": runtime_ctx_summary,
        "probe": {API_ORG_FEATURED_TASKS: probe_res},
        "apis": {target_api: r_relay},
        "markdown": text,
        "output": text,
    }


def _run_combined_summary_flow(
    apis_dir: Path,
    context_params: Dict[str, Any],
    runtime_ctx_summary: Dict[str, Any],
    probe_res: Dict[str, Any],
    role_label: str,
    *,
    is_org: bool,
    ssl_verify_override: Optional[str],
    timeout: float,
) -> Dict[str, Any]:
    """兼容同时询问精选客户与存款接力棒完成情况的组合汇总分支。"""
    if is_org:
        featured_api = API_ORG_FEATURED_TASKS
        relay_api = API_ORG_DEPOSIT_RELAY
        intent_name = "org_summary"
        r_featured = probe_res
    else:
        featured_api = API_MGR_FEATURED_TASKS
        relay_api = API_MGR_DEPOSIT_RELAY
        intent_name = "personal_summary"
        r_featured = fetch_spec_api(
            featured_api,
            apis_dir,
            context_params=context_params,
            ssl_verify_override=ssl_verify_override,
            timeout=timeout,
        )

    r_relay = fetch_spec_api(
        relay_api,
        apis_dir,
        context_params=context_params,
        ssl_verify_override=ssl_verify_override,
        timeout=timeout,
    )
    apis_pair = {relay_api: r_relay, featured_api: r_featured}
    invalid_err = (
        _resolve_invalid_input_error(_classify_featured_probe_role(r_featured))
        or _resolve_invalid_input_error(_classify_featured_probe_role(r_relay))
    )
    if invalid_err is not None:
        err_type, prompt_msg = invalid_err
        return _make_prompt_error_result(
            error_type=err_type,
            prompt_msg=prompt_msg,
            role_label=role_label,
            intent_name=intent_name,
            runtime_ctx_summary=runtime_ctx_summary,
            probe_res=probe_res,
            apis=apis_pair,
        )
    if not r_featured.get("success") and not r_relay.get("success"):
        return _make_prompt_error_result(
            error_type="API_UNAVAILABLE",
            prompt_msg=MSG_API_UNAVAILABLE,
            role_label=role_label,
            intent_name=intent_name,
            runtime_ctx_summary=runtime_ctx_summary,
            probe_res=probe_res,
            apis=apis_pair,
        )
    text = generate_personal_summary_report(
        relay_res=r_relay,
        featured_res=r_featured,
        is_org=is_org,
    )
    return {
        "ok": True,
        "role": role_label,
        "intent": intent_name,
        "runtime_context": runtime_ctx_summary,
        "probe": {API_ORG_FEATURED_TASKS: probe_res},
        "apis": apis_pair,
        "markdown": text,
        "output": text,
    }


def run_role_aware_workflow(
    apis_dir: Path,
    context_params: Dict[str, Any],
    ssl_verify_override: Optional[str] = None,
    timeout: float = 15.0,
    record_id: str = "",
    intent: str = "auto",
    question: str = "",
) -> Dict[str, Any]:
    """
    先探测确定用户角色，再匹配预设问题（或近义问法）调用对应真实接口按模板原样返回：
      Step 1: 探测精选线索机构级接口 ZHDCRMXX7182168734 (dcrm_org_featured_task_count)
        - resCode="0" -> 网点主任（可用全部分支）
        - resCode=3200 且 resMessage 含 "当前用户非营销人角色" -> 客户经理（可用个人级 3 分支）
        - resCode=3200 且 resMessage 含 "错误的员工号" -> 终止并输出 "您当前角色无法查询相关内容，请联系对应角色人员使用"
        - resCode=3200 且 resMessage 含 "找不到eimo机构号对应dcrm机构号" -> 终止并输出 "机构信息有误，请稍后重试"
        - 其他 resCode=3200 -> 直接终止并输出 "员工或机构信息有误，请稍后重试。"
      Step 2: 角色确定后按问题意图分流（ten_tasks / deposit_relay_uncontacted /
              personal_featured / personal_deposit_relay / org_featured / org_deposit_relay /
              personal_summary / org_summary）。
    """
    resolved_intent = detect_user_intent(question, intent)

    org_name = str(context_params.get("orgName") or "").strip()
    org_id = str(context_params.get("orgId") or "").strip()
    sso_id = str(context_params.get("staffId") or "").strip()
    query_date = str(context_params.get("queryDate") or _beijing_today().isoformat())
    display_org = org_name or org_id

    runtime_ctx_summary = {
        "questionId": context_params.get("questionId"),
        "usap": context_params.get("usap"),
        "eimoOrgNo": context_params.get("eimoOrgNo"),
        "idUsap": context_params.get("idUsap"),
        "codEimoOrg": context_params.get("codEimoOrg"),
        "orgId": org_id,
        "staffId": sso_id,
        "queryDate": query_date,
        "intent": resolved_intent,
    }

    if not context_params.get("idUsap") or not context_params.get("codEimoOrg"):
        if not context_params.get("idUsap") and not context_params.get("codEimoOrg"):
            missing_type, prompt_msg = "MISSING_REQUIRED_PARAMS", MSG_INVALID_USER_OR_ORG
        elif not context_params.get("idUsap"):
            missing_type, prompt_msg = "MISSING_STAFF_ID", MSG_INVALID_STAFF_ROLE
        else:
            missing_type, prompt_msg = "MISSING_ORG_ID", MSG_INVALID_ORG
        return {
            "ok": False,
            "handled_prompt": True,
            "error_type": missing_type,
            "role": "未知",
            "runtime_context": runtime_ctx_summary,
            "markdown": prompt_msg,
            "output": prompt_msg,
        }

    r_probe_featured = fetch_spec_api(
        API_ORG_FEATURED_TASKS,
        apis_dir,
        context_params=context_params,
        ssl_verify_override=ssl_verify_override,
        timeout=timeout,
    )
    role_kind = _classify_featured_probe_role(r_probe_featured)

    # 异常情况：错误的员工号 / 找不到eimo机构号对应dcrm机构号 等
    invalid_err = _resolve_invalid_input_error(role_kind)
    if invalid_err is not None:
        err_type, prompt_msg = invalid_err
        return {
            "ok": False,
            "handled_prompt": True,
            "error_type": err_type,
            "role": "未知",
            "runtime_context": runtime_ctx_summary,
            "probe": {API_ORG_FEATURED_TASKS: r_probe_featured},
            "markdown": prompt_msg,
            "output": prompt_msg,
        }

    if role_kind == "unavailable":
        prompt_msg = MSG_API_UNAVAILABLE
        return {
            "ok": False,
            "handled_prompt": True,
            "error_type": "PROBE_UNAVAILABLE",
            "role": "未知",
            "runtime_context": runtime_ctx_summary,
            "probe": {API_ORG_FEATURED_TASKS: r_probe_featured},
            "markdown": prompt_msg,
            "output": prompt_msg,
        }

    # Step 2: 角色确定后，结合识别到的问题意图确定最终分支
    role_label = "网点主任" if role_kind == "director" else "客户经理"
    effective_intent = resolve_effective_intent(role_kind, resolved_intent)
    runtime_ctx_summary["resolvedIntent"] = resolved_intent
    runtime_ctx_summary["effectiveIntent"] = effective_intent

    if effective_intent == "permission_denied":
        prompt_msg = MSG_PERMISSION_DENIED
        return {
            "ok": False,
            "handled_prompt": True,
            "error_type": "PERMISSION_DENIED",
            "role": role_label,
            "intent": resolved_intent,
            "runtime_context": runtime_ctx_summary,
            "probe": {API_ORG_FEATURED_TASKS: r_probe_featured},
            "markdown": prompt_msg,
            "output": prompt_msg,
        }

    # 分支 1：定期到期未联系客户详情（网点主任 / 客户经理共用）-> <result><depositRelayForm>[...]</depositRelayForm></result>
    if effective_intent == "deposit_relay_uncontacted":
        return _run_personal_uncontacted_flow(
            apis_dir=apis_dir,
            context_params=context_params,
            runtime_ctx_summary=runtime_ctx_summary,
            probe_res=r_probe_featured,
            role_label=role_label,
            ssl_verify_override=ssl_verify_override,
            timeout=timeout,
        )

    # 分支 2：单独查个人精选客户 (ZHDCRMXX9804572076) 或机构所有客户经理精选客户 (复用 ZHDCRMXX7182168734)
    if effective_intent in ("personal_featured", "org_featured"):
        return _run_featured_only_flow(
            apis_dir=apis_dir,
            context_params=context_params,
            runtime_ctx_summary=runtime_ctx_summary,
            probe_res=r_probe_featured,
            role_label=role_label,
            is_org=(effective_intent == "org_featured"),
            ssl_verify_override=ssl_verify_override,
            timeout=timeout,
        )

    # 分支 3：单独查个人存款接力棒 (ZHDCRMXX9538096809) 或机构所有客户经理存款接力棒 (ZHDCRMXX2659922844)
    if effective_intent in ("personal_deposit_relay", "org_deposit_relay"):
        return _run_deposit_relay_only_flow(
            apis_dir=apis_dir,
            context_params=context_params,
            runtime_ctx_summary=runtime_ctx_summary,
            probe_res=r_probe_featured,
            role_label=role_label,
            is_org=(effective_intent == "org_deposit_relay"),
            ssl_verify_override=ssl_verify_override,
            timeout=timeout,
        )

    # 分支 4：兼容同时问“精选客户与存款接力棒”（个人级 / 机构级）
    if effective_intent in ("personal_summary", "org_summary"):
        return _run_combined_summary_flow(
            apis_dir=apis_dir,
            context_params=context_params,
            runtime_ctx_summary=runtime_ctx_summary,
            probe_res=r_probe_featured,
            role_label=role_label,
            is_org=(effective_intent == "org_summary"),
            ssl_verify_override=ssl_verify_override,
            timeout=timeout,
        )

    # 分支 5：网点每日必办十件事（仅网点主任在询问十件事或默认宽泛提问时进入）
    # B.1 每次均先调用 YUPS 十件事查询接口；查到 codExecSts 直接填充返回（前端补录直连落库，不经本 Skill 再次写库）
    db_query_ctx = {
        **context_params,
        "dataDate": _to_compact_date(query_date),
    }
    r_db_query = fetch_spec_api(
        API_DB_TASK_QUERY,
        apis_dir,
        context_params=db_query_ctx,
        ssl_verify_override=ssl_verify_override,
        timeout=timeout,
    )
    db_hit, db_results = _parse_db_query_response(r_db_query)
    if db_hit and db_results is not None:
        deposit_form = generate_deposit_form_result(db_results)
        ten_tasks_out = generate_ten_tasks_output(db_results)
        md = generate_director_markdown_report(
            results=db_results,
            org_name=display_org,
            query_date=query_date,
        )
        return {
            "ok": True,
            "role": "网点主任",
            "intent": "ten_tasks",
            "from_db": True,
            "runtime_context": runtime_ctx_summary,
            "probe": {API_ORG_FEATURED_TASKS: r_probe_featured},
            "db_query": r_db_query,
            "results": db_results,
            "deposit_form": deposit_form,
            "markdown": md,
            "output": ten_tasks_out,
        }

    # B.2 仅当首次查询数据库为空时 -> 强制调用全部十件事业务接口（事项2 txtTask 汇总机构精选与存款接力棒2个汇总接口，不写多条客户经理明细；事项5汇总2个接口）
    api_map: Dict[str, Dict[str, Any]] = {
        API_ORG_FEATURED_TASKS: r_probe_featured,
    }
    for extra_api in DIRECTOR_EXTRA_APIS:
        api_map[extra_api] = fetch_spec_api(
            extra_api,
            apis_dir,
            context_params=context_params,
            ssl_verify_override=ssl_verify_override,
            timeout=timeout,
        )

    results: List[Dict[str, Any]] = [evaluate_task(tid, api_map) for tid in range(1, 11)]

    statuses = [1 if int(r.get("status", 0)) == 1 else 0 for r in results]
    deposit_form = generate_deposit_form_result(results)

    # B.3 调用 YUPS 十件事新增接口，将采集到的十件事完成状态与明细存储落库
    cod_exec_sts = f"[{','.join(str(s) for s in statuses)}]"
    detail_list = _build_add_detail_list(results)
    save_ctx = {
        **context_params,
        "codExecSts": cod_exec_sts,
        "detailList": detail_list,
    }
    r_db_save = fetch_spec_api(
        API_DB_TASK_SAVE,
        apis_dir,
        context_params=save_ctx,
        ssl_verify_override=ssl_verify_override,
        timeout=timeout,
    )

    ten_tasks_out = generate_ten_tasks_output(results)
    md = generate_director_markdown_report(
        results=results,
        org_name=display_org,
        query_date=query_date,
    )
    return {
        "ok": True,
        "role": "网点主任",
        "intent": "ten_tasks",
        "from_db": False,
        "runtime_context": runtime_ctx_summary,
        "probe": {API_ORG_FEATURED_TASKS: r_probe_featured},
        "db_query": r_db_query,
        "db_save": r_db_save,
        "apis": api_map,
        "results": results,
        "deposit_form": deposit_form,
        "markdown": md,
        "output": ten_tasks_out,
    }


def main(argv: Optional[List[str]] = None) -> int:
    _configure_utf8_stdio()
    parser = argparse.ArgumentParser(
        description="网点每日必办十件事·插拔式业务规则判定脚本（支持角色自动分流，底层委托 api_caller.py）"
    )
    parser.add_argument("--apis-dir", default="references/apis", help="单接口 JSON 规范目录 (默认: references/apis)")
    parser.add_argument("--task", type=int, default=None, help="单事项判定模式：指定事项编号 (1~10)")
    parser.add_argument("--api-id", default="", help="配合 --response-file/--response-json 指定单个接口 api_id")
    parser.add_argument("--response-file", default="", help="直接传入 api_caller.py 落盘的 JSON 文件进行纯规则判定")
    parser.add_argument("--response-json", default="", help="直接传入 api_caller.py 返回的 JSON 字符串进行纯规则判定")
    parser.add_argument("--params", default="", help="上下文参数 JSON 字符串（如 '{\"usap\":\"...\",\"eimoOrgNo\":\"...\"}'）")
    parser.add_argument("--org", default="", help="机构名称（可选，未传时以机构号展示）")
    parser.add_argument("--org-id", default="", help="网点机构号（默认读取 ROUTER_CONFIG_VARIABLES.eimoOrgNo）")
    parser.add_argument("--staff-id", default="", help="用户工号 / 客户经理工号（默认读取 ROUTER_CONFIG_VARIABLES.usap）")
    parser.add_argument("--date", default="", help="查询日期 (YYYY-MM-DD，默认当天)")
    parser.add_argument("--question", default="", help="用户原始提问文本，用于结合用户角色自动识别问题意图（网点主任与客户经理均支持多表述匹配）")
    parser.add_argument(
        "--intent",
        choices=[
            "auto",
            "ten_tasks",
            "deposit_relay_uncontacted",
            "personal_featured",
            "personal_deposit_relay",
            "org_featured",
            "org_deposit_relay",
            "personal_summary",
            "org_summary",
            "manager_summary",
        ],
        default="auto",
        help="显式指定业务问题意图（支持全部个人级与机构级预设问题，默认 auto 结合 --question 与角色自动匹配）",
    )
    parser.add_argument("--record-id", default="", help="主表记录ID（未传时自动生成 REC_{YYYYMMDD}_{orgId}_{staffId}）")
    parser.add_argument(
        "--format",
        choices=["auto", "deposit_form", "markdown"],
        default="auto",
        help="输出格式（默认 auto：严格按【角色×问题意图】对应固定模板输出）",
    )
    parser.add_argument("--insecure", action="store_true", help="跳过 HTTPS SSL 证书校验")
    parser.add_argument("--ca-bundle", default="", help="自定义 CA 根证书路径")
    parser.add_argument("--timeout", type=float, default=15.0, help="HTTP 读取超时秒数 (默认: 15.0)")
    parser.add_argument("--json", action="store_true", help="以结构化 JSON 输出判定结果")
    args = parser.parse_args(argv)

    apis_dir = Path(args.apis_dir)
    if not apis_dir.is_absolute():
        apis_dir = SKILL_ROOT / apis_dir

    # 模式 A：消费单个已拉取/落盘的响应 JSON 进行判定
    if args.response_file or args.response_json:
        target_task_id = args.task
        clean_api_id = args.api_id[:-5] if args.api_id.endswith(".json") else args.api_id
        if target_task_id is None and clean_api_id:
            target_task_id = API_ID_TO_TASK.get(clean_api_id)
        if target_task_id is None:
            print(json.dumps({"ok": False, "error": "使用 --response-file/--response-json 时需指定有效的 --task 或 --api-id"}, ensure_ascii=False))
            return 1
        try:
            if args.response_file:
                rf = Path(args.response_file)
                if not rf.is_absolute():
                    rf = SKILL_ROOT / rf
                raw_obj = json.loads(rf.read_text(encoding="utf-8"))
            else:
                raw_obj = json.loads(args.response_json)
        except Exception as exc:
            print(json.dumps({"ok": False, "error": f"读取/解析响应 JSON 失败: {exc}"}, ensure_ascii=False))
            return 1

        api_res = _unwrap_response_payload(raw_obj)
        single_map: Dict[str, Dict[str, Any]] = {}
        if clean_api_id:
            single_map[clean_api_id] = api_res
        else:
            default_api_for_task = {
                2: API_ORG_DEPOSIT_RELAY,
                4: API_ORG_AI_COACH,
                5: API_ORG_ASSET_ALLOC,
                6: API_ORG_SMART_ACCOUNT,
            }.get(target_task_id)
            if default_api_for_task:
                single_map[default_api_for_task] = api_res

        # 单接口评估时缺省同任务其他可选接口不报“未调用”干扰，只评估传入的那一个
        if target_task_id == 2 and clean_api_id in (API_ORG_DEPOSIT_RELAY, API_ORG_FEATURED_TASKS, API_ORG_FEATURED_MANAGERS):
            for other in (API_ORG_DEPOSIT_RELAY, API_ORG_FEATURED_TASKS, API_ORG_FEATURED_MANAGERS):
                single_map.setdefault(other, {"success": True, "data": {}})
        elif target_task_id == 5 and clean_api_id in (API_ORG_ASSET_ALLOC, API_ORG_RELAY_PLAN):
            for other in (API_ORG_ASSET_ALLOC, API_ORG_RELAY_PLAN):
                single_map.setdefault(other, {"success": True, "data": {}})

        eval_res = evaluate_task(target_task_id, single_map)
        out = {**eval_res, "api_success": api_res.get("success", False)}
        if args.json:
            print(json.dumps(out, ensure_ascii=False, indent=2))
        else:
            meta = TASK_METADATA[target_task_id]
            print(f"| {meta['title']} | {eval_res['status_text']} | {eval_res['detail_info']} |")
        return 0 if api_res.get("success", False) else 1

    cli_params: Dict[str, Any] = {}
    if args.params:
        try:
            parsed_params = json.loads(args.params)
            if not isinstance(parsed_params, dict):
                raise ValueError("--params 必须是 JSON 对象")
            cli_params = parsed_params
        except Exception as exc:
            print(json.dumps({"ok": False, "error": f"--params JSON 格式无效: {exc}"}, ensure_ascii=False))
            return 1

    router_params = resolve_runtime_params()
    router_question_id = router_params.get("questionId")
    router_usap = router_params.get("usap")
    router_eimo_org_no = router_params.get("eimoOrgNo")

    effective_eimo_org_no = (
        cli_params.get("codEimoOrg")
        or cli_params.get("eimoOrgNo")
        or args.org_id
        or router_eimo_org_no
    )
    effective_usap = cli_params.get("idUsap") or cli_params.get("usap") or args.staff_id or router_usap
    effective_org_id = str(args.org_id or cli_params.get("orgId") or effective_eimo_org_no or "")
    effective_staff_id = str(args.staff_id or cli_params.get("staffId") or effective_usap or "")
    effective_date = str(args.date or cli_params.get("queryDate") or _beijing_today().isoformat())
    effective_question_id = cli_params.get("questionId") or router_question_id

    ctx: Dict[str, Any] = {
        "orgId": effective_org_id,
        "staffId": effective_staff_id,
        "queryDate": effective_date,
    }
    if args.org:
        ctx["orgName"] = args.org
    elif cli_params.get("orgName"):
        ctx["orgName"] = cli_params["orgName"]
    if effective_eimo_org_no:
        ctx["eimoOrgNo"] = str(effective_eimo_org_no)
        ctx["codEimoOrg"] = str(effective_eimo_org_no)
    if effective_usap:
        ctx["usap"] = str(effective_usap)
        ctx["idUsap"] = str(effective_usap)
    if effective_question_id:
        ctx["questionId"] = effective_question_id
    for k, v in cli_params.items():
        if k not in ("orgId", "staffId", "queryDate", "orgName", "eimoOrgNo", "codEimoOrg", "usap", "idUsap", "questionId"):
            ctx[k] = v

    ssl_override: Optional[str] = None
    if args.insecure:
        ssl_override = "false"
    elif args.ca_bundle:
        ssl_override = args.ca_bundle

    try:
        # 模式 B：单事项调试（直接测 1~10 某一条）
        if args.task is not None:
            if args.task not in TASK_METADATA:
                print(json.dumps({"ok": False, "error": f"未找到 task_id={args.task} 的业务规则"}, ensure_ascii=False))
                return 1
            task_apis_needed = {
                2: (API_ORG_DEPOSIT_RELAY, API_ORG_FEATURED_TASKS, API_ORG_FEATURED_MANAGERS),
                4: (API_ORG_AI_COACH,),
                5: (API_ORG_ASSET_ALLOC, API_ORG_RELAY_PLAN),
                6: (API_ORG_SMART_ACCOUNT,),
            }.get(args.task, ())

            api_map: Dict[str, Dict[str, Any]] = {}
            for aid in task_apis_needed:
                api_map[aid] = fetch_spec_api(
                    aid,
                    apis_dir,
                    context_params=ctx,
                    ssl_verify_override=ssl_override,
                    timeout=args.timeout,
                )

            eval_res = evaluate_task(args.task, api_map)

            out_single = {**eval_res, "apis": api_map}
            if args.json:
                print(json.dumps(out_single, ensure_ascii=False, indent=2))
            else:
                meta = TASK_METADATA[args.task]
                print(f"### 事项 {args.task} 判定结果：{eval_res['status_text']}")
                print(f"- **明细**：{eval_res['detail_info']}")
                print(f"- **表格预览**：| {meta['title']} | {eval_res['status_text']} | {eval_res['detail_info']} |")
            return 0

        # 模式 C：完整角色分流主流程（初始探测 -> 客户经理 / 网点主任）
        workflow_out = run_role_aware_workflow(
            apis_dir=apis_dir,
            context_params=ctx,
            ssl_verify_override=ssl_override,
            timeout=args.timeout,
            record_id=args.record_id,
            intent=args.intent,
            question=args.question,
        )
    except RuntimeError as exc:
        err_msg = str(exc)
        err_type = "DEPENDENCY_ERROR" if "DEPENDENCY_ERROR" in err_msg else "RUNTIME_ERROR"
        print(json.dumps({"ok": False, "error_type": err_type, "error": err_msg}, ensure_ascii=False))
        return 1

    if args.json:
        print(json.dumps(workflow_out, ensure_ascii=False, indent=2))
    elif args.format == "auto":
        print(workflow_out["output"])
    elif args.format == "deposit_form":
        print(workflow_out.get("deposit_form") or workflow_out["output"])
    elif args.format == "markdown":
        print(workflow_out["markdown"])

    return 0 if (workflow_out.get("ok", False) or workflow_out.get("handled_prompt", False)) else 1


if __name__ == "__main__":
    sys.exit(main())
