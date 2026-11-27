# -*- coding: utf-8 -*-
"""
网点每日必办十件事·业务规则判定插件 (Task Evaluator)
====================================================
定位：纯粹的业务规则评估与报表渲染层（与底层 HTTP 请求器彻底解耦）。

角色分流与调度逻辑：
  1. 初始角色探测：先调用以下两个机构级接口判断是否 > 0：
     - dcrm_org_deposit_relay (DCRM-存款接力棒-机构级接口: todayContactedCustomerCount)
     - dcrm_org_featured_task_count (DCRM-精选客户-机构级接口-已联系客户任务数: contactedFeaturedTaskCount)
  2. 若两个机构级接口均等于 0 -> 判定为【客户经理】：
     - 仅调用 dcrm_mgr_deposit_relay 与 dcrm_mgr_featured_task_count，
       汇总返回内容后直接输出给用户，不按十件事表格格式输出。
  3. 若至少有一个机构级接口 > 0 -> 判定为【网点主任】：
     - 调用除上述两个客户经理级接口外的其余全部机构级接口，按十件事判定标准输出三列表格；
     - 事项 1/3/7/9/10 默认判定完成；事项 2/4/5/6/8 依接口返回值判定；
     - 若 10 项未全部达标，末尾反问用户是否对未完成事项进行手工补录。

注：当前各接口请求/响应字段名为暂定命名（均标注 `# TODO(接口定稿)`），待后端定稿后按需替换即可。
"""

from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

SKILL_ROOT = Path(__file__).resolve().parent.parent
API_CALLER_PATH = Path(__file__).resolve().parent / "api_caller.py"
DEFAULT_APIS_DIR = SKILL_ROOT / "references" / "apis"

# ------------------------------------------------------------------------------
# 接口 api_id 常量定义（英文文件名与 references/apis/<api_id>.json 一一对应）
# ------------------------------------------------------------------------------
API_ORG_DEPOSIT_RELAY = "dcrm_org_deposit_relay"                 # DCRM-存款接力棒-机构级接口
API_ORG_FEATURED_TASKS = "dcrm_org_featured_task_count"          # DCRM-精选客户-机构级接口-已联系客户任务数
API_ORG_FEATURED_MANAGERS = "dcrm_org_featured_manager_stats"    # DCRM-精选客户-机构级接口-客户经理每人已联系
API_MGR_DEPOSIT_RELAY = "dcrm_mgr_deposit_relay"                 # DCRM-存款接力棒-客户经理级接口
API_MGR_FEATURED_TASKS = "dcrm_mgr_featured_task_count"          # DCRM-精选客户-客户经理级接口-已联系客户任务数
API_ORG_RELAY_PLAN = "dcrm_org_deposit_relay_plan"               # DCRM-存款接力棒特定时间内做方案情况
API_ORG_AI_COACH = "dcrm_ym_org_ai_coach_usage"                  # DCRM-YM-智能体陪练使用次数查询接口
API_ORG_OUTREACH = "mtp_org_outreach_checkin"                    # MTP-外拓打卡记录查询接口
API_ORG_ASSET_ALLOC = "yups_org_asset_allocation_usage"          # YUPS-资产配置使用次数查询接口-机构级
API_ORG_SMART_ACCOUNT = "yups_org_smart_account_usage"           # YUPS-智能管户辅助使用次数查询接口-机构级

PROBE_APIS = (API_ORG_DEPOSIT_RELAY, API_ORG_FEATURED_TASKS)
MANAGER_ONLY_APIS = (API_MGR_DEPOSIT_RELAY, API_MGR_FEATURED_TASKS)
DIRECTOR_EXTRA_APIS = (
    API_ORG_FEATURED_MANAGERS,
    API_ORG_AI_COACH,
    API_ORG_ASSET_ALLOC,
    API_ORG_RELAY_PLAN,
    API_ORG_SMART_ACCOUNT,
    API_ORG_OUTREACH,
)

# 业务规则元数据（与《skill修改要求.md》保持一致）
TASK_METADATA: Dict[int, Dict[str, str]] = {
    1: {
        "name": "做好厅堂服务，打造客户口碑",
        "title": "1. 做好厅堂服务，打造客户口碑。<br>大堂经理对进店客户一杯水或茶、一句问候，提升厅堂服务，打造有温度的服务体验。厅堂出现客户异议或投诉，要快速处理，力争问题不升级。",
        "source": "*无（默认√）*",
        "standard": "默认判定完成",
    },
    2: {
        "name": "做好工作安排，振奋团队精神",
        "title": "2. 做好工作安排，振奋团队精神。<br>每日晨会提前准备，明确当日核心工作，如做好定期到期客户联系工作，执行存款接力棒与精选客户精准营销线索，邀约和面访客户数量和具体对象等。",
        "source": "DCRM（存款接力棒、精选客户）",
        "standard": "三个接口满足任意一个即完成：<br>1. 存款接力棒机构级今日已联系＞0<br>2. 精选客户机构级已联系任务数＞0<br>3. 精选客户客户经理任一人已联系＞0",
    },
    3: {
        "name": "及时分析复盘，梳理改进举措",
        "title": "3. 及时分析复盘，梳理改进举措。<br>盘点当日经营数据，对明显进步的指标做好经验总结。重点复盘分析未达成目标的原因，对到期流失客户要认真剖析原因，梳理出改进举措。",
        "source": "*无（默认√）*",
        "standard": "默认判定完成",
    },
    4: {
        "name": "组织产品学习，加强场景演练",
        "title": "4. 组织产品学习，加强场景演练。<br>组织学习存款和财富类产品特点、产品适用场景等，针对重点产品、营销场景进行营销演练。对学习内容开展随机抽查。",
        "source": "DCRM-YM（智能体陪练）",
        "standard": "网点智能陪练使用次数＞0",
    },
    5: {
        "name": "强化专业能力，做好财富服务",
        "title": "5. 强化专业能力，做好财富服务。<br>学习“存款+”产品攻略等材料，每周至少要为一位管户客户出具资产配置建议书（简易版也可）。全员开口营销，对每一位进店客户根据业务场景精准匹配产品。大堂经理每日至少5次开口营销，1次转推荐。",
        "source": "YUPS（资产配置）、DCRM（存款接力棒做方案）",
        "standard": "两个接口满足其一即完成：<br>1. 每周一资产配置使用次数＞0<br>2. 每周一存款接力棒特定时间做方案＞0",
    },
    6: {
        "name": "做好存量维护，落地营销线索",
        "title": "6. 做好存量维护，落地营销线索。<br>开展存量客户维护，筛选系统沉睡客户、活期大额客户、存款到期客户、理财到期客户，开展面访、电话维护等，用好DCRM“存款接力棒”功能与“每日精选客户”线索。",
        "source": "YUPS（智能管户辅助）",
        "standard": "智能管户辅助使用次数＞0",
    },
    7: {
        "name": "丰富客户标签，及时建立台账",
        "title": "7. 丰富客户标签，及时建立台账。<br>管户人员每日至少在DCRM系统、企业微信中给5个客户打标签，对所有产生意向的存款和财富类客户，当日登记、当日建档、当日跟进。",
        "source": "*无（默认√）*",
        "standard": "默认判定完成",
    },
    8: {
        "name": "积极外拓营销，抓住重点客群",
        "title": "8. 积极外拓营销，抓住重点客群。<br>对代发工资客户重点维护，每周至少上门服务1家客户，积极推荐我行优质产品，动员其归拢资金到我行。对网点周边1公里的商户尽力维护营销，定期上门服务。",
        "source": "MTP（外拓打卡记录）",
        "standard": "外拓打卡记录＞0",
    },
    9: {
        "name": "立足网点特色，开展客户活动",
        "title": "9. 立足网点特色，开展客户活动。<br>围绕节日主题、资产配置、子女教育等主题，因地制宜开展网点客户活动。",
        "source": "*无（默认√）*",
        "standard": "默认判定完成",
    },
    10: {
        "name": "加强全员联动，提升团队产能",
        "title": "10. 加强全员联动，提升团队产能。<br>厅堂、柜面、客户经理岗位高效联动，柜面经理和大堂经理识别到高净值客户、大额动账资金客户要及时转介客户经理。",
        "source": "*无（默认√）*",
        "standard": "默认判定完成",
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
    API_ORG_OUTREACH: 8,
}


def _configure_utf8_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8")
            except Exception:
                pass


def inject_context_params(request_body: Any, context_params: Optional[Dict[str, Any]]) -> Any:
    """将上下文参数注入请求载荷中（仅覆盖接口规范中已定义的字段）。"""
    if not context_params or not isinstance(request_body, dict):
        return request_body

    merged = json.loads(json.dumps(request_body))
    for k, v in context_params.items():
        if k in merged:
            merged[k] = v
    return merged


def _check_business_code(payload: Any) -> Tuple[bool, str]:
    """校验业务返回码（仅在明确返回非成功业务码时判失败）。"""
    if not isinstance(payload, dict):
        return True, ""
    biz_code = payload.get("code")
    if biz_code is not None and str(biz_code) not in {"200", "0", "0000", "SUCCESS", "success"}:
        msg = payload.get("message") or payload.get("msg") or "未知业务错误"
        return False, f"业务返回异常: code={biz_code}, msg={msg}"
    return True, ""


def _extract_data_dict(api_res: Dict[str, Any]) -> Dict[str, Any]:
    """从通用返回信封中提取业务 data 字典。"""
    raw = api_res.get("data", {})
    if isinstance(raw, dict) and isinstance(raw.get("data"), dict):
        return raw["data"]
    return raw if isinstance(raw, dict) else {}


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
    force_mock: bool = False,
    allow_fallback: bool = False,
    ssl_verify_override: Optional[str] = None,
    timeout: float = 15.0,
    mock_override_response: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """读取单接口 JSON 规范并委托 `api_caller.py` 执行请求（支持 `--mock` 与显式降级）。"""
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
    fallback_response = mock_override_response if mock_override_response is not None else spec.get("response", {})

    if force_mock:
        return {
            "success": True,
            "status_code": 200,
            "data": fallback_response,
            "is_mock": True,
            "note": "离线 Mock 模式",
        }

    api_res = invoke_api_caller_by_spec(
        api_id=api_id,
        apis_dir=apis_dir,
        payload=final_body,
        timeout=timeout,
        ssl_verify_override=ssl_verify_override,
    )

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

    if not api_res["success"] and allow_fallback:
        return {
            "success": True,
            "status": "degraded",
            "status_code": api_res.get("status_code", 0),
            "data": fallback_response,
            "is_mock": True,
            "original_error": api_res.get("error_message", ""),
        }

    return api_res


def _degraded_tag(api_res: Dict[str, Any]) -> str:
    return " [降级数据]" if (api_res.get("is_mock") and api_res.get("status") == "degraded") else ""


def evaluate_task(task_id: int, api_map: Dict[str, Dict[str, Any]]) -> Tuple[str, str]:
    """
    依据新版《skill修改要求.md》判定网点主任视角下的十件事完成情况。
    规则约定：单个接口重试后仍报错的，不向用户暴露技术错误，直接判定该接口结果为未完成；
    多接口“任一满足即完成”的事项（事项2、5），只要其余任一接口已完成，该事项仍判定为 🟢 已完成。
    """
    # 事项 1, 3, 7, 9, 10：默认判定完成
    if task_id in (1, 3, 7, 9, 10):
        return "🟢 已完成", "默认判定完成。"

    # 事项 2：三个 DCRM 机构级接口满足任意一个即判定完成
    if task_id == 2:
        r1 = api_map.get(API_ORG_DEPOSIT_RELAY, {"success": False})
        r2 = api_map.get(API_ORG_FEATURED_TASKS, {"success": False})
        r3 = api_map.get(API_ORG_FEATURED_MANAGERS, {"success": False})

        parts: List[str] = []
        any_ok = False

        if r1.get("success"):
            # TODO(接口定稿): 替换为实际今日已联系客户数字段名
            c1 = int(_to_number(_extract_data_dict(r1).get("todayContactedCustomerCount", 0)))
            if c1 > 0:
                any_ok = True
            parts.append(f"存款接力棒今日已联系 {c1} 户{_degraded_tag(r1)}")
        else:
            parts.append("存款接力棒未完成")

        if r2.get("success"):
            # TODO(接口定稿): 替换为实际已联系精选客户任务数字段名
            c2 = int(_to_number(_extract_data_dict(r2).get("contactedFeaturedTaskCount", 0)))
            if c2 > 0:
                any_ok = True
            parts.append(f"精选客户已联系任务 {c2} 笔{_degraded_tag(r2)}")
        else:
            parts.append("精选客户已联系任务未完成")

        if r3.get("success"):
            # TODO(接口定稿): 替换为实际客户经理每人已联系明细字段名
            mgrs = _extract_data_dict(r3).get("managerStats", [])
            hit_mgrs = [
                f"{m.get('staffName') or m.get('staffId', '客户经理')}({int(_to_number(m.get('contactedCount', 0)))}户)"
                for m in (mgrs if isinstance(mgrs, list) else [])
                if _to_number(m.get("contactedCount", 0)) > 0
            ]
            if hit_mgrs:
                any_ok = True
                parts.append(f"客户经理已联系已完成：{'、'.join(hit_mgrs)}{_degraded_tag(r3)}")
            else:
                parts.append(f"客户经理每人已联系均为 0{_degraded_tag(r3)}")
        else:
            parts.append("客户经理每人已联系未完成")

        summary = "；".join(parts) + "。"
        if any_ok:
            return "🟢 已完成", summary
        return "🟡 未完成", summary

    # 事项 4：DCRM-YM 网点智能陪练使用次数 > 0
    if task_id == 4:
        res = api_map.get(API_ORG_AI_COACH)
        if not res or not res.get("success"):
            return "🟡 未完成", "网点智能陪练未查询到有效使用记录（未完成）。"
        # TODO(接口定稿): 替换为实际智能陪练使用次数字段名
        cnt = int(_to_number(_extract_data_dict(res).get("usageCount", 0)))
        if cnt > 0:
            return "🟢 已完成", f"网点智能陪练今日已使用 **{cnt}** 次。{_degraded_tag(res)}"
        return "🟡 未完成", f"网点智能陪练今日使用 **0** 次（未完成，要求＞0）。{_degraded_tag(res)}"

    # 事项 5：YUPS 资产配置使用次数 > 0 或 DCRM 特定时间内做方案 > 0，任一满足即完成
    if task_id == 5:
        r_asset = api_map.get(API_ORG_ASSET_ALLOC, {"success": False})
        r_plan = api_map.get(API_ORG_RELAY_PLAN, {"success": False})

        parts = []
        any_ok = False

        if r_asset.get("success"):
            # TODO(接口定稿): 替换为实际资产配置使用次数字段名
            c_asset = int(_to_number(_extract_data_dict(r_asset).get("usageCount", 0)))
            if c_asset > 0:
                any_ok = True
            parts.append(f"YUPS资产配置本周使用 {c_asset} 次{_degraded_tag(r_asset)}")
        else:
            parts.append("YUPS资产配置未完成")

        if r_plan.get("success"):
            # TODO(接口定稿): 替换为实际存款接力棒做方案次数字段名
            c_plan = int(_to_number(_extract_data_dict(r_plan).get("planCreatedCount", 0)))
            if c_plan > 0:
                any_ok = True
            parts.append(f"DCRM存款接力棒特定时间内做方案 {c_plan} 次{_degraded_tag(r_plan)}")
        else:
            parts.append("DCRM存款接力棒特定时间内做方案未完成")

        summary = "；".join(parts) + "。"
        if any_ok:
            return "🟢 已完成", summary
        return "🟡 未完成", summary

    # 事项 6：YUPS 智能管户辅助使用次数 > 0
    if task_id == 6:
        res = api_map.get(API_ORG_SMART_ACCOUNT)
        if not res or not res.get("success"):
            return "🟡 未完成", "智能管户辅助未查询到有效使用记录（未完成）。"
        # TODO(接口定稿): 替换为实际智能管户辅助使用次数字段名
        cnt = int(_to_number(_extract_data_dict(res).get("usageCount", 0)))
        if cnt > 0:
            return "🟢 已完成", f"智能管户辅助今日已使用 **{cnt}** 次。{_degraded_tag(res)}"
        return "🟡 未完成", f"智能管户辅助今日使用 **0** 次（未完成，要求＞0）。{_degraded_tag(res)}"

    # 事项 8：MTP 外拓打卡记录 > 0
    if task_id == 8:
        res = api_map.get(API_ORG_OUTREACH)
        if not res or not res.get("success"):
            return "🟡 未完成", "外拓活动未查询到有效打卡记录（未完成）。"
        # TODO(接口定稿): 替换为实际外拓打卡次数字段名
        cnt = int(_to_number(_extract_data_dict(res).get("outreachCheckinCount", 0)))
        latest = _extract_data_dict(res).get("latestCheckinTime", "")
        if cnt > 0:
            extra = f"（最近打卡：{latest}）" if latest else ""
            return "🟢 已完成", f"今日外拓活动已打卡 **{cnt}** 次{extra}。{_degraded_tag(res)}"
        return "🟡 未完成", f"今日外拓打卡记录为 **0** 次（未完成，要求＞0）。{_degraded_tag(res)}"

    return "⚪ 待确认", "暂无匹配规则数据"


def apply_manual_override(
    task_id: int,
    api_map: Dict[str, Dict[str, Any]],
    manual_entry: Any,
) -> Tuple[str, str]:
    """合并用户手工补录内容并重新判定事项状态。"""
    if isinstance(manual_entry, bool):
        if manual_entry:
            return "🟢 已完成", "手工补录已确认完成。[手工补录]"
        return evaluate_task(task_id, api_map)

    if isinstance(manual_entry, str):
        text = manual_entry.strip()
        if text:
            return "🟢 已完成", f"手工补录已确认：{text} [手工补录]"
        return evaluate_task(task_id, api_map)

    if isinstance(manual_entry, dict):
        if "status" in manual_entry and "detail" in manual_entry:
            return str(manual_entry["status"]), str(manual_entry["detail"])
        return "🟢 已完成", f"手工补录已确认完成（{json.dumps(manual_entry, ensure_ascii=False)}）。[手工补录]"

    return evaluate_task(task_id, api_map)


def generate_director_markdown_report(
    results: List[Dict[str, Any]],
    org_name: str,
    query_date: str,
) -> str:
    """生成网点主任视角的三列表格 Markdown 卡片（不含数据来源与完成标准列，含未完成补录反问）。"""
    total_tasks = 10
    passed_count = sum(1 for r in results if ("已完成" in r["status"] or "已达标" in r["status"]))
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

    res_map = {r["task_id"]: r for r in results}
    for tid in range(1, 11):
        meta = TASK_METADATA[tid]
        r = res_map.get(tid, {})
        lines.append(
            f"| {meta['title']} | {r.get('status', '⚪ 未配置')} | {r.get('detail', '未检测到判定结果')} |"
        )

    lines.extend(["", "---", "💡 **今日触客与督办建议**："])
    tips = [
        r for r in results
        if any(k in r["status"] for k in ("未完成", "未达标", "部分", "待手工", "待上传"))
    ]
    if tips:
        for idx, item in enumerate(tips, 1):
            lines.append(f"{idx}. **[事项 {item['task_id']}]** {item['detail']}")
    else:
        lines.append("🎉 今日必办十件事已全部完成！")

    incomplete = [
        r for r in results
        if ("已完成" not in r.get("status", "") and "已达标" not in r.get("status", ""))
    ]
    if passed_count < total_tasks and incomplete:
        summary_list = "、".join(
            f"事项{item['task_id']}（{TASK_METADATA[item['task_id']]['name']}：{item['status']}）"
            for item in incomplete
        )
        lines.extend([
            "",
            "---",
            "✍️ **未完成事项手工补录确认**：",
            f"当前仍有 **{len(incomplete)} 项**未完成：{summary_list}。",
            "由于每日必办十件事均支持手工补录，**请问以上未完成事项是否需要进行补录？** 如需补录，请直接回复对应事项编号及具体完成情况，我将为您即时更新台账并刷新完成进度。",
        ])

    return "\n".join(lines)


def generate_manager_markdown_report(
    relay_res: Dict[str, Any],
    featured_res: Dict[str, Any],
    org_name: str,
    staff_id: str,
    query_date: str,
) -> str:
    """生成客户经理视角的直接接口总结（只总结两个客户经理级接口，不输出十件事大表）。"""
    lines = [
        "### 📋 【客户经理每日触客进展汇总】",
        f"> **角色识别**：客户经理 &nbsp;|&nbsp; **机构**：{org_name} &nbsp;|&nbsp; **工号**：{staff_id} &nbsp;|&nbsp; **日期**：{query_date}",
        "",
    ]

    if relay_res.get("success"):
        d = _extract_data_dict(relay_res)
        # TODO(接口定稿): 按客户经理级存款接力棒实际字段调整展示
        handled = int(_to_number(d.get("handledCount", 0)))
        pending = int(_to_number(d.get("pendingCount", 0)))
        customers = d.get("contactedCustomers", [])
        cust_str = f"；已联系客户：{'、'.join(map(str, customers))}" if customers else ""
        status_tag = "已完成" if handled > 0 else "未完成"
        lines.append(
            f"1. **存款接力棒（客户经理级）**：【{status_tag}】今日已处理 **{handled}** 笔，待处理 **{pending}** 笔{cust_str}。{_degraded_tag(relay_res)}"
        )
    else:
        lines.append("1. **存款接力棒（客户经理级）**：【未完成】未查询到有效处理记录。")

    if featured_res.get("success"):
        d = _extract_data_dict(featured_res)
        # TODO(接口定稿): 按客户经理级精选客户实际字段调整展示
        done_cnt = int(_to_number(d.get("contactedFeaturedTaskCount", 0)))
        pending_cnt = int(_to_number(d.get("pendingFeaturedTaskCount", 0)))
        status_tag = "已完成" if done_cnt > 0 else "未完成"
        lines.append(
            f"2. **精选客户任务（客户经理级）**：【{status_tag}】已联系精选客户任务 **{done_cnt}** 笔，待联系 **{pending_cnt}** 笔。{_degraded_tag(featured_res)}"
        )
    else:
        lines.append("2. **精选客户任务（客户经理级）**：【未完成】未查询到有效联系记录。")

    return "\n".join(lines)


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


def run_role_aware_workflow(
    apis_dir: Path,
    context_params: Dict[str, Any],
    force_mock: bool = False,
    mock_role: str = "auto",
    allow_fallback: bool = False,
    ssl_verify_override: Optional[str] = None,
    timeout: float = 15.0,
    manual_overrides: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """
    执行新版《skill修改要求.md》完整角色分流流程：
      Step 1: 探测两个机构级接口（存款接力棒、精选客户已联系任务数）
      Step 2A: 均=0 -> 客户经理分支（仅调用两个客户经理级接口并直接总结返回）
      Step 2B: 任一>0 -> 网点主任分支（调用除客户经理级外的其余机构级接口并输出十件事）
    """
    manual_overrides = manual_overrides or {}

    probe_mock_zero_relay = {"code": 200, "message": "success", "data": {"todayContactedCustomerCount": 0, "pendingCustomerCount": 0}}
    probe_mock_zero_feat = {"code": 200, "message": "success", "data": {"contactedFeaturedTaskCount": 0, "totalFeaturedTaskCount": 0}}

    r_probe_relay = fetch_spec_api(
        API_ORG_DEPOSIT_RELAY,
        apis_dir,
        context_params=context_params,
        force_mock=force_mock,
        allow_fallback=allow_fallback,
        ssl_verify_override=ssl_verify_override,
        timeout=timeout,
        mock_override_response=probe_mock_zero_relay if (force_mock and mock_role == "manager") else None,
    )
    r_probe_featured = fetch_spec_api(
        API_ORG_FEATURED_TASKS,
        apis_dir,
        context_params=context_params,
        force_mock=force_mock,
        allow_fallback=allow_fallback,
        ssl_verify_override=ssl_verify_override,
        timeout=timeout,
        mock_override_response=probe_mock_zero_feat if (force_mock and mock_role == "manager") else None,
    )

    # 探测接口若重试后仍报错，不向用户暴露异常详情，直接视同该接口未完成（数值 0）参与分流判定
    relay_cnt = (
        _to_number(_extract_data_dict(r_probe_relay).get("todayContactedCustomerCount", 0))
        if r_probe_relay.get("success")
        else 0.0
    )
    featured_cnt = (
        _to_number(_extract_data_dict(r_probe_featured).get("contactedFeaturedTaskCount", 0))
        if r_probe_featured.get("success")
        else 0.0
    )

    # 分支 A：两个机构级接口均等于 0 -> 客户经理
    if relay_cnt == 0 and featured_cnt == 0:
        r_mgr_relay = fetch_spec_api(
            API_MGR_DEPOSIT_RELAY,
            apis_dir,
            context_params=context_params,
            force_mock=force_mock,
            allow_fallback=allow_fallback,
            ssl_verify_override=ssl_verify_override,
            timeout=timeout,
        )
        r_mgr_featured = fetch_spec_api(
            API_MGR_FEATURED_TASKS,
            apis_dir,
            context_params=context_params,
            force_mock=force_mock,
            allow_fallback=allow_fallback,
            ssl_verify_override=ssl_verify_override,
            timeout=timeout,
        )
        md = generate_manager_markdown_report(
            relay_res=r_mgr_relay,
            featured_res=r_mgr_featured,
            org_name=context_params.get("orgName", "某某分行营业部"),
            staff_id=context_params.get("staffId", "10086"),
            query_date=context_params.get("queryDate", "2026-11-26"),
        )
        return {
            "ok": True,
            "role": "客户经理",
            "probe": {
                API_ORG_DEPOSIT_RELAY: r_probe_relay,
                API_ORG_FEATURED_TASKS: r_probe_featured,
            },
            "manager_apis": {
                API_MGR_DEPOSIT_RELAY: r_mgr_relay,
                API_MGR_FEATURED_TASKS: r_mgr_featured,
            },
            "markdown": md,
        }

    # 分支 B：至少有一个机构级接口 > 0 -> 网点主任（调用除两个客户经理级外的其余所有接口）
    api_map: Dict[str, Dict[str, Any]] = {
        API_ORG_DEPOSIT_RELAY: r_probe_relay,
        API_ORG_FEATURED_TASKS: r_probe_featured,
    }
    for extra_api in DIRECTOR_EXTRA_APIS:
        api_map[extra_api] = fetch_spec_api(
            extra_api,
            apis_dir,
            context_params=context_params,
            force_mock=force_mock,
            allow_fallback=allow_fallback,
            ssl_verify_override=ssl_verify_override,
            timeout=timeout,
        )

    results: List[Dict[str, Any]] = []
    for tid in range(1, 11):
        if str(tid) in manual_overrides:
            status, detail = apply_manual_override(tid, api_map, manual_overrides[str(tid)])
        else:
            status, detail = evaluate_task(tid, api_map)
        results.append(
            {
                "task_id": tid,
                "task_name": TASK_METADATA[tid]["name"],
                "status": status,
                "detail": detail,
            }
        )

    md = generate_director_markdown_report(
        results=results,
        org_name=context_params.get("orgName", "某某分行营业部"),
        query_date=context_params.get("queryDate", "2026-11-26"),
    )
    return {
        "ok": True,
        "role": "网点主任",
        "probe": {
            API_ORG_DEPOSIT_RELAY: r_probe_relay,
            API_ORG_FEATURED_TASKS: r_probe_featured,
        },
        "apis": api_map,
        "results": results,
        "markdown": md,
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
    parser.add_argument("--params", default="", help="上下文参数 JSON 字符串（如 '{\"orgId\":\"0088\",\"staffId\":\"10086\"}'）")
    parser.add_argument("--manual-json", default="", help="手工补录 JSON 字符串，如 '{\"4\":\"已组织线下演练\"}'")
    parser.add_argument("--org", default="某某分行营业部", help="机构名称")
    parser.add_argument("--staff-id", default="10086", help="客户经理工号")
    parser.add_argument("--date", default="2026-11-26", help="查询日期 (YYYY-MM-DD)")
    parser.add_argument("--mock", action="store_true", help="离线 Mock 模式（使用规范样例报文，不发起真实请求）")
    parser.add_argument(
        "--mock-role",
        choices=["auto", "director", "manager"],
        default="auto",
        help="仅在 --mock 下生效：auto(默认，按规范样例触发网点主任) / director / manager(触发客户经理)",
    )
    parser.add_argument("--allow-fallback", action="store_true", help="允许失败时降级使用样例报文（默认关闭）")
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
                8: API_ORG_OUTREACH,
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

        status, detail = evaluate_task(target_task_id, single_map)
        out = {"task_id": target_task_id, "status": status, "detail": detail, "api_success": api_res.get("success", False)}
        if args.json:
            print(json.dumps(out, ensure_ascii=False, indent=2))
        else:
            meta = TASK_METADATA[target_task_id]
            print(f"| {meta['title']} | {status} | {detail} |")
        return 0 if api_res.get("success", False) else 1

    ctx: Dict[str, Any] = {"orgName": args.org, "staffId": args.staff_id, "queryDate": args.date}
    if args.params:
        try:
            ctx.update(json.loads(args.params))
        except json.JSONDecodeError as exc:
            print(json.dumps({"ok": False, "error": f"--params JSON 格式无效: {exc}"}, ensure_ascii=False))
            return 1

    manual_overrides: Dict[str, Any] = {}
    if args.manual_json:
        try:
            parsed_manual = json.loads(args.manual_json)
            if not isinstance(parsed_manual, dict):
                raise ValueError("--manual-json 必须是 JSON 对象")
            manual_overrides = {str(k): v for k, v in parsed_manual.items()}
        except Exception as exc:
            print(json.dumps({"ok": False, "error": f"--manual-json 格式无效: {exc}"}, ensure_ascii=False))
            return 1

    ssl_override: Optional[str] = None
    if args.insecure:
        ssl_override = "false"
    elif args.ca_bundle:
        ssl_override = args.ca_bundle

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
            8: (API_ORG_OUTREACH,),
        }.get(args.task, ())

        api_map: Dict[str, Dict[str, Any]] = {}
        for aid in task_apis_needed:
            api_map[aid] = fetch_spec_api(
                aid,
                apis_dir,
                context_params=ctx,
                force_mock=args.mock,
                allow_fallback=args.allow_fallback,
                ssl_verify_override=ssl_override,
                timeout=args.timeout,
            )

        if str(args.task) in manual_overrides:
            status, detail = apply_manual_override(args.task, api_map, manual_overrides[str(args.task)])
        else:
            status, detail = evaluate_task(args.task, api_map)

        out_single = {
            "task_id": args.task,
            "task_name": TASK_METADATA[args.task]["name"],
            "status": status,
            "detail": detail,
            "apis": api_map,
        }
        if args.json:
            print(json.dumps(out_single, ensure_ascii=False, indent=2))
        else:
            meta = TASK_METADATA[args.task]
            print(f"### 事项 {args.task} 判定结果：{status}")
            print(f"- **明细**：{detail}")
            print(f"- **表格预览**：| {meta['title']} | {status} | {detail} |")
        return 0

    # 模式 C：完整角色分流主流程（初始探测 -> 客户经理 / 网点主任）
    workflow_out = run_role_aware_workflow(
        apis_dir=apis_dir,
        context_params=ctx,
        force_mock=args.mock,
        mock_role=args.mock_role,
        allow_fallback=args.allow_fallback,
        ssl_verify_override=ssl_override,
        timeout=args.timeout,
        manual_overrides=manual_overrides,
    )

    if args.json:
        print(json.dumps(workflow_out, ensure_ascii=False, indent=2))
    else:
        print(workflow_out["markdown"])

    return 0 if workflow_out.get("ok", False) else 1


if __name__ == "__main__":
    sys.exit(main())
