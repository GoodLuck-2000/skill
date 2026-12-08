# -*- coding: utf-8 -*-
"""从宿主环境变量 ROUTER_CONFIG_VARIABLES 提取 commonParam 同级运行时参数。"""
from __future__ import annotations

import argparse
import json
import os
import sys
from typing import Any, Dict, Iterable, List, Optional, Tuple

DEFAULT_TARGET_PARAMS: Tuple[str, ...] = ("questionId", "usap", "eimoOrgNo")


def read_router_config_from_environment(*, environ: Optional[Dict[str, str]] = None) -> Optional[str]:
    """读取宿主注入的 ROUTER_CONFIG_VARIABLES（兼容 CONFIG_VARIABLES / config_variables）环境变量。"""
    source = os.environ if environ is None else environ
    for env_key in ("ROUTER_CONFIG_VARIABLES", "CONFIG_VARIABLES", "config_variables"):
        val = source.get(env_key)
        if val is not None and str(val).strip():
            return val
    return None


def _normalize_scalar(value: Any) -> Optional[str]:
    """将标量参数值规范化为去空白非空字符串；布尔、空值或复合对象返回 None。"""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return str(value)
    if isinstance(value, str):
        stripped = value.strip()
        return stripped if stripped else None
    return None


def _extract_from_entries(container: Any) -> Dict[str, Any]:
    """从 [{name, value}, ...] 列表或 {key: value} 字典中提取键值映射。"""
    extracted: Dict[str, Any] = {}
    if isinstance(container, list):
        for entry in container:
            if not isinstance(entry, dict):
                continue
            name = entry.get("name")
            if isinstance(name, str) and name and "value" in entry:
                extracted[name] = entry["value"]
    elif isinstance(container, dict):
        for k, v in container.items():
            if isinstance(k, str) and k:
                extracted[k] = v
    return extracted


def parse_router_config(router_config_str: Optional[str]) -> Tuple[Dict[str, Any], Optional[str]]:
    """
    解析 ROUTER_CONFIG_VARIABLES，提取 commonParam 内部及同级参数。
    返回 (参数字典, 错误原因码)。
    """
    if router_config_str is None or not str(router_config_str).strip():
        return {}, "missing_router_config"

    try:
        parsed = json.loads(router_config_str)
    except (ValueError, TypeError, RecursionError):
        return {}, "invalid_router_config_json"

    if not isinstance(parsed, (list, dict)):
        return {}, "invalid_router_config_shape"

    outer_map = _extract_from_entries(parsed)
    merged: Dict[str, Any] = {
        k: v for k, v in outer_map.items() if k != "commonParam"
    }

    if "commonParam" in outer_map:
        common_raw = outer_map["commonParam"]
        if isinstance(common_raw, str):
            try:
                common_raw = json.loads(common_raw)
            except (ValueError, TypeError, RecursionError):
                return merged, "invalid_common_param_json"
        if isinstance(common_raw, (list, dict)):
            merged.update(_extract_from_entries(common_raw))
        else:
            return merged, "invalid_common_param_shape"

    return merged, None


def get_common_parameter(
    router_config_str: Optional[str],
    parameter_name: str,
) -> Optional[str]:
    """按参数名提取单个公共参数值（未找到或格式无效时返回 None）。"""
    if not isinstance(parameter_name, str) or not parameter_name:
        raise ValueError("parameter_name must be a non-empty string")
    raw_map, _ = parse_router_config(router_config_str)
    return _normalize_scalar(raw_map.get(parameter_name))


def resolve_runtime_params(
    router_config_str: Optional[str] = None,
    *,
    names: Iterable[str] = DEFAULT_TARGET_PARAMS,
    environ: Optional[Dict[str, str]] = None,
) -> Dict[str, Optional[str]]:
    """
    读取 ROUTER_CONFIG_VARIABLES 并提取 questionId、usap、eimoOrgNo 等同级参数。
    未配置或字段缺失时对应键值为 None，不阻断 CLI 显式入参与本地默认回退。
    """
    raw = (
        read_router_config_from_environment(environ=environ)
        if router_config_str is None
        else router_config_str
    )
    raw_map, _ = parse_router_config(raw)
    return {name: _normalize_scalar(raw_map.get(name)) for name in names}


def main(argv: Optional[List[str]] = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8")
            except Exception:
                pass
        parser = argparse.ArgumentParser(
        description="解析 ROUTER_CONFIG_VARIABLES 中的 questionId、usap、eimoOrgNo 参数"
    )
    parser.add_argument(
        "--names",
        nargs="+",
        default=list(DEFAULT_TARGET_PARAMS),
        help="要提取的参数名列表（默认: questionId usap eimoOrgNo）",
    )
    args = parser.parse_args(argv)
    raw = read_router_config_from_environment()
    _, err = parse_router_config(raw)
    params = resolve_runtime_params(raw, names=args.names)
    print(
        json.dumps(
            {
                "ok": err is None,
                "error_reason": err,
                "params": params,
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
