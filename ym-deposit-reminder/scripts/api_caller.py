# -*- coding: utf-8 -*-
"""
通用 HTTP 接口调用脚本 (Generic API Caller)
==========================================
面向 Agent Skill 的轻量、可插拔、零业务耦合的同步 HTTP CLI 调用模块。
支持两种调用模式：
  1. 规范驱动模式（推荐）：通过 `--api-id <api_id>` 或 `--api-file <path>` 自动读取
     `references/apis/<api_id>.json` 中的 url / method / headers / params / body_type / body，
     并支持命令行参数动态覆盖与 `{{ENV_VAR}}` 占位符注入。
  2. 直传模式：直接传入 `--method` 与 `--endpoint`（配合环境变量 `SKILL_API_BASE_URL`）。

环境变量配置（全部可选）:
  SKILL_API_ENV               (可选) 切换 references/api_envs.json 中激活的环境名（如 test / prod）
  SKILL_API_BASE_URL_<SVC>    (可选) 按单接口 service 分组覆盖根前缀（如 SKILL_API_BASE_URL_ELYMS / SKILL_API_BASE_URL_YMS）
  SKILL_API_BASE_URLS         (可选) JSON 映射一次性覆盖多个 service 根前缀（如 '{"elyms":"...","yms":"..."}'）
  SKILL_API_ENVS_FILE         (可选) 自定义环境配置文件路径（默认读取 apis 目录同级上级 references/api_envs.json）
  SKILL_API_BASE_URL          (可选) 全局基础域名；用于无 service 分组的单接口相对路径或直传 --endpoint 模式
  SKILL_API_TOKEN             (可选) Bearer 鉴权凭证，自动注入 Authorization 或替换 {{SKILL_API_TOKEN}}
  SKILL_API_SSL_VERIFY        (可选) SSL 校验开关: true(默认) / false / CA证书路径
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import warnings
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union
from urllib.parse import urlsplit

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parent))

from _bootstrap import ensure_venv

ensure_venv()

try:
    import requests
    import urllib3
    from requests.adapters import HTTPAdapter
    from urllib3.util.retry import Retry
except ImportError as exc:
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            try:
                _stream.reconfigure(encoding="utf-8")
            except Exception:
                pass
    print(
        json.dumps(
            {
                "ok": False,
                "error_type": "DEPENDENCY_ERROR",
                "status_code": None,
                "error_message": f"DEPENDENCY_ERROR: 缺少运行依赖 {exc.name or 'requests'}，Skill 运行环境不可用，请立即停止并报告管理员，严禁擅自 pip install 或手写替代脚本。",
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    sys.exit(1)

SKILL_ROOT = Path(__file__).resolve().parent.parent
MAX_STDOUT_CHARS = 3000
DEFAULT_CONNECT_TIMEOUT = 5.0
DEFAULT_READ_TIMEOUT = 15.0
DEFAULT_OUTPUT_PATH = "./output/api_response.json"
DEFAULT_APIS_DIR = str(SKILL_ROOT / "references" / "apis")
ERROR_DETAIL_MAX_CHARS = 500
IDEMPOTENT_METHODS = frozenset(["HEAD", "GET", "OPTIONS", "PUT", "DELETE"])
SUPPORTED_METHODS = ["GET", "POST", "PUT", "DELETE", "PATCH", "HEAD", "OPTIONS"]
ENV_PLACEHOLDER_RE = re.compile(r"\{\{\s*([A-Za-z_][A-Za-z0-9_]*)\s*\}\}")


def _configure_utf8_stdio() -> None:
    """确保 Windows/Linux 控制台均以 UTF-8 输出 JSON，避免中文编码异常。"""
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8")
            except Exception:
                pass


def _make_error(
    error_type: str,
    error_message: str,
    status_code: Optional[int] = None,
    error_detail: str = "",
) -> Dict[str, Any]:
    payload: Dict[str, Any] = {
        "ok": False,
        "error_type": error_type,
        "status_code": status_code,
        "error_message": error_message,
    }
    if error_detail:
        payload["error_detail"] = error_detail[:ERROR_DETAIL_MAX_CHARS]
    return payload


def _parse_ssl_verify(raw_value: Optional[str]) -> Tuple[Union[bool, str], Optional[Dict[str, Any]]]:
    """解析 SKILL_API_SSL_VERIFY 环境变量。"""
    val = (raw_value or "").strip()
    if not val or val.lower() in {"true", "1", "yes", "on"}:
        return True, None
    if val.lower() in {"false", "0", "no", "off"}:
        return False, None

    ca_path = Path(val)
    if not ca_path.is_file():
        return True, _make_error(
            error_type="CONFIG_ERROR",
            error_message=f"环境变量 SKILL_API_SSL_VERIFY 指定的 CA 证书文件不存在: {val}",
        )
    return str(ca_path), None


def _build_url(base_url: str, endpoint: str) -> str:
    """安全拼接基础域名与相对路径，保留 base_url 中的前缀路径。"""
    clean_base = base_url.rstrip("/")
    clean_ep = endpoint.strip()
    if not clean_ep or clean_ep == "/":
        return clean_base
    if clean_ep.startswith("?"):
        return f"{clean_base}{clean_ep}"
    return f"{clean_base}/{clean_ep.lstrip('/')}"


def _resolve_placeholders(
    text: str,
    allow_empty_vars: Optional[set[str]] = None,
) -> Tuple[str, bool, Optional[Dict[str, Any]]]:
    """
    展开字符串中的 `{{ENV_VAR}}` 占位符。
    返回 (替换后字符串, 是否包含未设置的可选变量, 错误对象)。
    """
    missing_optional = False
    allowed = allow_empty_vars or set()

    def _replacer(match: re.Match[str]) -> str:
        nonlocal missing_optional
        var_name = match.group(1)
        val = os.environ.get(var_name, "").strip()
        if not val:
            if var_name in allowed:
                missing_optional = True
                return ""
            raise KeyError(var_name)
        return val

    try:
        resolved = ENV_PLACEHOLDER_RE.sub(_replacer, text)
    except KeyError as exc:
        return text, False, _make_error(
            error_type="CONFIG_ERROR",
            error_message=f"接口配置依赖环境变量 {exc.args[0]}，但当前环境未设置。",
        )
    return resolved, missing_optional, None


def _resolve_target_url(raw_url_or_endpoint: str, is_spec_url: bool) -> Tuple[str, Optional[Dict[str, Any]]]:
    """解析目标完整 URL（兼容相对 endpoint 与规范 JSON 中的完整 url）。"""
    resolved_url, _, err = _resolve_placeholders(raw_url_or_endpoint.strip())
    if err is not None:
        return "", err

    base_url = os.environ.get("SKILL_API_BASE_URL", "").strip()
    is_absolute = resolved_url.startswith(("http://", "https://"))

    if is_absolute:
        if base_url:
            if not base_url.startswith(("http://", "https://")):
                return "", _make_error(
                    error_type="CONFIG_ERROR",
                    error_message=f"环境变量 SKILL_API_BASE_URL 格式无效（需以 http:// 或 https:// 开头）: {base_url}",
                )
            parts = urlsplit(resolved_url)
            suffix = parts.path or ""
            if parts.query:
                suffix = f"{suffix}?{parts.query}"
            return _build_url(base_url, suffix), None
        return resolved_url, None

    if not base_url:
        hint = "请配置环境变量 SKILL_API_BASE_URL" if not is_spec_url else "规范文件中的相对 url 需配合环境变量 SKILL_API_BASE_URL"
        return "", _make_error(
            error_type="CONFIG_ERROR",
            error_message=f"缺少环境变量 SKILL_API_BASE_URL（{hint}，例如 https://api.example.com）。",
        )

    if not base_url.startswith(("http://", "https://")):
        return "", _make_error(
            error_type="CONFIG_ERROR",
            error_message=f"环境变量 SKILL_API_BASE_URL 格式无效（需以 http:// 或 https:// 开头）: {base_url}",
        )

    return _build_url(base_url, resolved_url), None


def _build_session(
    token: str,
    spec_headers: Optional[Dict[str, Any]] = None,
    extra_headers: Optional[Dict[str, str]] = None,
) -> Tuple[requests.Session, Optional[Dict[str, Any]]]:
    """创建带连接池、幂等指数退避重试及鉴权头的 Session。"""
    session = requests.Session()
    retry_strategy = Retry(
        total=3,
        backoff_factor=0.5,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=IDEMPOTENT_METHODS,
        raise_on_status=False,
    )
    adapter = HTTPAdapter(max_retries=retry_strategy)
    session.mount("http://", adapter)
    session.mount("https://", adapter)

    headers: Dict[str, str] = {"Accept": "application/json"}

    def _set_header(k: str, v: str) -> None:
        existing_lower = {ek.lower(): ek for ek in headers}
        if k.lower() in existing_lower:
            headers.pop(existing_lower[k.lower()])
        headers[k] = v

    if spec_headers:
        for k, raw_v in spec_headers.items():
            resolved_v, missing_opt, err = _resolve_placeholders(str(raw_v), allow_empty_vars={"SKILL_API_TOKEN"})
            if err is not None:
                session.close()
                return session, err
            if missing_opt and k.lower() == "authorization":
                continue
            _set_header(k, resolved_v)

    if token and not any(k.lower() == "authorization" for k in headers):
        _set_header("Authorization", f"Bearer {token}")

    if extra_headers:
        for k, v in extra_headers.items():
            _set_header(k, str(v))

    session.headers.update(headers)
    return session, None


def _extract_timeout_kind(exc: BaseException) -> Optional[str]:
    """判断异常链中是否包含超时异常（兼容 Retry 耗尽后 ReadTimeoutError 被包装为 ConnectionError）。"""
    visited = set()
    stack: list[Any] = [exc]
    while stack:
        curr = stack.pop()
        if curr is None or id(curr) in visited:
            continue
        visited.add(id(curr))

        if isinstance(curr, (requests.exceptions.ConnectTimeout, urllib3.exceptions.ConnectTimeoutError)):
            return "连接超时"
        if isinstance(curr, (requests.exceptions.ReadTimeout, urllib3.exceptions.ReadTimeoutError)):
            return "读取超时"
        if isinstance(curr, (requests.exceptions.Timeout, urllib3.exceptions.TimeoutError, TimeoutError)):
            return "请求超时"

        reason = getattr(curr, "reason", None)
        if isinstance(reason, BaseException):
            stack.append(reason)
        if getattr(curr, "__cause__", None) is not None:
            stack.append(curr.__cause__)
        if getattr(curr, "__context__", None) is not None:
            stack.append(curr.__context__)
        for arg in getattr(curr, "args", ()) or ():
            if isinstance(arg, BaseException):
                stack.append(arg)
    return None


def _parse_json_arg(raw: Optional[str], arg_name: str, expect_dict: bool = False) -> Tuple[Any, Optional[Dict[str, Any]]]:
    """解析 CLI 传入的 JSON 字符串参数。"""
    if raw is None or raw.strip() == "":
        return None, None
    try:
        parsed = json.loads(raw)
    except json.JSONDecodeError as exc:
        return None, _make_error(
            error_type="INVALID_ARGUMENT",
            error_message=f"参数 {arg_name} 不是合法的 JSON 字符串: {exc.msg}",
            error_detail=str(exc),
        )
    if expect_dict and not isinstance(parsed, dict):
        return None, _make_error(
            error_type="INVALID_ARGUMENT",
            error_message=f"参数 {arg_name} 必须是 JSON 对象（例如 '{{\"key\": \"value\"}}'）",
        )
    return parsed, None


def _resolve_apis_dir(apis_dir: str) -> Path:
    dir_path = Path(apis_dir)
    if not dir_path.is_absolute() and not dir_path.exists():
        candidate = SKILL_ROOT / dir_path
        if candidate.exists():
            return candidate
    return dir_path


def load_api_spec(
    api_id: Optional[str] = None,
    api_file: Optional[str] = None,
    apis_dir: str = DEFAULT_APIS_DIR,
) -> Tuple[Optional[Dict[str, Any]], Optional[Dict[str, Any]]]:
    """加载 `references/apis/<api_id>.json` 单接口规范文件。"""
    resolved_apis_dir = _resolve_apis_dir(apis_dir)
    if api_file:
        target = Path(api_file)
        if not target.is_absolute() and not target.exists():
            candidate = SKILL_ROOT / target
            if candidate.exists():
                target = candidate
    elif api_id:
        clean_id = api_id[:-5] if api_id.endswith(".json") else api_id
        target = resolved_apis_dir / f"{clean_id}.json"
    else:
        return None, None

    if not target.is_file():
        return None, _make_error(
            error_type="CONFIG_ERROR",
            error_message=f"未找到接口规范文件: {target.as_posix()}",
        )

    try:
        spec = json.loads(target.read_text(encoding="utf-8"))
    except Exception as exc:
        return None, _make_error(
            error_type="CONFIG_ERROR",
            error_message=f"解析接口规范文件失败 ({target.as_posix()}): {exc}",
        )

    if not isinstance(spec, dict) or not spec.get("url"):
        return None, _make_error(
            error_type="CONFIG_ERROR",
            error_message=f"接口规范文件缺少必填字段 url: {target.as_posix()}",
        )
    return spec, None


def _normalize_service_env_key(service: str) -> str:
    return re.sub(r"[^A-Za-z0-9]+", "_", service.strip()).upper().strip("_")


def load_api_envs(
    apis_dir: str = DEFAULT_APIS_DIR,
    envs_file: Optional[str] = None,
) -> Tuple[Dict[str, Any], Optional[Dict[str, Any]]]:
    """加载多环境与公共请求头配置（references/api_envs.json，若未显式指定且文件不存在则静默回退为空）。"""
    explicit = (envs_file or "").strip() or os.environ.get("SKILL_API_ENVS_FILE", "").strip()
    if explicit:
        target = Path(explicit)
        if not target.is_absolute() and not target.exists():
            candidate = SKILL_ROOT / target
            if candidate.exists():
                target = candidate
        if not target.is_file():
            return {}, _make_error(
                error_type="CONFIG_ERROR",
                error_message=f"指定的环境配置文件不存在: {target.as_posix()}",
            )
    else:
        target = _resolve_apis_dir(apis_dir).parent / "api_envs.json"
        if not target.is_file():
            return {}, None

    try:
        cfg = json.loads(target.read_text(encoding="utf-8"))
    except Exception as exc:
        return {}, _make_error(
            error_type="CONFIG_ERROR",
            error_message=f"解析环境配置文件失败 ({target.as_posix()}): {exc}",
        )
    if not isinstance(cfg, dict):
        return {}, _make_error(
            error_type="CONFIG_ERROR",
            error_message=f"环境配置文件根节点必须是 JSON 对象: {target.as_posix()}",
        )
    return cfg, None


def _resolve_service_base_url(
    service: str,
    env_cfg: Dict[str, Any],
) -> Tuple[str, str, Optional[Dict[str, Any]]]:
    """
    按三层优先级解析服务分组的根地址：
      1. SKILL_API_BASE_URL_<SERVICE>
      2. SKILL_API_BASE_URLS (JSON)
      3. api_envs.json -> envs[SKILL_API_ENV or active_env][service]
    """
    svc = service.strip()
    svc_key = _normalize_service_env_key(svc)
    if svc_key:
        single_env_name = f"SKILL_API_BASE_URL_{svc_key}"
        single_val = os.environ.get(single_env_name, "").strip()
        if single_val:
            return single_val, f"env:{single_env_name}", None

    raw_urls_map = os.environ.get("SKILL_API_BASE_URLS", "").strip()
    if raw_urls_map:
        try:
            urls_map = json.loads(raw_urls_map)
        except json.JSONDecodeError as exc:
            return "", "", _make_error(
                error_type="CONFIG_ERROR",
                error_message=f"环境变量 SKILL_API_BASE_URLS 不是合法的 JSON: {exc.msg}",
            )
        if not isinstance(urls_map, dict):
            return "", "", _make_error(
                error_type="CONFIG_ERROR",
                error_message="环境变量 SKILL_API_BASE_URLS 必须是 JSON 对象（例如 '{\"elyms\":\"https://...\"}'）",
            )
        matched = urls_map.get(svc)
        if matched is None:
            lower_map = {str(k).lower(): v for k, v in urls_map.items()}
            matched = lower_map.get(svc.lower())
        if matched is not None and str(matched).strip():
            return str(matched).strip(), "env:SKILL_API_BASE_URLS", None

    explicit_env = os.environ.get("SKILL_API_ENV", "").strip()
    active_env = explicit_env or str(env_cfg.get("active_env") or "").strip()
    envs_map = env_cfg.get("envs")
    if active_env and isinstance(envs_map, dict):
        if explicit_env and explicit_env not in envs_map:
            return "", "", _make_error(
                error_type="CONFIG_ERROR",
                error_message=f"环境变量 SKILL_API_ENV={explicit_env} 在 api_envs.json 中未定义（可选: {', '.join(envs_map.keys())}）",
            )
        svc_map = envs_map.get(active_env)
        if isinstance(svc_map, dict):
            val = str(svc_map.get(svc) or "").strip()
            if val:
                return val, f"api_envs:{active_env}.{svc}", None

    return "", "", None


def resolve_spec_url(
    spec: Dict[str, Any],
    apis_dir: str = DEFAULT_APIS_DIR,
    endpoint_override: Optional[str] = None,
    envs_file: Optional[str] = None,
    env_cfg: Optional[Dict[str, Any]] = None,
) -> Tuple[str, Optional[Dict[str, Any]]]:
    """解析单接口规范最终目标 URL（支持 service 分组环境前缀、环境变量覆盖与完整 URL 回退）。"""
    if endpoint_override:
        return _resolve_target_url(endpoint_override, is_spec_url=True)

    raw_url, _, ph_err = _resolve_placeholders(str(spec.get("url") or "").strip())
    if ph_err is not None:
        return "", ph_err

    if env_cfg is None:
        env_cfg, env_err = load_api_envs(apis_dir=apis_dir, envs_file=envs_file)
        if env_err is not None:
            return "", env_err

    service = str(spec.get("service") or "").strip()
    is_abs = raw_url.startswith(("http://", "https://"))

    if service:
        base_url, _, svc_err = _resolve_service_base_url(service, env_cfg)
        if svc_err is not None:
            return "", svc_err
        if base_url:
            resolved_base, _, base_ph_err = _resolve_placeholders(base_url)
            if base_ph_err is not None:
                return "", base_ph_err
            if resolved_base.startswith("https://api.yourbank.com"):
                return "", _make_error(
                    error_type="PLACEHOLDER_UNCONFIGURED",
                    error_message=f"服务 {service} 尚未配置真实环境地址（暂定占位）",
                )
            if not resolved_base.startswith(("http://", "https://")):
                return "", _make_error(
                    error_type="CONFIG_ERROR",
                    error_message=f"服务 {service} 的基础地址格式无效（需以 http:// 或 https:// 开头）: {resolved_base}",
                )
            if is_abs:
                parts = urlsplit(raw_url)
                suffix = parts.path or ""
                if parts.query:
                    suffix = f"{suffix}?{parts.query}"
                return _build_url(resolved_base, suffix), None
            return _build_url(resolved_base, raw_url), None

        if is_abs and not raw_url.startswith("https://api.yourbank.com"):
            return raw_url, None

        svc_key = _normalize_service_env_key(service)
        return "", _make_error(
            error_type="PLACEHOLDER_UNCONFIGURED",
            error_message=f"服务 {service} 尚未配置有效环境地址（请配置 api_envs.json 或 SKILL_API_BASE_URL_{svc_key}）",
        )

    if raw_url.startswith("https://api.yourbank.com") and not os.environ.get("SKILL_API_BASE_URL", "").strip():
        return "", _make_error(
            error_type="PLACEHOLDER_UNCONFIGURED",
            error_message="接口地址尚未配置（暂定占位）",
        )
    return _resolve_target_url(raw_url, is_spec_url=True)


def list_api_specs(
    apis_dir: str = DEFAULT_APIS_DIR,
    envs_file: Optional[str] = None,
) -> Dict[str, Any]:
    """列出目录下所有可用接口的轻量摘要索引（不含完整报文，避免撑爆上下文）。"""
    dir_path = _resolve_apis_dir(apis_dir)
    if not dir_path.is_dir():
        return {"ok": True, "apis_dir": str(dir_path), "count": 0, "apis": []}

    env_cfg, env_err = load_api_envs(apis_dir=apis_dir, envs_file=envs_file)
    active_env = os.environ.get("SKILL_API_ENV", "").strip() or str(env_cfg.get("active_env") or "")

    items: List[Dict[str, Any]] = []
    for fp in sorted(dir_path.glob("*.json")):
        try:
            data = json.loads(fp.read_text(encoding="utf-8"))
            resolved_url, url_err = resolve_spec_url(
                data,
                apis_dir=apis_dir,
                envs_file=envs_file,
                env_cfg=env_cfg if env_err is None else {},
            )
            entry: Dict[str, Any] = {
                "api_id": fp.stem,
                "name": data.get("name", ""),
                "summary": data.get("summary", ""),
                "service": data.get("service", ""),
                "method": str(data.get("method", "GET")).upper(),
                "url": data.get("url", ""),
                "resolved_url": resolved_url,
                "configured": bool(resolved_url and url_err is None),
            }
            items.append(entry)
        except Exception as exc:
            items.append({"api_id": fp.stem, "error": f"解析失败: {exc}"})

    out: Dict[str, Any] = {
        "ok": True,
        "apis_dir": apis_dir.replace("\\", "/"),
        "count": len(items),
        "apis": items,
    }
    if active_env:
        out["active_env"] = active_env
    if env_err is not None:
        out["env_error"] = env_err.get("error_message", "")
    return out


def _deep_merge_dicts(base: Dict[str, Any], override: Dict[str, Any]) -> Dict[str, Any]:
    """递归合并字典，支持嵌套请求体（如 {\"data\": {\"idUsap\": ...}}）的局部覆盖。"""
    merged: Dict[str, Any] = dict(base)
    for k, v in override.items():
        if isinstance(v, dict) and isinstance(merged.get(k), dict):
            merged[k] = _deep_merge_dicts(merged[k], v)
        else:
            merged[k] = v
    return merged


def execute_request(
    method: Optional[str] = None,
    endpoint: Optional[str] = None,
    params: Optional[Dict[str, Any]] = None,
    body: Any = None,
    headers: Optional[Dict[str, str]] = None,
    output: Optional[str] = None,
    timeout: float = DEFAULT_READ_TIMEOUT,
    api_id: Optional[str] = None,
    api_file: Optional[str] = None,
    apis_dir: str = DEFAULT_APIS_DIR,
    envs_file: Optional[str] = None,
) -> Tuple[Dict[str, Any], int]:
    """
    执行 HTTP 请求并返回 (结构化结果字典, 进程退出码)。
    同时支持 `--api-id`/`--api-file` 规范模式与 `--endpoint` 直传模式。
    """
    spec: Optional[Dict[str, Any]] = None
    if api_id or api_file:
        spec, spec_err = load_api_spec(api_id=api_id, api_file=api_file, apis_dir=apis_dir)
        if spec_err is not None:
            return spec_err, 1

    if spec is not None:
        env_cfg, env_err = load_api_envs(apis_dir=apis_dir, envs_file=envs_file)
        if env_err is not None:
            return env_err, 1
        http_method = (method or spec.get("method") or "GET").upper()
        url, url_err = resolve_spec_url(
            spec,
            apis_dir=apis_dir,
            endpoint_override=endpoint,
            envs_file=envs_file,
            env_cfg=env_cfg,
        )
        if url_err is not None:
            return url_err, 1

        spec_params = spec.get("params") if isinstance(spec.get("params"), dict) else {}
        merged_params: Optional[Dict[str, Any]] = {**spec_params, **(params or {})} or None

        spec_body = spec.get("body")
        if body is None:
            merged_body = spec_body
        elif isinstance(spec_body, dict) and isinstance(body, dict):
            merged_body = _deep_merge_dicts(spec_body, body)
        else:
            merged_body = body

        body_type = str(spec.get("body_type") or "json").strip().lower()
        common_headers = env_cfg.get("common_headers") if isinstance(env_cfg.get("common_headers"), dict) else {}
        raw_spec_headers = spec.get("headers") if isinstance(spec.get("headers"), dict) else {}
        merged_spec_headers = {**common_headers, **raw_spec_headers}
        spec_headers = merged_spec_headers or None
    else:
        if not endpoint:
            return _make_error(
                error_type="INVALID_ARGUMENT",
                error_message="请指定 --api-id / --api-file，或提供 --url / --endpoint。",
            ), 1
        http_method = (method or "GET").upper()
        url, url_err = _resolve_target_url(endpoint, is_spec_url=False)
        if url_err is not None:
            return url_err, 1
        merged_params = params
        merged_body = body
        body_type = "json"
        spec_headers = None

    verify_ssl, ssl_err = _parse_ssl_verify(os.environ.get("SKILL_API_SSL_VERIFY"))
    if ssl_err is not None:
        return ssl_err, 1

    if verify_ssl is False:
        warnings.simplefilter("ignore", urllib3.exceptions.InsecureRequestWarning)

    token = os.environ.get("SKILL_API_TOKEN", "").strip()
    req_timeout = (DEFAULT_CONNECT_TIMEOUT, float(timeout))

    session, sess_err = _build_session(token=token, spec_headers=spec_headers, extra_headers=headers)
    if sess_err is not None:
        return sess_err, 1

    req_kwargs: Dict[str, Any] = {
        "method": http_method,
        "url": url,
        "params": merged_params,
        "timeout": req_timeout,
        "verify": verify_ssl,
    }
    has_payload = merged_body is not None and not (http_method in {"GET", "HEAD", "OPTIONS"} and merged_body == {})
    if has_payload and body_type not in {"none", ""}:
        if body_type in {"form", "urlencoded", "x-www-form-urlencoded", "raw", "text"}:
            req_kwargs["data"] = merged_body
        else:
            req_kwargs["json"] = merged_body

    with session:
        try:
            resp = session.request(**req_kwargs)
            resp.raise_for_status()

            if not resp.content or not resp.text.strip():
                parsed_data: Any = None
            else:
                try:
                    parsed_data = resp.json()
                except (json.JSONDecodeError, ValueError) as exc:
                    return _make_error(
                        error_type="JSON_DECODE_ERROR",
                        status_code=resp.status_code,
                        error_message=f"HTTP {resp.status_code} 响应体不是合法的 JSON: {exc}",
                        error_detail=resp.text or "",
                    ), 1

        except requests.exceptions.Timeout as exc:
            kind = "连接超时" if isinstance(exc, requests.exceptions.ConnectTimeout) else "读取超时"
            return _make_error(
                error_type="TIMEOUT",
                error_message=f"请求{kind}（连接限制 {DEFAULT_CONNECT_TIMEOUT}s / 读取限制 {timeout}s）",
                error_detail=str(exc),
            ), 1

        except requests.exceptions.HTTPError as exc:
            status = exc.response.status_code if exc.response is not None else None
            raw_body = exc.response.text if exc.response is not None else str(exc)
            if status == 401:
                msg = "HTTP 401 未授权：鉴权凭证缺失或已过期，请检查 SKILL_API_TOKEN"
            elif status == 403:
                msg = "HTTP 403 拒绝访问：当前凭证权限不足"
            elif status == 404:
                msg = "HTTP 404 接口地址不存在，请核对 Endpoint/URL"
            elif status == 429:
                msg = "HTTP 429 请求触发限流（已达最大重试次数）"
            else:
                msg = f"HTTP {status} 服务端返回错误状态"
            return _make_error(
                error_type="HTTP_ERROR",
                status_code=status,
                error_message=msg,
                error_detail=raw_body or "",
            ), 1

        except requests.exceptions.RequestException as exc:
            timeout_kind = _extract_timeout_kind(exc)
            if timeout_kind is not None:
                return _make_error(
                    error_type="TIMEOUT",
                    error_message=f"请求{timeout_kind}（连接限制 {DEFAULT_CONNECT_TIMEOUT}s / 读取限制 {timeout}s）",
                    error_detail=str(exc),
                ), 1

            prefix = "SSL 证书校验失败" if isinstance(exc, requests.exceptions.SSLError) else "网络请求异常"
            return _make_error(
                error_type="REQUEST_ERROR",
                error_message=f"{prefix}: {str(exc)[:200]}",
                error_detail=str(exc),
            ), 1

    full_envelope: Dict[str, Any] = {
        "ok": True,
        "status_code": resp.status_code,
        "data": parsed_data,
    }
    full_stdout_text = json.dumps(full_envelope, ensure_ascii=False, indent=2)
    data_text = json.dumps(parsed_data, ensure_ascii=False, indent=2)
    char_count = len(data_text)

    explicit_output = (output or "").strip()
    if explicit_output or len(full_stdout_text) > MAX_STDOUT_CHARS:
        raw_target = explicit_output if explicit_output else DEFAULT_OUTPUT_PATH
        target_path = Path(raw_target)
        target_path.parent.mkdir(parents=True, exist_ok=True)
        target_path.write_text(data_text, encoding="utf-8")

        saved_to_display = raw_target.replace("\\", "/")
        summary: Dict[str, Any] = {
            "ok": True,
            "status_code": resp.status_code,
            "saved_to": saved_to_display,
            "char_count": char_count,
            "message": f"完整响应已写入 {saved_to_display}，禁止直接全量打印，请通过脚本按需提取字段。",
        }
        return summary, 0

    return full_envelope, 0


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="通用 HTTP CLI 接口调用器（支持 references/apis/<api_id>.json 规范驱动与环境变量隔离）"
    )
    parser.add_argument(
        "--api-id",
        default=None,
        help="单接口唯一标识（自动读取 references/apis/<api_id>.json）",
    )
    parser.add_argument(
        "--api-file",
        default=None,
        help="显式指定单接口 JSON 规范文件路径",
    )
    parser.add_argument(
        "--apis-dir",
        default=DEFAULT_APIS_DIR,
        help=f"单接口 JSON 规范目录 (默认: {DEFAULT_APIS_DIR})",
    )
    parser.add_argument(
        "--envs-file",
        default=None,
        help="显式指定多环境与公共请求头配置文件路径（默认读取 apis 同级上级 references/api_envs.json）",
    )
    parser.add_argument(
        "--list-apis",
        action="store_true",
        help="列出所有可用接口摘要索引并退出",
    )
    parser.add_argument(
        "--method",
        type=str.upper,
        choices=SUPPORTED_METHODS,
        default=None,
        help="HTTP 请求方法（规范模式下默认取 JSON 内定义，直传模式默认 GET）",
    )
    parser.add_argument(
        "--url",
        "--endpoint",
        dest="endpoint",
        default=None,
        help="目标完整 URL（如 https://api.example.com/v1/foo，无需环境变量）或相对路径（需配合 SKILL_API_BASE_URL）",
    )
    parser.add_argument(
        "--params",
        default=None,
        help="URL 查询参数 JSON 字符串（规范模式下会与 JSON 内 params 合并覆盖）",
    )
    parser.add_argument(
        "--body",
        default=None,
        help="请求体 JSON 字符串（规范模式下会与 JSON 内 body 合并覆盖）",
    )
    parser.add_argument(
        "--headers",
        default=None,
        help="附加请求头 JSON 字符串（可选）",
    )
    parser.add_argument(
        "--output",
        default=None,
        help=f"指定完整响应落盘的相对路径（超 {MAX_STDOUT_CHARS} 字符时默认写入 {DEFAULT_OUTPUT_PATH}）",
    )
    parser.add_argument(
        "--timeout",
        type=float,
        default=DEFAULT_READ_TIMEOUT,
        help=f"HTTP 读取超时时间（秒，默认: {DEFAULT_READ_TIMEOUT}；连接超时固定 {DEFAULT_CONNECT_TIMEOUT}s）",
    )
    return parser


def main(argv: Optional[list[str]] = None) -> int:
    _configure_utf8_stdio()
    parser = build_arg_parser()
    args = parser.parse_args(argv)

    if args.list_apis:
        print(json.dumps(list_api_specs(args.apis_dir, envs_file=args.envs_file), ensure_ascii=False, indent=2))
        return 0

    params, err = _parse_json_arg(args.params, "--params", expect_dict=True)
    if err is not None:
        print(json.dumps(err, ensure_ascii=False, indent=2))
        return 1

    body, err = _parse_json_arg(args.body, "--body", expect_dict=False)
    if err is not None:
        print(json.dumps(err, ensure_ascii=False, indent=2))
        return 1

    extra_headers, err = _parse_json_arg(args.headers, "--headers", expect_dict=True)
    if err is not None:
        print(json.dumps(err, ensure_ascii=False, indent=2))
        return 1

    result, exit_code = execute_request(
        method=args.method,
        endpoint=args.endpoint,
        params=params,
        body=body,
        headers=extra_headers,
        output=args.output,
        timeout=args.timeout,
        api_id=args.api_id,
        api_file=args.api_file,
        apis_dir=args.apis_dir,
        envs_file=args.envs_file,
    )
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return exit_code


if __name__ == "__main__":
    sys.exit(main())
