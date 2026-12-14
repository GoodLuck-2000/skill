"""Environment self-check and dependency gate for spreadsheet skills."""

import argparse
import importlib
import importlib.util
import os
from pathlib import Path
import sys

_SCRIPTS_DIR = str(Path(__file__).resolve().parent)
if _SCRIPTS_DIR not in sys.path:
    sys.path.append(_SCRIPTS_DIR)

from _bootstrap import bootstrap  # pylint: disable=wrong-import-position

bootstrap()


INPUT_ERROR_EXIT = 2
ENV_ERROR_EXIT = 3
DEFAULT_OUTPUT_NAME = "output.xlsx"

# 沙盒约定的可写工作目录占位符
WORKSPACE_PLACEHOLDER = "<workspace>"


def get_task_workspace():
    """获取 SKILL.md 定义的 ./ 任务工作目录（即 <workspace> 对应的真实目录）"""
    env_ws = os.environ.get("WORKSPACE_DIR")
    if env_ws:
        return env_ws
    return None


def output_candidates(output_path=None):
    """按优先级返回候选输出目录 [(label, path), ...] 与 --output 显式指定的相对子目录。前者会返回的 cwd 和 WORKSPACE_DIR taskworkspace """
    cwd = os.getcwd()

    # 获取任务工作目录（即 SKILL.md 定义的 ./）
    task_workspace = get_task_workspace()

    candidates = []

    # 1. 任务工作目录（SKILL.md 定义的 ./，即 <workspace>）-- 最高优先级
    if task_workspace:
        candidates.append(("./ (task workspace)", task_workspace))

    # 2. 当前工作目录（如果不是占位符且与 task_workspace 不同）
    if cwd and cwd != task_workspace and not (cwd.startswith("<") and cwd.endswith(">")):
        candidates.append(("cwd", cwd))

    # 3. 环境变量 WORKSPACE_DIR
    env_ws = os.environ.get("WORKSPACE_DIR")
    if env_ws and env_ws != task_workspace:
        candidates.append(("WORKSPACE_DIR", env_ws))

    explicit_dir = ""
    if output_path:
        dir_part = os.path.dirname(output_path)
        if dir_part and not os.path.isabs(dir_part) and not dir_part.startswith("~"):
            explicit_dir = os.path.join(cwd, dir_part)

    return candidates, explicit_dir


def _is_writable_dir(dir_path):
    """真实写入探测，避免 os.access 在只读 NFS 挂载上误判。"""
    if not dir_path:
        return False

    # <workspace> 是沙盒约定的可写工作目录占位符，直接视为可写
    if dir_path == WORKSPACE_PLACEHOLDER:
        return True

    # 其他占位符跳过
    if dir_path.startswith("<") and dir_path.endswith(">"):
        return False

    try:
        os.makedirs(dir_path, exist_ok=True)
        probe = os.path.join(dir_path, ".xlsx_write_probe")
        with open(probe, "w", encoding="utf-8") as f:
            f.write("ok")
        os.remove(probe)
        return True
    except OSError:
        return False


def resolve_output_dir(output_path):
    """多目标探测：返回第一个真实可写的目录下的输出文件完整路径；全部不可写则 exit 3。"""
    filename = os.path.basename(output_path or "").strip()
    if not filename:
        filename = DEFAULT_OUTPUT_NAME
    if not filename.lower().endswith((".xlsx", ".xlsm", ".xltx", ".csv", ".tsv")):
        filename = f"{filename}.xlsx"

    candidates, explicit_dir = output_candidates(output_path)

    # 用户显式给的相对子目录优先（如 ./workspace/x.pdf）
    if explicit_dir:
        candidates.insert(0, ("--output dir", explicit_dir))

    # 打印所有候选目录（调试用）
    # print(f"[DEBUG] Probing candidates:{len(candidates)}", file=sys.stderr)
    for label, d in candidates:
        print(f" - {label}: {d}", file=sys.stderr)

    # 探测候选目录
    for label, d in candidates:
        if d and _is_writable_dir(d):
            result = os.path.join(d, filename)
            print(f"[INFO] Using output directory: {label} -> {d}", file=sys.stderr)
            return result

    # 真的没办法了
    sys.stderr.write("Error: no writable output directory found\n")
    sys.exit(ENV_ERROR_EXIT)


def run_check():
    """环境自检"""
    try:
        import openpyxl  # pylint: disable=import-outside-toplevel
    except ImportError as exc:
        print(
            f"DEPENDENCY_ERROR: missing required spreadsheet dependency openpyxl ({exc}). "
            "Sandbox has no PyPI access; DO NOT run pip/pip3 install or search /opt/python. "
            "Stop all tool calls immediately and report this environment dependency failure to the user.",
            file=sys.stderr,
        )
        return ENV_ERROR_EXIT

    print(f"check-ok openpyxl={getattr(openpyxl, '__version__', 'unknown')}")
    pandas_spec = importlib.util.find_spec("pandas")
    if pandas_spec is None:
        print("check-ok pandas=missing")
    else:
        try:
            pandas_mod = importlib.import_module("pandas")
            print(f"check-ok pandas={getattr(pandas_mod, '__version__', 'available')}")
        except (ImportError, OSError, RuntimeError, ValueError) as exc:
            print(f"check-warn pandas=import_failed reason={exc}")

    scripts_root = Path(__file__).resolve().parent
    required_builtins = (
        "inspect_xlsx.py",
        "read_xlsx.py",
        "edit_xlsx.py",
        "render_xlsx.py",
        "autofit_xlsx.py",
        "recalc_audit.py",
        "deposit_calc.py",
        "run_py.py",
        "run_xlsx_task.py",
        "cleanup_task.py",
    )
    missing_builtins = [name for name in required_builtins if not (scripts_root / name).is_file()]
    if missing_builtins:
        print(f"Error: missing built-in skill script(s): {missing_builtins}", file=sys.stderr)
        return ENV_ERROR_EXIT
    if (scripts_root / ".venv" / "bin" / "python3").is_file():
        print("check-ok venv_bin=python3")
    elif (scripts_root / ".venv" / "bin" / "python").is_file():
        print("check-ok venv_bin=python")
    else:
        print("check-ok venv_bin=none (use python3 -I -B)")
    print("check-ok builtin_scripts=" + ",".join(required_builtins))

    # 输出当前工作目录和任务工作目录
    task_workspace = get_task_workspace()
    print(f"check-ok cwd={os.getcwd()}")
    print(f"check-ok task_workspace={task_workspace}")

    any_writable = False
    candidates, _ = output_candidates()
    for label, d in candidates:
        writable = bool(d) and _is_writable_dir(d)
        any_writable = any_writable or writable
        print(f" candidate {label}: writable={'yes' if writable else 'no'}")

    if not any_writable:
        print("Error: no writable output directory found", file=sys.stderr)
        return ENV_ERROR_EXIT
    return 0


def main():
    """CLI entrypoint for --check verification."""
    parser = argparse.ArgumentParser(description="环境检查.")
    parser.add_argument("--check", action="store_true",
                        help="运行环境检查")
    args = parser.parse_args()

    if args.check:
        sys.exit(run_check())


if __name__ == "__main__":
    main()
