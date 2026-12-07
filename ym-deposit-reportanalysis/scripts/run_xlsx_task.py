"""Unified XLSX task runner: self-check, create, edit, convert, deliver, archive, and cleanup."""

from __future__ import annotations

import argparse
from contextlib import contextmanager, redirect_stderr, redirect_stdout
try:
    import fcntl
except ImportError:
    fcntl = None
import io
import json
import os
from pathlib import Path
import secrets
import sys
import tempfile

if __package__ in (None, ""):
    _scripts_dir = str(Path(__file__).resolve().parent)
    if _scripts_dir not in sys.path:
        sys.path.insert(0, _scripts_dir)

from _bootstrap import DependencyError, bootstrap

bootstrap()

from archive_delivery import (
    archive_delivery,
    choose_delivery_output,
    validate_delivery_output,
    validate_input_path,
    validate_output_path,
)
from artifact_files import _paths_alias
from cleanup_task import (
    TaskFiles,
    _unique_object,
    cleanup_task,
    plan_cleanup,
    retire_cleanup_manifest,
    seal_cleanup,
)
from controlled_cleanup import finalize_failed_cleanup
from office.runtime import check_runtime
from xlsx_delivery import (
    convert_spreadsheet_delivery,
    create_workbook_delivery,
    deliver_workbook,
    edit_workbook_delivery,
)
from xlsx_outcome import failure

MAX_TASK_BYTES = 2 * 1024 * 1024


def _runner_environment() -> None:
    if fcntl is None or not all(hasattr(fcntl, name) for name in ("flock", "LOCK_EX", "LOCK_NB", "LOCK_UN")):
        raise RuntimeError("Automatic task requires standard-library POSIX file locks")
    with TaskFiles():
        pass


def task_environment() -> dict:
    """Check mandatory runtime, file locks, safe descriptor ops, and task-root writability."""
    diagnostics = io.StringIO()
    try:
        with redirect_stdout(diagnostics), redirect_stderr(diagnostics):
            supported = check_runtime(require_openpyxl=True)
        if not supported:
            raise RuntimeError("Python/Expat/openpyxl runtime check failed: " + diagnostics.getvalue().strip())
    except (OSError, ValueError, RuntimeError) as exc:
        return {
            "status": "failed",
            "errors": [{"check": "python_expat_openpyxl_runtime", "reason": str(exc)}],
            "diagnostics": diagnostics.getvalue(),
        }
    try:
        _runner_environment()
    except (OSError, ValueError, RuntimeError) as exc:
        return {
            "status": "failed",
            "errors": [{"check": "file_locks_or_safe_file_operations", "reason": str(exc)}],
            "diagnostics": diagnostics.getvalue(),
        }
    try:
        with TaskFiles() as task:
            fcntl.flock(task.root, fcntl.LOCK_EX | fcntl.LOCK_NB)
            fcntl.flock(task.root, fcntl.LOCK_UN)
    except (OSError, ValueError, RuntimeError) as exc:
        return {
            "status": "failed",
            "errors": [{"check": "file_locks", "reason": str(exc)}],
            "diagnostics": diagnostics.getvalue(),
        }
    probe_verified = False
    warnings: list[str] = []
    try:
        with tempfile.TemporaryFile(mode="w+b", dir=".") as probe:
            fcntl.flock(probe.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
            probe.write(b"xlsx-task-check")
            probe.flush()
            os.fsync(probe.fileno())
            probe.seek(0)
            if probe.read() != b"xlsx-task-check":
                raise RuntimeError("Task root probe readback differs from written bytes")
            fcntl.flock(probe.fileno(), fcntl.LOCK_UN)
            probe_verified = True
    except (OSError, ValueError, RuntimeError) as exc:
        if not probe_verified:
            return {
                "status": "failed",
                "errors": [{"check": "task_root_write_or_probe_lock", "reason": str(exc)}],
                "diagnostics": diagnostics.getvalue(),
            }
        warnings.append("environment-warning: probe cleanup failed after successful checks: " + str(exc))
    return {"status": "ready", "errors": [], "warnings": warnings, "diagnostics": diagnostics.getvalue()}


def _environment_failure(report: dict) -> dict:
    reason = "; ".join(item["check"] + ": " + item["reason"] for item in report["errors"])
    return {
        **failure("environment_failed", reason, action="fix_environment"),
        "task_status": "environment_failed",
        "task_manifest": None,
        "cleanup": {"status": "not_started", "cleanup_complete": False},
        "environment": report,
    }


def check_task_runtime() -> bool:
    """Standalone diagnostic command matching the mandatory gate used by create/edit/convert/deliver."""
    report = task_environment()
    if report["status"] != "ready":
        print("check_kind=environment artifact_validation=not_run", file=sys.stderr, flush=True)
        print("auto-cleanup-check-failed: " + _environment_failure(report)["message"], file=sys.stderr, flush=True)
        return False
    print(report["diagnostics"], end="")
    for warning in report.get("warnings", []):
        print(warning, file=sys.stderr)
    print("auto-cleanup=available")
    print("output_dir=. writable=True")
    print("check_kind=environment artifact_validation=not_run")
    print("check-ok", flush=True)
    return True


@contextmanager
def question_id_configuration(question_id: str | None):
    """Allow an explicit host-supplied ID when no environment was forwarded."""
    if question_id is None:
        yield
        return
    from output_location import resolve_output_location

    raw = json.dumps({"commonParam": [{"name": "questionId", "value": question_id}]})
    selected = resolve_output_location(raw)
    if selected.used_fallback:
        raise ValueError("Invalid explicit questionId")
    previous = os.environ.get("ROUTER_CONFIG_VARIABLES")
    if previous is not None:
        existing = resolve_output_location(previous)
        if existing.used_fallback or existing.output_dir != selected.output_dir:
            raise ValueError("Explicit questionId conflicts with or cannot verify router configuration")
    try:
        if previous is None:
            os.environ["ROUTER_CONFIG_VARIABLES"] = raw
        yield
    finally:
        if previous is None:
            os.environ.pop("ROUTER_CONFIG_VARIABLES", None)


def _write_exclusive_file(task: TaskFiles, path: str, content: bytes) -> None:
    with task.parent(path) as (parent, leaf):
        descriptor = os.open(leaf, os.O_WRONLY | os.O_CREAT | os.O_EXCL | os.O_NOFOLLOW, 0o600, dir_fd=parent)
        with os.fdopen(descriptor, "wb") as handle:
            handle.write(content)
            handle.flush()
            os.fsync(handle.fileno())


def _finalize_manifest_cleanup(manifest: str, payload: dict, output_name: str, task: TaskFiles) -> dict:
    """Seal, clean, verify deliverable fingerprint, and retire manifest without altering primary status."""
    expected = task.inspect(output_name, contents=True)
    try:
        seal_cleanup(
            manifest,
            outcome="success",
            verified=True,
            archive_status=payload["archive_status"],
        )
        report = cleanup_task(manifest)
        if not isinstance(report, dict) or type(report.get("cleanup_complete")) is not bool:
            raise ValueError("Cleanup did not return a valid completion report")
        report = retire_cleanup_manifest(manifest, report)
    except (OSError, ValueError, RuntimeError, KeyError, TypeError) as exc:
        report = {
            "status": "failed",
            "cleanup_complete": False,
            "manifest_removed": False,
            "manifest_retained": manifest,
            "deleted": [],
            "retained": [],
            "failed": [{"path": manifest, "reason": str(exc)}],
        }
    current = task.inspect(output_name, contents=True)
    if not current.get("size") or current != expected:
        raise ValueError("Published spreadsheet changed or missing after cleanup; inspect before delivery")
    report["deliverables_unchanged"] = True
    payload["cleanup"] = report
    payload["task_manifest"] = None if report.get("manifest_removed") else manifest
    payload["task_status"] = "completed" if report.get("cleanup_complete") else "cleanup_incomplete"
    if not report.get("cleanup_complete"):
        reasons = [item["reason"] for key in ("failed", "retained") for item in report.get(key, [])]
        payload.setdefault("warnings", []).append("cleanup-warning: " + ("; ".join(reasons) or "temporary files retained"))
    return payload


def _cleanup_on_failure(manifest: str, result: dict) -> dict:
    try:
        with TaskFiles() as task:
            fcntl.flock(task.root, fcntl.LOCK_EX | fcntl.LOCK_NB)
            report = finalize_failed_cleanup(manifest)
        result.update(
            cleanup=report,
            task_manifest=None if report.get("manifest_removed") else manifest,
            task_status="failed_cleaned" if report.get("cleanup_complete") else "cleanup_incomplete",
            next_action="correct_request_and_start_new_task",
        )
    except (OSError, ValueError, RuntimeError, KeyError, TypeError) as exc:
        result.update(
            task_manifest=manifest,
            task_status="cleanup_incomplete",
            cleanup={"cleanup_complete": False, "status": "failed", "message": str(exc)},
        )
    return result


def _run_locked_task(
    *,
    mode: str,
    output_name: str,
    protected_inputs: list[str],
    spec: dict | None,
    operation,
) -> dict:
    environment = task_environment()
    if environment["status"] != "ready":
        return _environment_failure(environment)
    for warning in environment.get("warnings", []):
        print(warning, file=sys.stderr)

    protected = [Path(p).as_posix() for p in protected_inputs]
    for item in protected:
        validate_input_path(Path(item))
    chosen_output = choose_delivery_output(Path(output_name), protected_inputs=protected).as_posix()

    prefix = f"xlsx-{mode}-" + secrets.token_hex(12)
    manifest = prefix + ".cleanup.json"
    spec_file = prefix + ".spec.json"
    helper_files = [spec_file] if spec is not None else []
    if spec is not None:
        raw_spec = (json.dumps(spec, ensure_ascii=False, allow_nan=False) + "\n").encode("utf-8")
        if len(raw_spec) > MAX_TASK_BYTES:
            raise ValueError("Task JSON specification exceeds 2 MiB")
    else:
        raw_spec = b""

    plan_cleanup(manifest, files=helper_files, protected=protected, deliverables=[chosen_output])
    try:
        with TaskFiles() as task:
            if spec is not None:
                _write_exclusive_file(task, spec_file, raw_spec)
            fcntl.flock(task.root, fcntl.LOCK_EX | fcntl.LOCK_NB)
            try:
                if os.path.lexists(chosen_output):
                    raise ValueError("Output appeared while acquiring task lock")
                extra_protected = [spec_file] if spec is not None else []
                payload = operation(chosen_output, extra_protected)
                payload["environment"] = environment
                payload["warnings"] = list(dict.fromkeys(payload.get("warnings", []) + environment.get("warnings", [])))
                return _finalize_manifest_cleanup(manifest, payload, chosen_output, task)
            finally:
                fcntl.flock(task.root, fcntl.LOCK_UN)
    except DependencyError as exc:
        err = failure("dependency_missing", exc, action="stop_and_report_environment")
        return _cleanup_on_failure(manifest, err)
    except (OSError, ValueError, RuntimeError, KeyError, TypeError) as exc:
        err = failure(f"{mode}_failed", exc, action="correct_request_and_start_new_task")
        return _cleanup_on_failure(manifest, err)


def _deliver_task(
    staged_or_output: str,
    final_output: str | None,
    *,
    protected_inputs: list[str],
    source_path: str | None,
    manifest: str | None,
    remove_staged: bool,
    recalc: bool,
    recalc_timeout: int,
    allow_inherited_errors: bool,
) -> dict:
    environment = task_environment()
    if environment["status"] != "ready":
        return _environment_failure(environment)
    for warning in environment.get("warnings", []):
        print(warning, file=sys.stderr)

    with TaskFiles() as task:
        fcntl.flock(task.root, fcntl.LOCK_EX | fcntl.LOCK_NB)
        try:
            payload = deliver_workbook(
                staged_or_output,
                final_output,
                protected_inputs=protected_inputs,
                source_path=source_path,
                recalc=recalc,
                recalc_timeout=recalc_timeout,
                auto_version=(final_output is not None and not manifest),
                allow_inherited_errors=allow_inherited_errors,
                remove_staged=remove_staged,
            )
            payload["environment"] = environment
            payload["warnings"] = list(dict.fromkeys(payload.get("warnings", []) + environment.get("warnings", [])))
            if manifest:
                payload = _finalize_manifest_cleanup(manifest, payload, payload["output"], task)
            else:
                payload["task_manifest"] = None
                payload["task_status"] = "completed"
                payload["cleanup"] = {
                    "status": "not_required" if not remove_staged else "cleaned",
                    "cleanup_complete": True,
                    "manifest_removed": True,
                    "deliverables_unchanged": True,
                }
            return payload
        except DependencyError as exc:
            fcntl.flock(task.root, fcntl.LOCK_UN)
            err = failure("dependency_missing", exc, action="stop_and_report_environment")
            if manifest:
                return _cleanup_on_failure(manifest, err)
            raise
        except (OSError, ValueError, RuntimeError, KeyError, TypeError) as exc:
            fcntl.flock(task.root, fcntl.LOCK_UN)
            err = failure("deliver_failed", exc, action="correct_request_and_start_new_task")
            if manifest:
                return _cleanup_on_failure(manifest, err)
            raise
        finally:
            try:
                fcntl.flock(task.root, fcntl.LOCK_UN)
            except OSError:
                pass


def _resume_task(manifest: str) -> dict:
    environment = task_environment()
    if environment["status"] != "ready":
        return _environment_failure(environment)
    manifest = Path(manifest).as_posix()
    with TaskFiles() as task:
        fcntl.flock(task.root, fcntl.LOCK_EX | fcntl.LOCK_NB)
        try:
            data = task.load(manifest)
            deliverables = data.get("deliverables") or []
            if len(deliverables) != 1:
                raise ValueError("Resume requires a single declared deliverable")
            output_name = deliverables[0]
            if not os.path.lexists(output_name):
                raise ValueError(f"Deliverable {output_name!r} is missing; cannot resume delivery")
            protected = [item["path"] for item in data.get("protected", [])]
            archive_res = archive_delivery([output_name], protected)
            payload = {
                **archive_res,
                "status": "verified",
                "output": output_name,
                "output_dir": ".",
                "archive_output": archive_res["files"][0]["archive_output"] if archive_res.get("files") else None,
                "environment": environment,
            }
            return _finalize_manifest_cleanup(manifest, payload, output_name, task)
        finally:
            fcntl.flock(task.root, fcntl.LOCK_UN)


def compact_success_receipt(result: dict) -> dict:
    """Compact stdout projection only when primary task, archive, and cleanup all succeeded."""
    if result.get("status") not in ("verified", "edited") or result.get("task_status") != "completed":
        return result
    cleanup = result.get("cleanup")
    if not isinstance(cleanup, dict) or not cleanup.get("cleanup_complete"):
        return result
    if result.get("archive_status") != "success":
        return result
    return {
        "status": result["status"],
        "task_status": result["task_status"],
        "output": result.get("output"),
        "archive_status": result.get("archive_status"),
        "archive_output": result.get("archive_output"),
        "archive_user_notice": result.get("archive_user_notice"),
        "recalc": result.get("recalc"),
        "warnings": result.get("warnings", []),
        "cleanup": {
            "cleanup_complete": cleanup.get("cleanup_complete"),
            "manifest_removed": cleanup.get("manifest_removed"),
            "deliverables_unchanged": cleanup.get("deliverables_unchanged"),
        },
    }


def _read_stdin_json() -> dict:
    raw = sys.stdin.buffer.read(MAX_TASK_BYTES + 1)
    if len(raw) > MAX_TASK_BYTES:
        raise ValueError("Task specification JSON exceeds 2 MiB")
    if not raw.strip():
        raise ValueError("Empty stdin JSON specification")
    return json.loads(raw.decode("utf-8"), object_pairs_hook=_unique_object)


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)

    commands.add_parser("check", help="verify Python/Expat/openpyxl runtime, locks, and task-root writability")

    create_p = commands.add_parser("create", help="create a spreadsheet from stdin JSON spec, statically verify, archive, and clean")
    create_p.add_argument("output")
    create_p.add_argument("--protect-input", action="append", default=[])
    create_p.add_argument("--question-id", help="explicit trusted task ID when router environment is unavailable")
    create_p.add_argument("--compact-receipt", action="store_true")
    create_p.add_argument("--recalc", dest="recalc", action="store_true", help="enable LibreOffice recalculation")
    create_p.add_argument("--no-recalc", dest="recalc", action="store_false", help="skip LibreOffice recalculation (default)")
    create_p.set_defaults(recalc=False)
    create_p.add_argument("--timeout", type=int, default=30)

    edit_p = commands.add_parser("edit", help="edit an existing spreadsheet from stdin JSON spec, protect input, statically verify, and archive")
    edit_p.add_argument("source")
    edit_p.add_argument("output")
    edit_p.add_argument("--protect-input", action="append", default=[])
    edit_p.add_argument("--question-id")
    edit_p.add_argument("--compact-receipt", action="store_true")
    edit_p.add_argument("--recalc", dest="recalc", action="store_true", help="enable LibreOffice recalculation")
    edit_p.add_argument("--no-recalc", dest="recalc", action="store_false", help="skip LibreOffice recalculation (default)")
    edit_p.set_defaults(recalc=False)
    edit_p.add_argument("--timeout", type=int, default=30)
    edit_p.add_argument("--allow-inherited-errors", action="store_true")
    edit_p.add_argument("--allow-drop-shapes", action="store_true")

    convert_p = commands.add_parser("convert", help="convert between .csv/.tsv and .xlsx/.xltx, verify, and archive")
    convert_p.add_argument("source")
    convert_p.add_argument("output")
    convert_p.add_argument("--protect-input", action="append", default=[])
    convert_p.add_argument("--encoding")
    convert_p.add_argument("--question-id")
    convert_p.add_argument("--compact-receipt", action="store_true")
    convert_p.add_argument("--recalc", dest="recalc", action="store_true", help="enable LibreOffice recalculation")
    convert_p.add_argument("--no-recalc", dest="recalc", action="store_false", help="skip LibreOffice recalculation (default)")
    convert_p.set_defaults(recalc=False)
    convert_p.add_argument("--timeout", type=int, default=30)

    deliver_p = commands.add_parser("deliver", help="statically verify, publish, and archive an already-generated spreadsheet")
    deliver_p.add_argument("staged_or_output")
    deliver_p.add_argument("final_output", nargs="?")
    deliver_p.add_argument("--protect-input", action="append", default=[])
    deliver_p.add_argument("--source", help="original source file when delivering an edited workbook")
    deliver_p.add_argument("--manifest", help="optional cleanup_task.py manifest to seal and clean after delivery")
    deliver_p.add_argument("--remove-staged", action="store_true", help="remove staged_or_output after publishing final_output")
    deliver_p.add_argument("--question-id")
    deliver_p.add_argument("--compact-receipt", action="store_true")
    deliver_p.add_argument("--recalc", dest="recalc", action="store_true", help="enable LibreOffice recalculation")
    deliver_p.add_argument("--no-recalc", dest="recalc", action="store_false", help="skip LibreOffice recalculation (default)")
    deliver_p.set_defaults(recalc=False)
    deliver_p.add_argument("--timeout", type=int, default=30)
    deliver_p.add_argument("--allow-inherited-errors", action="store_true")

    resume_p = commands.add_parser("resume", help="resume archiving and cleanup for an existing manifest")
    resume_p.add_argument("manifest")
    resume_p.add_argument("--question-id")
    resume_p.add_argument("--compact-receipt", action="store_true")

    args = parser.parse_args(argv)
    try:
        if args.command == "check":
            return 0 if check_task_runtime() else 1

        with question_id_configuration(getattr(args, "question_id", None)):
            if args.command == "create":
                spec = _read_stdin_json()
                result = _run_locked_task(
                    mode="create",
                    output_name=args.output,
                    protected_inputs=args.protect_input,
                    spec=spec,
                    operation=lambda out, extra_prot: create_workbook_delivery(
                        spec,
                        out,
                        protected_inputs=[*args.protect_input, *extra_prot],
                        recalc=args.recalc,
                        recalc_timeout=args.timeout,
                        auto_version=False,
                    ),
                )
            elif args.command == "edit":
                spec = _read_stdin_json()
                protected = [args.source, *args.protect_input]
                result = _run_locked_task(
                    mode="edit",
                    output_name=args.output,
                    protected_inputs=protected,
                    spec=spec,
                    operation=lambda out, extra_prot: edit_workbook_delivery(
                        args.source,
                        out,
                        spec,
                        protected_inputs=[*args.protect_input, *extra_prot],
                        recalc=args.recalc,
                        recalc_timeout=args.timeout,
                        auto_version=False,
                        allow_inherited_errors=args.allow_inherited_errors,
                        allow_drop_shapes=args.allow_drop_shapes,
                    ),
                )
            elif args.command == "convert":
                protected = [args.source, *args.protect_input]
                result = _run_locked_task(
                    mode="convert",
                    output_name=args.output,
                    protected_inputs=protected,
                    spec=None,
                    operation=lambda out, extra_prot: convert_spreadsheet_delivery(
                        args.source,
                        out,
                        protected_inputs=[*args.protect_input, *extra_prot],
                        encoding=args.encoding,
                        recalc=args.recalc,
                        recalc_timeout=args.timeout,
                        auto_version=False,
                    ),
                )
            elif args.command == "deliver":
                result = _deliver_task(
                    args.staged_or_output,
                    args.final_output,
                    protected_inputs=args.protect_input,
                    source_path=args.source,
                    manifest=args.manifest,
                    remove_staged=args.remove_staged,
                    recalc=args.recalc,
                    recalc_timeout=args.timeout,
                    allow_inherited_errors=args.allow_inherited_errors,
                )
            else:
                result = _resume_task(args.manifest)

        visible = compact_success_receipt(result) if args.compact_receipt else result
        print(json.dumps(visible, ensure_ascii=True))
        return 1 if result["status"] == "failed" else 3 if result.get("task_status") == "cleanup_incomplete" else 0
    except DependencyError as exc:
        print(
            json.dumps(
                failure("dependency_missing", exc, action="stop_and_report_environment", task_status="not_started"),
                ensure_ascii=True,
            )
        )
        return 1
    except (OSError, ValueError, RuntimeError, KeyError, TypeError) as exc:
        print(
            json.dumps(
                failure("request_rejected", exc, action="inspect_request", task_status="not_started"),
                ensure_ascii=True,
            )
        )
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
