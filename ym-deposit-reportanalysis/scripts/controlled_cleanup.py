"""Explicit, persistent task cleanup plans; never discover deletion targets."""
from __future__ import annotations

from contextlib import contextmanager
import errno
import hashlib
import json
import os
import stat
import secrets

SCHEMA = "xlsx_cleanup_v1"
MAX_ENTRIES = 2048
MAX_MANIFEST_BYTES = 2 * 1024 * 1024
MAX_FILE_BYTES = 128 * 1024 * 1024
OUTCOMES = ("success", "failed", "stopped", "retry")
ARCHIVE_STATUSES = ("success", "partial", "failed", "not_required")


def _has_invalid_rel_syntax(value, *, allow_dot_parts: bool) -> bool:
    bad_chars = ("\\", ":", "\0")
    if not isinstance(value, str) or not value or value.startswith("/") or any(ch in value for ch in bad_chars):
        return True
    bad_parts = ("", "..") if allow_dot_parts else ("", ".", "..")
    return any(part in bad_parts for part in value.split("/"))


def _parts(value):
    if _has_invalid_rel_syntax(value, allow_dot_parts=False):
        raise ValueError("Use normalized relative paths, without ./, links, or parent traversal")
    return tuple(value.split("/"))


def _normalize_protected_path(value):
    """Accept dot components only after validating the raw task-relative path."""
    if _has_invalid_rel_syntax(value, allow_dot_parts=True):
        raise ValueError("Use relative paths without empty components, links, or parent traversal")
    normalized = "/".join(part for part in value.split("/") if part != ".")
    _parts(normalized)
    return normalized


def _overlap(left, right):
    first, second = _parts(left), _parts(right)
    return first[:len(second)] == second or second[:len(first)] == first


def _identity(info):
    return [info.st_dev, info.st_ino]


class TaskFiles:
    """Pin traversal to directory descriptors; refuse unsupported platforms."""

    def __init__(self):
        self.root = None
        self.identity = None

    def __enter__(self):
        required = (os.open, os.stat, os.unlink, os.rmdir, os.rename, os.link)
        if (not hasattr(os, "O_NOFOLLOW") or not hasattr(os, "O_DIRECTORY")
                or any(item not in os.supports_dir_fd for item in required)):
            raise RuntimeError("Descriptor-relative no-follow cleanup is unavailable; no deletion attempted")
        self.root = os.open(".", os.O_RDONLY | getattr(os, "O_DIRECTORY") | getattr(os, "O_NOFOLLOW"))
        self.identity = _identity(os.fstat(self.root))
        return self

    def __exit__(self, *_):
        if self.root is not None:
            os.close(self.root)
            self.root = None

    @contextmanager
    def parent(self, path):
        """Yield parent directory descriptor and leaf name along a symlink-free path."""
        parts = _parts(path)
        descriptor = os.dup(self.root)
        try:
            for part in parts[:-1]:
                next_descriptor = os.open(
                    part,
                    os.O_RDONLY | getattr(os, "O_DIRECTORY") | getattr(os, "O_NOFOLLOW"),
                    dir_fd=descriptor,
                )
                os.close(descriptor)
                descriptor = next_descriptor
            yield descriptor, parts[-1]
        finally:
            os.close(descriptor)

    @staticmethod
    def _fingerprint_stream(stream, path: str, identity: tuple, limit: int) -> dict:
        start = os.fstat(stream.fileno())
        if not stat.S_ISREG(start.st_mode) or _identity(start) != identity:
            raise ValueError("File changed while opening: " + path)
        if start.st_size > limit:
            raise ValueError("File exceeds cleanup fingerprint limit: " + path)
        digest = hashlib.sha256()
        total = 0
        while chunk := stream.read(1024 * 1024):
            total += len(chunk)
            if total > limit:
                raise ValueError("File grew beyond fingerprint limit: " + path)
            digest.update(chunk)
        end = os.fstat(stream.fileno())
        if (start.st_size, start.st_mtime_ns, start.st_nlink) != (
                end.st_size, end.st_mtime_ns, end.st_nlink):
            raise ValueError("File changed while fingerprinting: " + path)
        return {
            "size": end.st_size,
            "mtime_ns": end.st_mtime_ns,
            "links": end.st_nlink,
            "sha256": digest.hexdigest(),
        }

    def inspect(self, path, *, contents=False, limit=MAX_FILE_BYTES):
        """Inspect a relative file or directory entry without following final symlinks."""
        with self.parent(path) as (parent, name):
            info = os.stat(name, dir_fd=parent, follow_symlinks=False)
            if stat.S_ISDIR(info.st_mode):
                if contents:
                    raise ValueError("Expected a regular file: " + path)
                return {"kind": "directory", "identity": _identity(info)}
            if not stat.S_ISREG(info.st_mode):
                raise ValueError("Symlink or special file refused: " + path)
            result = {
                "kind": "file",
                "identity": _identity(info),
                "size": info.st_size,
                "mtime_ns": info.st_mtime_ns,
                "links": info.st_nlink,
            }
            if not contents:
                return result
            flags = os.O_RDONLY | getattr(os, "O_NOFOLLOW") | getattr(os, "O_NONBLOCK", 0)
            with os.fdopen(os.open(name, flags, dir_fd=parent), "rb") as stream:
                result.update(self._fingerprint_stream(stream, path, result["identity"], limit))
            return result

    def optional(self, path, *, contents=False):
        """Inspect path if present, returning None on FileNotFoundError."""
        try:
            return self.inspect(path, contents=contents)
        except FileNotFoundError:
            return None

    def load(self, path):
        """Read and strictly decode a bounded JSON manifest file."""
        with self.parent(path) as (parent, name):
            flags = os.O_RDONLY | getattr(os, "O_NOFOLLOW") | getattr(os, "O_NONBLOCK", 0)
            descriptor = os.open(name, flags, dir_fd=parent)
            with os.fdopen(descriptor, "rb") as stream:
                info = os.fstat(stream.fileno())
                if not stat.S_ISREG(info.st_mode) or info.st_size > MAX_MANIFEST_BYTES:
                    raise ValueError("Manifest must be a bounded regular file")
                raw = stream.read(MAX_MANIFEST_BYTES + 1)
                if len(raw) > MAX_MANIFEST_BYTES:
                    raise ValueError("Manifest is too large")
        return json.loads(raw, object_pairs_hook=_unique_object)

    def save(self, path, data, *, new=False):
        """Atomically write a cleanup manifest JSON file inside the task directory."""
        raw = (json.dumps(data, ensure_ascii=False, indent=2) + "\n").encode("utf-8")
        if len(raw) > MAX_MANIFEST_BYTES:
            raise ValueError("Manifest exceeds size budget")
        with self.parent(path) as (parent, name):
            temporary = ".xlsx-cleanup-" + secrets.token_hex(16) + ".tmp"
            flags = os.O_WRONLY | os.O_CREAT | os.O_EXCL | getattr(os, "O_NOFOLLOW")
            descriptor = os.open(temporary, flags, 0o600, dir_fd=self.root)
            try:
                with os.fdopen(descriptor, "wb") as stream:
                    stream.write(raw)
                    stream.flush()
                    os.fsync(stream.fileno())
                if new:
                    os.link(
                        temporary,
                        name,
                        src_dir_fd=self.root,
                        dst_dir_fd=parent,
                        follow_symlinks=False,
                    )
                else:
                    self.inspect(path, contents=True, limit=MAX_MANIFEST_BYTES)
                    os.replace(temporary, name, src_dir_fd=self.root, dst_dir_fd=parent)
            finally:
                try:
                    os.unlink(temporary, dir_fd=self.root)
                except FileNotFoundError:
                    pass


def _unique_object(pairs):
    result = {}
    for key, value in pairs:
        if key in result:
            raise ValueError("Duplicate manifest key: " + key)
        result[key] = value
    return result


def _is_exact_int(value) -> bool:
    return isinstance(value, int) and not isinstance(value, bool)


def _valid_snapshot(value, *, file_only=False):
    if value is None:
        return True
    if not isinstance(value, dict) or value.get("kind") not in ("file", "directory"):
        return False
    identity = value.get("identity")
    valid = isinstance(identity, list) and len(identity) == 2 and all(_is_exact_int(i) for i in identity)
    if valid and value["kind"] == "directory":
        valid = not file_only
    elif valid:
        valid = all(_is_exact_int(value.get(key)) for key in ("size", "mtime_ns", "links"))
        if valid and file_only:
            digest = value.get("sha256")
            valid = isinstance(digest, str) and len(digest) == 64 and all(c in "0123456789abcdef" for c in digest)
    return valid


def _is_valid_sealed_success(data, outputs) -> bool:
    if not outputs or data.get("verified") is not True:
        return False
    if data.get("archive_status") not in ARCHIVE_STATUSES:
        return False
    fps = data["output_fingerprints"]
    return set(fps) == set(outputs) and all(value is not None for value in fps.values())


def _validate_entries(entries, phase, protected_paths, outputs, manifest):
    seen = set()
    blocked_targets = protected_paths + outputs + [manifest]
    for entry in entries:
        path = entry["path"]
        _parts(path)
        if path in seen or entry.get("kind") not in ("file", "directory") or entry.get("absent_at_plan") is not True:
            raise ValueError("Invalid/duplicate owned entry")
        if any(_overlap(path, other) for other in blocked_targets):
            raise ValueError("Cleanup entry overlaps a protected path: " + path)
        if phase == "sealed" and not _valid_snapshot(entry.get("fingerprint"), file_only=entry["kind"] == "file"):
            raise ValueError("Invalid entry fingerprint")
        seen.add(path)


def _validate(data, manifest, task):
    if not isinstance(data, dict) or data.get("schema") != SCHEMA:
        raise ValueError("Invalid manifest or different task directory")
    if data.get("task_identity") != task.identity or data.get("manifest") != manifest:
        raise ValueError("Invalid manifest or different task directory")
    if data.get("phase") not in ("planned", "sealed"):
        raise ValueError("Invalid manifest or different task directory")
    entries = data.get("entries")
    protected = data.get("protected")
    outputs = data.get("deliverables")
    if not isinstance(entries, list) or len(entries) > MAX_ENTRIES:
        raise ValueError("Invalid cleanup entries")
    if not isinstance(protected, list) or not isinstance(outputs, list):
        raise ValueError("Invalid protected paths or deliverables")
    if len(protected) + len(outputs) > MAX_ENTRIES:
        raise ValueError("Too many protected paths")
    protected_paths = [item["path"] for item in protected]
    if any(not _valid_snapshot(item.get("initial")) for item in protected):
        raise ValueError("Invalid protected identity")
    for path in protected_paths + outputs + [manifest]:
        _parts(path)
    _validate_entries(entries, data["phase"], protected_paths, outputs, manifest)
    if data["phase"] == "sealed":
        if data.get("outcome") not in OUTCOMES or not isinstance(data.get("output_fingerprints"), dict):
            raise ValueError("Invalid sealed state")
        if data["outcome"] == "success" and not _is_valid_sealed_success(data, outputs):
            raise ValueError("Successful cleanup requires verified deliverables and an archive result")
        fps = data["output_fingerprints"]
        if set(fps) != set(outputs) or any(not _valid_snapshot(val, file_only=True) for val in fps.values()):
            raise ValueError("Invalid output fingerprints")
    return data


def plan_cleanup(manifest, *, files=(), directories=(), protected=(), deliverables=()):
    """Register absent targets BEFORE the caller creates its intermediate files."""
    files, directories = tuple(files), tuple(directories)
    protected = tuple(_normalize_protected_path(path) for path in protected)
    if len(_parts(manifest)) != 1 or directories or any(len(_parts(path)) != 1 for path in files):
        raise ValueError("New temporary files and cleanup manifest must be directly in task ./; temporary directories are forbidden")
    with TaskFiles() as task:
        entries = [
            {"path": path, "kind": kind, "absent_at_plan": True}
            for kind, paths in (("file", files), ("directory", directories))
            for path in paths
        ]
        data = {
            "schema": SCHEMA,
            "manifest": manifest,
            "task_identity": task.identity,
            "phase": "planned",
            "entries": entries,
            "protected": [{"path": path} for path in protected],
            "deliverables": list(deliverables),
        }
        _validate(data, manifest, task)
        for entry in entries:
            if task.optional(entry["path"]) is not None:
                raise ValueError("Cannot claim a pre-existing path: " + entry["path"])
        for item in data["protected"]:
            item["initial"] = task.optional(item["path"])
        task.save(manifest, data, new=True)
        return {"status": "planned", "manifest": manifest, "entries": len(entries)}


def seal_cleanup(manifest, *, outcome, verified=False, archive_status=None, retain=None):
    """Fingerprint after validation/archive; explicit retain reasons survive cleanup."""
    retain = {} if retain is None else retain
    with TaskFiles() as task:
        data = _validate(task.load(manifest), manifest, task)
        if outcome not in OUTCOMES:
            raise ValueError("Unknown outcome")
        if outcome == "success" and (not verified or archive_status not in ARCHIVE_STATUSES):
            raise ValueError("Verify final files and obtain archive result before sealing success")
        if not isinstance(retain, dict) or not set(retain).issubset({e["path"] for e in data["entries"]}):
            raise ValueError("Retain paths must belong to this plan")
        if any(not isinstance(reason, str) or not reason.strip() for reason in retain.values()):
            raise ValueError("A retained file requires a reason")
        if data["phase"] == "sealed" and data["outcome"] != "retry":
            raise ValueError("Final plans cannot be resealed; use their recorded state")
        fingerprints = {}
        for path in data["deliverables"]:
            snapshot = task.optional(path, contents=True)
            if outcome == "success" and (snapshot is None or snapshot["size"] == 0):
                raise ValueError("Final deliverable missing or empty: " + path)
            fingerprints[path] = snapshot
        for entry in data["entries"]:
            entry["retain_reason"] = retain.get(entry["path"])
            try:
                snapshot = task.optional(entry["path"], contents=entry["kind"] == "file")
                if snapshot is not None and snapshot["kind"] != entry["kind"]:
                    raise ValueError("Entry type changed")
                entry["fingerprint"] = snapshot
                entry.pop("capture_error", None)
            except (OSError, ValueError) as exc:
                entry["fingerprint"] = None
                entry["capture_error"] = str(exc)
        data.update(
            phase="sealed",
            outcome=outcome,
            verified=verified,
            archive_status=archive_status,
            output_fingerprints=fingerprints,
        )
        _validate(data, manifest, task)
        task.save(manifest, data)
        return {"status": "sealed", "manifest": manifest, "outcome": outcome}


def _check_outputs(task, data):
    for path, expected in data["output_fingerprints"].items():
        if task.optional(path, contents=True) != expected:
            raise ValueError("Final deliverable missing or changed: " + path)


def _collect_protected_ids(task, data):
    _check_outputs(task, data)
    protected_ids = []
    for item in data["protected"]:
        for snapshot in (item.get("initial"), task.optional(item["path"])):
            if snapshot is not None:
                protected_ids.append(snapshot["identity"])
    protected_ids.extend(
        value["identity"] for value in data["output_fingerprints"].values() if value is not None
    )
    return protected_ids


def _clean_single_entry(task, entry, protected_ids, report):
    path = entry["path"]
    retained = entry.get("retain_reason") or entry.get("capture_error")
    if retained:
        report["retained"].append({"path": path, "reason": retained})
        return
    try:
        expected = entry.get("fingerprint")
        current = task.optional(path, contents=entry["kind"] == "file")
        if current is None:
            report["deleted"].append({"path": path, "reason": "already_absent"})
            return
        if current != expected or current["identity"] in protected_ids or current.get("links", 1) != 1:
            report["retained"].append({"path": path, "reason": "changed_unowned_or_protected_alias"})
            return
        with task.parent(path) as (parent, name):
            info = os.stat(name, dir_fd=parent, follow_symlinks=False)
            expected_type = stat.S_ISREG if entry["kind"] == "file" else stat.S_ISDIR
            if _identity(info) != current["identity"] or not expected_type(info.st_mode):
                raise ValueError("Entry replaced before deletion")
            if entry["kind"] == "file":
                if (info.st_size, info.st_mtime_ns, info.st_nlink) != (
                        current["size"], current["mtime_ns"], current["links"]):
                    raise ValueError("File changed before deletion")
                os.unlink(name, dir_fd=parent)
            else:
                os.rmdir(name, dir_fd=parent)
        report["deleted"].append({"path": path, "reason": "removed"})
    except OSError as exc:
        category = "retained" if exc.errno in (errno.ENOTEMPTY, errno.EEXIST, errno.ELOOP, errno.ENOTDIR) else "failed"
        report[category].append({"path": path, "reason": str(exc)})
    except ValueError as exc:
        report["retained"].append({"path": path, "reason": str(exc)})


def cleanup_task(manifest):
    """Delete only unchanged owned entries; retain the plan as a resumable receipt."""
    with TaskFiles() as task:
        data = _validate(task.load(manifest), manifest, task)
        if data["phase"] != "sealed":
            raise ValueError("Seal the plan after the task outcome is known; no deletion attempted")
        report = {
            "status": "retained",
            "deleted": [],
            "retained": [],
            "failed": [],
            "cleanup_scope": "registered_entries_only",
            "manifest_retained": manifest,
            "deliverables_unchanged": False,
            "cleanup_complete": False,
            "outcome": data["outcome"],
            "archive_status": data["archive_status"],
        }
        if data["outcome"] == "retry":
            report["retained"] = [{"path": e["path"], "reason": "retry_pending"} for e in data["entries"]]
            return report
        try:
            protected_ids = _collect_protected_ids(task, data)
        except (OSError, ValueError) as exc:
            report["status"] = "blocked"
            report["failed"].append({"path": manifest, "reason": str(exc)})
            return report
        entries = sorted(data["entries"], key=lambda e: (e["kind"] == "directory", -len(_parts(e["path"]))))
        for entry in entries:
            _clean_single_entry(task, entry, protected_ids, report)
        try:
            _check_outputs(task, data)
            report["deliverables_unchanged"] = True
        except (OSError, ValueError) as exc:
            report["failed"].append({"path": manifest, "reason": str(exc)})
        report["cleanup_complete"] = not report["retained"] and not report["failed"]
        report["status"] = "failed" if report["failed"] else "retained" if report["retained"] else "cleaned"
        data["last_cleanup"] = report
        try:
            task.save(manifest, data)
        except (OSError, ValueError) as exc:
            report["failed"].append({"path": manifest, "reason": "receipt_write_failed: " + str(exc)})
            report["status"] = "failed"
            report["cleanup_complete"] = False
        return report


def retire_cleanup_manifest(manifest, report, expected=None):
    """Remove the final recovery receipt only after all owned entries are gone."""
    if not report.get("cleanup_complete"):
        return report
    try:
        with TaskFiles() as task:
            fingerprint = task.inspect(manifest, contents=True)
            if fingerprint["links"] != 1 or (expected is not None and fingerprint != expected):
                raise ValueError("Manifest ownership changed before retirement")
            data = _validate(task.load(manifest), manifest, task)
            if data["phase"] != "sealed" or data["outcome"] == "retry":
                raise ValueError("Task is not terminal")
            recorded = data.get("last_cleanup", {})
            if not recorded.get("cleanup_complete"):
                raise ValueError("Completed cleanup receipt is missing")
            _check_outputs(task, data)
            if any(task.optional(entry["path"]) is not None for entry in data["entries"]):
                raise ValueError("Registered intermediate still exists")
            with task.parent(manifest) as (parent, name):
                if task.inspect(manifest, contents=True) != fingerprint:
                    raise ValueError("Manifest changed before retirement")
                os.unlink(name, dir_fd=parent)
        report.update(manifest_retained=None, manifest_removed=True)
        report["deleted"].append({"path": manifest, "reason": "removed"})
    except (OSError, ValueError, RuntimeError, KeyError, TypeError) as exc:
        report.update(
            status="failed",
            cleanup_complete=False,
            manifest_retained=manifest,
            manifest_removed=False,
        )
        report["failed"].append({"path": manifest, "reason": "manifest_retirement_failed: " + str(exc)})
    return report


def finalize_cleanup(manifest):
    """Terminal public cleanup: delete intermediates and then their owned manifest."""
    return retire_cleanup_manifest(manifest, cleanup_task(manifest))


def finalize_failed_cleanup(manifest):
    """Close a stopped producer's registered helpers; never delete its output paths."""
    with TaskFiles() as task:
        data = _validate(task.load(manifest), manifest, task)
    if data["phase"] != "sealed" or data["outcome"] == "retry":
        seal_cleanup(manifest, outcome="failed")
    return finalize_cleanup(manifest)
