"""Conservative machine actions; never infer retry safety from exception wording."""
import hashlib
import json


def failure(code, message, *, action="inspect_task", **fields):
    """Build a structured failure payload without inferring retry safety."""
    return {
        "status": "failed",
        "error_code": code,
        "next_action": action,
        "message": str(message),
        **fields,
    }


def spec_identity(spec):
    """Compute a deterministic SHA-256 hex digest for a JSON-serializable spec."""
    return hashlib.sha256(
        json.dumps(spec, sort_keys=True, ensure_ascii=False, allow_nan=False, separators=(",", ":")).encode()
    ).hexdigest()
