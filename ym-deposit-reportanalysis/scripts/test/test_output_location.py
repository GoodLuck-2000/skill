"""Tests for XLSX router config and output location resolution."""

from contextlib import redirect_stderr, redirect_stdout
import io
import json
import os
from pathlib import Path
import sys
import unittest
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from output_location import OutputLocation, resolve_output_location
from router_config import read_router_config_from_environment


class OutputLocationTests(unittest.TestCase):
    def test_config_debug_is_opt_in_and_redacts_values(self):
        value = '{"other":"secret-token", "commonParam":[]}'
        for setting in (None, "", "0", "true", "1"):
            with self.subTest(setting=setting), mock.patch.dict(os.environ, {}, clear=True):
                os.environ["ROUTER_CONFIG_VARIABLES"] = value
                if setting is not None:
                    os.environ["XLSX_DEBUG_ROUTER_CONFIG"] = setting
                stdout, stderr = io.StringIO(), io.StringIO()
                with redirect_stdout(stdout), redirect_stderr(stderr):
                    self.assertEqual(read_router_config_from_environment(), value)
                self.assertEqual(stdout.getvalue(), "")
                if setting == "1":
                    raw_log = stderr.getvalue()
                    self.assertTrue(raw_log.startswith("router-config-debug: "))
                    logged = raw_log[len("router-config-debug: "):]
                    self.assertEqual(json.loads(logged), {"configured": True, "values_redacted": True})
                else:
                    self.assertEqual(stderr.getvalue(), "")
                self.assertNotIn("secret-token", stderr.getvalue())
                self.assertNotIn("commonParam", stderr.getvalue())

    def test_extracts_valid_question_id(self):
        raw = json.dumps([
            {"name": "commonParam", "value": json.dumps([{"name": "questionId", "value": "  q_123-abc  "}])},
            {"name": "otherParam", "value": "x"},
        ])
        loc = resolve_output_location(raw)
        self.assertEqual(loc, OutputLocation(Path("output/q_123-abc"), False, None))

    def test_rejects_bad_configs_and_legacy_ids(self):
        cases = [
            (None, "missing_router_config"),
            ("", "missing_router_config"),
            ("bad-json", "invalid_router_config_json"),
            ("[]", "missing_common_param"),
            (json.dumps({"commonParam": [{"name": "requestId", "value": "old"}]}), "missing_question_id"),
            (json.dumps({"commonParam": [{"name": "questionId", "value": "../escape"}]}), "invalid_question_id"),
            (json.dumps({"commonParam": [{"name": "questionId", "value": "CON"}]}), "invalid_question_id"),
            (json.dumps({"commonParam": [{"name": "questionId", "value": True}]}), "invalid_question_id"),
            (json.dumps([{"name": "commonParam", "value": '[{"name":"questionId","value":"a"},{"name":"questionId","value":"b"}]'}]), "duplicate_question_id"),
        ]
        for raw, expected_reason in cases:
            with self.subTest(expected_reason=expected_reason):
                loc = resolve_output_location(raw)
                self.assertTrue(loc.used_fallback)
                self.assertEqual(loc.fallback_reason, expected_reason)
                self.assertEqual(loc.output_dir, Path("."))


if __name__ == "__main__":
    unittest.main()
