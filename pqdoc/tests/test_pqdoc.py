#!/usr/bin/env python3
"""Test suite for pqdoc — stdlib unittest only.

Run:  python3 -m unittest discover -s /home/oc/scripts/pqdoc/tests -v
"""

import json
import os
import sys
import threading
import unittest
import urllib.error
import urllib.request

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))

import pqdoc  # noqa: E402

FIXTURES = os.path.join(HERE, "fixtures")


def fixture_path(name):
    return os.path.join(FIXTURES, name)


class TestJsonExportPath(unittest.TestCase):
    """The pre-existing JSON export path must behave exactly as before."""

    @classmethod
    def setUpClass(cls):
        cls.report = pqdoc.build_report(fixture_path("export_sample.json"))

    def test_queries_parsed(self):
        self.assertEqual(
            sorted(self.report["steps_report"]),
            ["Cleaned", "FilePath", "Server"])
        self.assertEqual(self.report["query_count"], 3)

    def test_parameter_detected(self):
        names = [p["name"] for p in self.report["params"]]
        self.assertEqual(names, ["FilePath"])
        p = self.report["params"][0]
        self.assertEqual(p["type"], "text")
        self.assertEqual(p["required"], "yes")

    def test_outputs_and_columns(self):
        self.assertEqual(len(self.report["outputs"]), 1)
        o = self.report["outputs"][0]
        self.assertEqual(o["name"], "Cleaned")
        self.assertEqual([c[0] for c in o["columns"]], ["Key", "Value", "Date"])
        self.assertEqual(o["refresh_location"], "Cloud")

    def test_load_enabled_flags(self):
        self.assertTrue(self.report["steps_report"]["Server"]["load_enabled"])
        self.assertFalse(self.report["steps_report"]["FilePath"]["load_enabled"])
        self.assertTrue(self.report["steps_report"]["Cleaned"]["load_enabled"])

    def test_sources(self):
        kinds = {s["kind"] for s in self.report["sources"].values()}
        self.assertIn("Web.Contents", kinds)
        self.assertIn("parameter", kinds)

    def test_lint_flags_fire(self):
        # Cleaned has the deliberate O(rows^2) / RowCount / row-parse patterns
        self.assertGreaterEqual(self.report["lint"].get("PQ-O2N2", 0), 1)
        self.assertGreaterEqual(self.report["lint"].get("PQ-RC", 0), 1)
        self.assertGreaterEqual(self.report["lint"].get("PQ-ROWPARSE", 0), 1)

    def test_lineage_traces_to_web_contents(self):
        lin = self.report["out_lineage"]["Cleaned"]
        leaves = [leaf for leaf, _ in lin["leaves"]]
        self.assertIn("Web.Contents", leaves)

    def test_markdown_and_summary_render(self):
        md = pqdoc.render_markdown(self.report)
        self.assertIn("# TestFlow", md)
        self.assertIn("## 5. Lineage", md)
        summary = pqdoc.render_summary(self.report)
        self.assertIn("== TestFlow", summary)


class TestPasteMode(unittest.TestCase):
    """Pasted M text: full documents and bare single queries."""

    def test_full_document_same_queries_as_json(self):
        with open(fixture_path("advanced_editor_full.m"), encoding="utf-8") as f:
            text = f.read()
        rep = pqdoc.build_report_from_text(text, file_label="advanced_editor_full.m")
        self.assertEqual(
            sorted(rep["steps_report"]),
            ["Cleaned", "FilePath", "Server"])
        self.assertEqual(rep["query_count"], 3)
        self.assertEqual([p["name"] for p in rep["params"]], ["FilePath"])
        # export-metadata sections render their empty states
        self.assertEqual(rep["outputs"], [])
        self.assertEqual(rep["conn_overrides"], [])

    def test_crlf_handling(self):
        with open(fixture_path("advanced_editor_full.m"), "rb") as f:
            raw = f.read()
        self.assertIn(b"\r\n", raw)  # fixture is CRLF on purpose
        text = raw.decode("utf-8")
        rep = pqdoc.build_report_from_text(text, file_label="crlf.m")
        self.assertEqual(
            sorted(rep["steps_report"]),
            ["Cleaned", "FilePath", "Server"])
        # steps must parse identically to the LF-normalised fixture document
        with open(fixture_path("export_sample.json"), encoding="utf-8") as f:
            json_rep = pqdoc.build_report(f.name)
        for qname in ("Server", "FilePath", "Cleaned"):
            self.assertEqual(
                [s["name"] for s in rep["steps_report"][qname]["steps"]],
                [s["name"] for s in json_rep["steps_report"][qname]["steps"]])

    def test_bare_single_query_named_via_name(self):
        with open(fixture_path("pasted_single_query.m"), encoding="utf-8") as f:
            text = f.read()
        rep = pqdoc.build_report_from_text(text, name="MyQuery")
        self.assertEqual(list(rep["steps_report"]), ["MyQuery"])
        self.assertEqual(rep["query_count"], 1)
        self.assertIn("# MyQuery", pqdoc.render_markdown(rep))

    def test_bare_single_query_named_via_file_stem(self):
        with open(fixture_path("pasted_single_query.m"), encoding="utf-8") as f:
            text = f.read()
        rep = pqdoc.build_report_from_text(text, file_label="my_flow.m")
        self.assertEqual(list(rep["steps_report"]), ["my_flow"])

    def test_bare_single_query_cli_name_flag(self):
        import subprocess
        import tempfile
        with tempfile.TemporaryDirectory() as outdir:
            proc = subprocess.run(
                [sys.executable, os.path.join(os.path.dirname(HERE), "pqdoc.py"),
                 fixture_path("pasted_single_query.m"), "--name", "CliNamed",
                 "-o", outdir],
                capture_output=True, text=True)
            self.assertEqual(proc.returncode, 0, proc.stderr)
            written = os.path.join(outdir, "clinamed.pqdoc.md")
            self.assertTrue(os.path.isfile(written))
            with open(written, encoding="utf-8") as f:
                self.assertIn("# CliNamed", f.read())

    def test_missing_file_stderr_message(self):
        import subprocess
        proc = subprocess.run(
            [sys.executable, os.path.join(os.path.dirname(HERE), "pqdoc.py"),
             fixture_path("does_not_exist.json")],
            capture_output=True, text=True)
        self.assertIn("!! missing:", proc.stderr)
        self.assertIn("does_not_exist.json", proc.stderr)

    def test_redact_masks_password_assignment(self):
        # apply_redaction scrubs source connection strings — put the credential there
        text = ('shared Secret = let\n'
                '    Source = Odbc("DRIVER=***;Password=***"),\n'
                '    Typed = Table.TransformColumns(Source, {})\n'
                'in\n    Typed\n')
        rep = pqdoc.build_report_from_text(text, name="Secret")
        pqdoc.apply_redaction(rep)
        md = pqdoc.render_markdown(rep)
        self.assertNotIn("hunter2", md)
        self.assertIn("«redacted»", md)


class TestServe(unittest.TestCase):
    """POST /render round-trip against a live server on an ephemeral port."""

    @classmethod
    def setUpClass(cls):
        cls.server = pqdoc.make_server("127.0.0.1", 0)
        cls.port = cls.server.server_address[1]
        cls.thread = threading.Thread(target=cls.server.serve_forever,
                                      daemon=True)
        cls.thread.start()

    @classmethod
    def tearDownClass(cls):
        cls.server.shutdown()
        cls.server.server_close()
        cls.thread.join(timeout=5)

    def _post(self, payload):
        req = urllib.request.Request(
            f"http://127.0.0.1:{self.port}/render",
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"})
        with urllib.request.urlopen(req, timeout=10) as resp:
            return resp.status, json.loads(resp.read().decode("utf-8"))

    def test_render_bare_query(self):
        with open(fixture_path("pasted_single_query.m"), encoding="utf-8") as f:
            text = f.read()
        status, body = self._post({"text": text, "name": "WebQuery",
                                   "redact": False})
        self.assertEqual(status, 200)
        self.assertIn("markdown", body)
        self.assertIn("# WebQuery", body["markdown"])
        self.assertIn("WebQuery", body["summary"])

    def test_render_json_export_text(self):
        with open(fixture_path("export_sample.json"), encoding="utf-8") as f:
            text = f.read()
        status, body = self._post({"text": text})
        self.assertEqual(status, 200)
        self.assertIn("# TestFlow", body["markdown"])
        self.assertIn("PQ-O2N2", body["summary"])

    def test_render_redact(self):
        text = ('shared P = let\n'
                '    Source = Odbc("DRIVER=***;Password=***"),\n'
                '    Typed = Table.TransformColumns(Source, {})\n'
                'in\n    Typed\n')
        status, body = self._post({"text": text, "name": "P", "redact": True})
        self.assertEqual(status, 200)
        self.assertNotIn("hunter2", body["markdown"])
        self.assertIn("«redacted»", body["markdown"])

    def test_get_serves_page(self):
        with urllib.request.urlopen(
                f"http://127.0.0.1:{self.port}/", timeout=10) as resp:
            html = resp.read().decode("utf-8")
        self.assertEqual(resp.status, 200)
        self.assertIn("<textarea", html)
        self.assertIn("/render", html)

    def test_404_on_unknown_path(self):
        try:
            urllib.request.urlopen(
                f"http://127.0.0.1:{self.port}/nope", timeout=10)
            self.fail("expected HTTP 404")
        except urllib.error.HTTPError as e:
            self.assertEqual(e.code, 404)
            e.read()
            e.close()


if __name__ == "__main__":
    unittest.main()