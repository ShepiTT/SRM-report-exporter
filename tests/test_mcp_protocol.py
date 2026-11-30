"""第 6、8 组：stdio 协议与桌面确认门禁。"""
from __future__ import annotations

import json
import os
import subprocess
import sys
import tempfile
import time
import unittest
from datetime import date, datetime
from pathlib import Path
from threading import Event
from types import SimpleNamespace
from unittest.mock import patch

from mcp_fixture import NUMBERS, ORIGIN, PRIVATE_NOTE, ROOT, STORES, TEST_LOCAL, env_for, prepare

TEST_LOCAL.mkdir(parents=True, exist_ok=True)
os.environ["LOCALAPPDATA"] = str(TEST_LOCAL)
sys.path.insert(0, str(ROOT / "app"))


def request(request_id, method, params=None):
    item = {"jsonrpc": "2.0", "id": request_id, "method": method}
    if params is not None:
        item["params"] = params
    return item


def call(request_id, name, arguments=None):
    return request(request_id, "tools/call", {"name": name, "arguments": {} if arguments is None else arguments})


class ProtocolTest(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix="protocol-", dir=TEST_LOCAL)
        self.addCleanup(self.temp.cleanup)
        self.local = Path(self.temp.name)
        prepare(self.local, self.local / "output")

    def run_stdio(self, command, lines):
        raw = b"\n".join(
            line if isinstance(line, bytes) else json.dumps(line, ensure_ascii=False).encode("utf-8")
            for line in lines
        ) + b"\n"
        result = subprocess.run(
            command, input=raw, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
            cwd=ROOT, env=env_for(self.local), timeout=100,
        )
        self.assertEqual(result.returncode, 0, result.stderr.decode("utf-8", "replace"))
        return [json.loads(line) for line in result.stdout.decode("utf-8").splitlines()]

    def exercise_protocol(self, command):
        versions = ["2025-11-25", "2025-06-18", "2025-03-26", "2024-11-05", "2099-01-01"]
        notification = {"jsonrpc": "2.0", "method": "notifications/initialized"}
        tools = (
            "get_overview", "get_summary", "get_pending", "get_watch_list", "find_store",
            "build_report", "refresh_data", "export_reports", "get_job",
        )
        today = date.today().isoformat()
        lines = [request(i, "initialize", {"protocolVersion": version}) for i, version in enumerate(versions)]
        lines.extend([
            notification, {**notification, "method": "notifications/cancelled"},
            [notification, {**notification, "method": "notify"}], request(5, "ping"),
            request(6, "tools/list"), request(7, "不存在"), b'{"jsonrpc":',
            [request("中文编号", "ping"), notification, request(8, "bad")],
            call(9, "不存在"),
        ])
        params = {
            "find_store": {"name": STORES[0]},
            "export_reports": {"start": today, "end": today},
        }
        lines.extend(call(i + 10, name, params.get(name)) for i, name in enumerate(tools))
        lines.extend([call(19, "get_overview", {"unexpected": True}), call(20, "get_pending", {"limit": True})])
        answers = self.run_stdio(command, lines)
        self.assertEqual(len(answers), len(versions) + 6 + len(tools) + 2)
        for i, version in enumerate(versions):
            result = answers[i]["result"]
            self.assertEqual(result["protocolVersion"], version if i < 4 else "2025-06-18")
            self.assertEqual(result["capabilities"], {"tools": {"listChanged": False}})
            self.assertIn("桌面", result["instructions"])
        self.assertEqual(answers[5]["result"], {})
        definitions = answers[6]["result"]["tools"]
        self.assertEqual({t["name"] for t in definitions}, set(tools))
        self.assertTrue(all(t["title"] and t["inputSchema"] and t["annotations"] for t in definitions))
        self.assertEqual(answers[7]["error"]["code"], -32601)
        self.assertEqual(answers[8]["error"]["code"], -32700)
        self.assertIsNone(answers[8]["id"])
        self.assertEqual([part["id"] for part in answers[9]], ["中文编号", 8])
        self.assertEqual(answers[10]["error"]["code"], -32602)
        tool_replies = answers[11:]
        for i in (0, 1, 2, 3, 5):
            content = tool_replies[i]["result"]
            self.assertFalse(content["isError"], content)
            parsed = json.loads(content["content"][0]["text"])
            self.assertEqual(parsed["detail"], "summary")
            self.assertIn("as_of", parsed)
            self.assertIn("stale_days", parsed)
        for i in (4, 6, 7, 8, 9, 10):
            self.assertTrue(tool_replies[i]["result"]["isError"], tool_replies[i])
        self.assertIn("full", tool_replies[4]["result"]["content"][0]["text"])
        body = json.dumps(tool_replies, ensure_ascii=False)
        for marker in (*STORES, *NUMBERS, PRIVATE_NOTE, str(self.local)):
            self.assertNotIn(marker, body)

    def test_source_protocol(self):
        self.exercise_protocol([sys.executable, str(ROOT / "app" / "mcp_main.py")])

    def test_packaged_protocol(self):
        executable = ROOT / "dist" / "SRMReportMCP.exe"
        if not executable.is_file():
            self.skipTest("请先打包 SRMReportMCP.exe")
        self.exercise_protocol([str(executable)])

    def test_cli_rejects_unknown_switch(self):
        process = subprocess.run(
            [sys.executable, str(ROOT / "app" / "mcp_main.py"), "--no-confirm"],
            input=b"", stdout=subprocess.PIPE, stderr=subprocess.PIPE, env=env_for(self.local), timeout=10,
        )
        self.assertEqual(process.returncode, 2)
        self.assertEqual(process.stdout, b"")
        self.assertIn("参数有误", process.stderr.decode("utf-8"))


class ConfirmationTest(unittest.TestCase):
    def setUp(self):
        import mcp_server as server
        from app_runtime import Settings

        self.server = server
        self.temp = tempfile.TemporaryDirectory(prefix="confirm-", dir=TEST_LOCAL)
        self.addCleanup(self.temp.cleanup)
        data = Path(self.temp.name)
        self.settings = Settings(output_dir=str(data / "output"))
        patchers = {
            "APP_DATA": data, "load_site_profile": lambda _: SimpleNamespace(srm_origin=ORIGIN),
            "has_session": lambda _: True, "has_credentials": lambda _: False,
            "refresh_kind": lambda: "full",
        }
        for name, replacement in patchers.items():
            value = patch.object(server, name, replacement)
            value.start()
            self.addCleanup(value.stop)
        from contextlib import nullcontext
        value = patch.object(server, "run_lock", nullcontext)
        value.start()
        self.addCleanup(value.stop)
        self.jobs = server.Jobs()
        self.addCleanup(self.jobs.close)

    def begin(self, kind="export"):
        return self.jobs.start(kind, settings=self.settings, start=date.today(), end=date.today())["job_id"]

    def finish(self, job_id):
        until = time.monotonic() + 5
        while time.monotonic() < until:
            outcome = self.jobs.get(job_id)
            if outcome["status"] in ("ok", "failed", "refused"):
                return outcome
            time.sleep(0.01)
        self.fail("后台任务没有按时结束")

    def test_denied_and_timeout(self):
        for decision, message in (("no", "已在桌面拒绝"), ("timeout", "没有确认，已取消")):
            with self.subTest(decision=decision), patch.object(self.server, "confirm_on_desktop", return_value=decision):
                with patch.object(self.server, "run_export") as execute:
                    outcome = self.finish(self.begin())
                execute.assert_not_called()
                self.assertEqual(outcome["status"], "refused")
                self.assertEqual(outcome["result"]["message"], message)

    def test_approved_export_only_after_confirmation(self):
        answer = Event()
        with patch.object(self.server, "confirm_on_desktop", side_effect=lambda *args: "yes" if answer.wait(5) else "no"):
            result = SimpleNamespace(files=(Path(self.settings.output_dir) / "扣款明细_虚构.xlsx",),
                                     warnings=(), summary=None, summary_error=None)
            with patch.object(self.server, "run_export", return_value=result) as execute:
                job_id = self.begin()
                self.assertEqual(self.jobs.get(job_id)["status"], "waiting_confirmation")
                execute.assert_not_called()
                answer.set()
                self.assertEqual(self.finish(job_id)["status"], "ok")
                self.assertEqual(execute.call_args.kwargs["approved_origin"], ORIGIN)

    def test_approved_refresh(self):
        result = SimpleNamespace(scan=SimpleNamespace(seen=105, changed=5), warnings=(),
                                 summary=None, summary_error=None)
        with patch.object(self.server, "confirm_on_desktop", return_value="yes"):
            with patch.object(self.server, "run_refresh", return_value=result) as execute:
                finished = self.finish(self.begin("refresh"))
        self.assertEqual(finished["result"]["seen"], 105)
        self.assertEqual(finished["result"]["changed"], 5)
        self.assertEqual(execute.call_args.kwargs["approved_kind"], "full")

    def test_one_active_job_per_profile(self):
        signal = Event()
        with patch.object(self.server, "confirm_on_desktop", side_effect=lambda *args: "no" if signal.wait(3) else "timeout"):
            job_id = self.begin()
            other = self.server.Jobs()
            try:
                with self.assertRaises(self.server.ToolError):
                    self.begin()
                with self.assertRaises(self.server.ToolError):
                    other.start("export", settings=self.settings, start=date.today(), end=date.today())
            finally:
                signal.set()
                other.close()
                self.finish(job_id)

    def test_login_missing_never_prompts(self):
        with patch.object(self.server, "has_session", return_value=False):
            with patch.object(self.server, "confirm_on_desktop") as confirm:
                with self.assertRaisesRegex(self.server.ToolError, "没有可用的 SRM 登录"):
                    self.begin()
        confirm.assert_not_called()

    def test_recent_scan_never_prompts(self):
        ledger = self.server.Ledger(self.server.APP_DATA, ORIGIN)
        ledger.finish_scan(started=datetime.now(), kind="full", pages=1, seen=3,
                           total=3, changed=3, ok=True)
        with patch.object(self.server, "confirm_on_desktop") as confirm:
            with self.assertRaisesRegex(self.server.ToolError, "刚刷新过"):
                self.begin("refresh")
        confirm.assert_not_called()

    def test_eof_refuses_waiting_job_even_if_answer_arrives(self):
        answered = Event()
        with patch.object(self.server, "confirm_on_desktop", side_effect=lambda *args: "yes" if answered.wait(3) else "no"):
            with patch.object(self.server, "run_export") as execute:
                job_id = self.begin()
                worker = self.jobs.active.worker
                self.jobs.close()
                answered.set()
                worker.join(2)
                self.assertEqual(self.jobs.get(job_id)["status"], "refused")
                execute.assert_not_called()
