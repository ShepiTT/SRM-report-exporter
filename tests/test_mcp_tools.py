"""MCP 查询的隔离底账、隐私及导入行为。"""

import json
import os
import sys
import unittest
from datetime import date, timedelta
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Event
from unittest.mock import patch

from openpyxl import Workbook


SANDBOX = Path(r"D:\lxx\mcp-test\localappdata")
os.environ["LOCALAPPDATA"] = str(SANDBOX)
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "app"))

import app_runtime as runtime
import mcp_tools
import summary_report as report
from site_profile import SiteProfile, save_site_profile


STORE = "江苏合成隐私门店"
OTHER_STORE = "广东合成样本门店"
QC_ID = "Z-MCP-PRIVATE-20260001"
COMPLAINT_ID = "MCP-PRIVATE-20260002"
NOTE = "示例顾客不应出现在 MCP 返回正文"


class FakeJobs:
    def __init__(self, folder):
        self.folder = folder
        self.started = []

    def start(self, kind, *, settings=None, start=None, end=None):
        self.started.append((kind, settings, start, end))
        return {"job_id": "sample_job", "status": "waiting_confirmation"}

    def get(self, job_id=None):
        return {"job_id": "sample_job", "status": "ok", "progress": ["已完成导出。", f"路径：{self.folder}"],
                "result": {"files": [self.folder / "扣款明细_合成.xlsx"], "seen": 2, "changed": 1, "warnings": []}}


class McpToolsTest(unittest.TestCase):
    def setUp(self):
        sandbox = SANDBOX.resolve()
        sandbox.mkdir(parents=True, exist_ok=True)
        work = TemporaryDirectory(prefix="tools-", dir=sandbox)
        self.root = Path(work.name).resolve()
        self.root.relative_to(sandbox)
        self.addCleanup(work.cleanup)
        self.data = self.root / "app"
        self.folder = self.root / "私有保存目录"
        self.folder.mkdir()
        setting_data = patch.object(runtime, "APP_DATA", self.data)
        setting_data.start()
        self.addCleanup(setting_data.stop)
        save_site_profile(self.data, SiteProfile("https://srm.invalid"))
        runtime.save_settings(runtime.Settings(output_dir=str(self.folder)))
        self.jobs = FakeJobs(self.folder)
        self.tools = mcp_tools.ToolSet("summary", self.jobs)
        self.addCleanup(self.tools.close)
        self.today = date.today()
        self.yesterday = self.today - timedelta(days=1)
        self._write_workbook()

    def _write_workbook(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = report.SUMMARY_SHEET
        sheet.append([label for label, key in report.BASE_FIELDS])
        sheet.append([QC_ID, "非消费者索赔", "合成采购组织", STORE, "合成商品", "120.00", "120.00",
                      str(self.yesterday), "待供应商确认", str(self.yesterday), str(self.yesterday)])
        sheet.append([COMPLAINT_ID, "消费者索赔合成模板", "合成采购组织", OTHER_STORE, "合成商品", "145", "145",
                      str(self.today), "待供应商确认", str(self.yesterday), str(self.yesterday)])
        details = workbook.create_sheet("合成模板")
        details.append([label for label, key in report.DETAIL_FIELDS])
        details.append([QC_ID, "待供应商确认", str(self.yesterday), "质检单", "", "", NOTE, "", "", ""])
        details.append([COMPLAINT_ID, "待供应商确认", str(self.yesterday), "", "", "", NOTE, "合成私有品牌", "", ""])
        info = workbook.create_sheet(report.INFO_SHEET)
        info.append(["项目", "值"])
        info.append(["日期区间", f"{self.yesterday} ~ {self.today}"])
        info.append(["抓取时间", f"{self.today} 09:12"])
        workbook.save(self.folder / "扣款明细_合成.xlsx")
        workbook.close()

    def test_summary_never_serializes_store_document_note_or_path(self):
        calls = [
            ("get_overview", {}), ("get_summary", {}), ("get_pending", {}), ("get_watch_list", {}),
            ("build_report", {}), ("refresh_data", {}),
            ("export_reports", {"start": str(self.today), "end": str(self.today)}), ("get_job", {}),
        ]
        results = {}
        for name, args in calls:
            with self.subTest(tool=name):
                answer = self.tools.call(name, args)
                results[name] = answer
                text = json.dumps(answer, ensure_ascii=False)
                for private in (STORE, OTHER_STORE, QC_ID, COMPLAINT_ID, NOTE, "私有保存目录", "合成私有品牌"):
                    self.assertNotIn(private, text)
                self.assertEqual(answer["detail"], "summary")
                self.assertIn("as_of", answer)
                self.assertIn("stale_days", answer)
        self.assertEqual(results["get_overview"]["records"], 2)
        self.assertEqual(results["get_pending"]["count"], 2)
        self.assertEqual(results["get_pending"]["overdue"], 1)
        self.assertEqual(results["get_summary"]["as_of"], f"{self.today} 09:12")
        self.assertEqual(results["get_job"]["result"]["files"], ["扣款明细_合成.xlsx"])
        self.assertEqual(results["build_report"]["pending"], 2)
        self.assertEqual(self.jobs.started[1][2:], (self.today, self.today))
        with self.assertRaisesRegex(mcp_tools.ToolError, "full"):
            self.tools.call("find_store", {"name": "合成"})

    def test_full_store_search_and_pending_still_exclude_note(self):
        tools = mcp_tools.ToolSet("full", self.jobs)
        self.addCleanup(tools.close)
        store = tools.call("find_store", {"name": "江苏合成", "start": str(self.yesterday), "limit": 1})
        self.assertEqual(store["stores"][0]["store"], STORE)
        self.assertEqual(store["documents"][0]["id"], QC_ID)
        self.assertNotIn(NOTE, json.dumps(store, ensure_ascii=False))
        pending = tools.call("get_pending", {"only_key": True, "due_within_days": 0, "limit": 1})
        self.assertEqual(pending["count"], 2)
        self.assertTrue(pending["truncated"])
        self.assertEqual(pending["rows"][0]["id"], QC_ID)
        self.assertNotIn(NOTE, json.dumps(pending, ensure_ascii=False))
        empty = tools.call("get_summary", {"end": str(self.today - timedelta(days=30))})
        self.assertEqual(empty["totals"], {"n": 0, "amt": 0.0, "void_n": 0, "void_amt": 0.0})

    def test_background_import_timeout_shares_one_worker_and_hides_filename(self):
        started = Event()
        released = Event()
        finished = Event()
        calls = []

        def sync(_ledger, _folder, *, progress, cache_dir):
            calls.append(1)
            progress(f"正在读取 {QC_ID}（1/3）")
            started.set()
            try:
                released.wait(2)
            finally:
                finished.set()

        with patch.object(mcp_tools.Ledger, "sync_folder", sync), patch.object(mcp_tools, "_IMPORT_WAIT", 0.02):
            try:
                first = self.tools.call("get_overview", {})
                self.assertTrue(started.wait(0.5))
                second = self.tools.call("get_summary", {})
                self.assertEqual(len(calls), 1)
                self.assertEqual(first["status"], "importing")
                self.assertEqual(second["message"], "正在导入第 1/3 份扣款明细，请稍后再试")
                self.assertNotIn(QC_ID, json.dumps(first, ensure_ascii=False))
                self.tools.close()
            finally:
                released.set()
                self.assertTrue(finished.wait(0.5))

    def test_invalid_arguments_do_not_start_jobs(self):
        start = self.today - timedelta(days=31)
        bad_calls = [
            ("get_summary", {"start": "2026-1-01"}),
            ("get_pending", {"limit": True}),
            ("get_pending", {"category": []}),
            ("get_job", {"job_id": STORE}),
            ("export_reports", {"start": str(start), "end": str(self.today)}),
            ("export_reports", {"start": str(self.today), "end": str(self.today), "deduct": False, "complaints": False}),
            ("export_reports", {"start": str(self.today), "end": str(self.today), "output_dir": "C:\\temp"}),
        ]
        for name, args in bad_calls:
            with self.subTest(tool=name), self.assertRaises(mcp_tools.ToolError):
                self.tools.call(name, args)
        self.assertFalse(self.jobs.started)
