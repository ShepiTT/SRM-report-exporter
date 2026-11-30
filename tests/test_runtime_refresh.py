import os
import sys
import unittest
from datetime import datetime, timedelta
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from test_scan import FakeSession, ISOLATED, ORIGIN, PROFILE, TEMPLATE, TODAY, record

os.environ["LOCALAPPDATA"] = str(ISOLATED)
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "app"))

import app_runtime as runtime
import export_engine as engine
from app_auth import AuthError, SessionExpired
from ledger import Ledger
from site_profile import save_site_profile
from summary_report import REPORT_NAME


class RefreshRunTests(unittest.TestCase):
    def setUp(self):
        ISOLATED.mkdir(parents=True, exist_ok=True)
        self.directory = TemporaryDirectory(dir=ISOLATED)
        self.addCleanup(self.directory.cleanup)
        base = Path(self.directory.name)
        self.data, self.output = base / "app", base / "exports"
        self.settings = runtime.Settings(output_dir=str(self.output), complaints=False, schedule_enabled=True)
        self.lines = []
        self.now = datetime(2026, 11, 30, 8, 30)
        for target, attribute, value in (
            (runtime, "APP_DATA", self.data),
            (engine, "PAGE_PAUSE", 0),
            (engine, "get_template", lambda *_: TEMPLATE),
        ):
            context = patch.object(target, attribute, value)
            context.start()
            self.addCleanup(context.stop)
        save_site_profile(self.data, PROFILE)
        runtime.save_settings(self.settings)
        self.ledger = Ledger(self.data, ORIGIN)

    def history_scan(self, days, *, kind="full", ok=True, seconds=0):
        finished = self.now - timedelta(days=days, seconds=seconds)
        return self.ledger.finish_scan(
            started=finished - timedelta(minutes=2), finished=finished, kind=kind,
            cutoff=finished.date() if kind == "recent" else None,
            pages=1, seen=1, total=1, changed=1, ok=ok,
        )

    def test_first_refresh_and_failed_full_choose_full(self):
        self.assertEqual(runtime.refresh_kind(), "full")
        self.history_scan(0, kind="recent")
        self.history_scan(1, ok=False)
        self.assertEqual(runtime._refresh_kind(self.ledger, self.now), "full")

    def test_full_scan_age_boundary(self):
        self.history_scan(7)
        self.assertEqual(runtime._refresh_kind(self.ledger, self.now), "recent")
        self.assertEqual(runtime._refresh_kind(self.ledger, self.now + timedelta(seconds=1)), "full")
        self.history_scan(0, kind="recent")
        self.assertEqual(runtime._refresh_kind(self.ledger, self.now + timedelta(seconds=1)), "full")

    def test_refresh_renews_session_and_builds_summary_without_excel(self):
        record_set = [record(1, 1), record(3, 3)]
        expired = FakeSession([])
        fresh = FakeSession([(1, record_set, 2)])
        with (
            patch.object(expired, "get", side_effect=SessionExpired("合成会话到期")),
            patch.object(runtime, "get_session", side_effect=[expired, fresh]) as login,
        ):
            outcome = runtime.run_refresh(self.lines.append, approved_origin=ORIGIN, approved_kind="full")
        self.assertEqual([call.kwargs["refresh"] for call in login.call_args_list], [False, True])
        self.assertTrue(expired.closed and fresh.closed)
        self.assertEqual(outcome.scan.kind, "full")
        self.assertEqual(outcome.summary.documents, 2)
        self.assertEqual(outcome.summary.path, self.output / REPORT_NAME)
        self.assertFalse(list(self.output.glob("*.xlsx")))
        self.assertIn("SRM 全量核对", outcome.summary.path.read_text(encoding="utf-8"))
        self.assertEqual(runtime.run_summary(self.settings, self.lines.append).documents, 2)
        self.assertTrue(runtime.has_ledger_data())

    def test_approval_origin_and_mode_changes_stop_before_session_lookup(self):
        with patch.object(runtime, "get_session") as login:
            with self.assertRaisesRegex(AuthError, "站点已变更"):
                runtime.run_export(
                    self.settings, TODAY, TODAY, self.lines.append, approved_origin="https://other.invalid",
                )
            with self.assertRaisesRegex(AuthError, "站点已变更"):
                runtime.run_refresh(self.lines.append, approved_origin="https://other.invalid")
            with self.assertRaisesRegex(engine.ExportError, "刷新方式已变更"):
                runtime.run_refresh(self.lines.append, approved_origin=ORIGIN, approved_kind="recent")
            login.assert_not_called()

    def test_desktop_export_updates_entire_ledger_and_selected_file_stays_separate(self):
        first, second = record(1, 1), record(3, 3)
        session = FakeSession([(1, [first], 2), (2, [second], 2)])
        saved = []
        exported_day = TODAY - timedelta(days=1)
        with patch.object(runtime, "get_session", return_value=session):
            outcome = runtime.run_export(self.settings, exported_day, exported_day, self.lines.append,
                                         saved=saved.append)
        self.assertEqual(saved[0].deduct_count, 1)
        self.assertEqual(len(outcome.files), 1)
        self.assertEqual(outcome.summary.documents, 2)
        self.assertEqual(outcome.summary.path, self.output / REPORT_NAME)
        self.assertEqual(session.calls, [1, 2])
        self.assertTrue(session.closed)
        self.assertEqual(set(self.ledger.snapshot().records),
                         {first["deductNumber"], second["deductNumber"]})
        self.assertTrue(any(line.startswith("正在读取 扣款明细") for line in self.lines))

        revision = self.ledger.revision
        with patch.object(runtime, "_local_ledger", side_effect=AssertionError("所选文件不能读底账")):
            picked = runtime.run_summary(self.settings, self.lines.append, files=outcome.files)
        self.assertEqual(picked.documents, 1)
        self.assertEqual(picked.path, self.output / runtime.PICKED_REPORT_NAME)
        self.assertEqual(self.ledger.revision, revision)

        no_new_files = []
        self.assertEqual(runtime.run_summary(self.settings, no_new_files.append).documents, 2)
        self.assertFalse(any(line.startswith("正在读取 ") for line in no_new_files))
        for path in outcome.files:
            path.unlink()
        self.assertEqual(runtime.run_summary(self.settings, self.lines.append).documents, 2)

    def test_scheduled_export_uses_same_ledger_summary(self):
        one, two = record(1, 1), record(3, 3)
        day = TODAY - timedelta(days=1)
        with (
            patch.object(runtime, "get_session", return_value=FakeSession([(1, [one, two], 2)])) as login,
            patch.object(runtime, "completed_period", return_value=(day, day)),
        ):
            self.assertEqual(runtime.run_scheduled(), 0)
        self.assertTrue(login.call_args.kwargs["scheduled"])
        self.assertTrue((self.output / REPORT_NAME).is_file())
        self.assertEqual(len(self.ledger.snapshot().records), 2)


if __name__ == "__main__":
    unittest.main()
