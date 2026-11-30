import os
import sqlite3
import sys
import unittest
from contextlib import closing
from datetime import date, timedelta
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

ISOLATED = Path(r"D:\lxx\mcp-test\localappdata")
os.environ["LOCALAPPDATA"] = str(ISOLATED)
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "app"))

import export_engine as engine
from ledger import Ledger
from site_profile import SiteProfile, save_site_profile


ORIGIN = "https://srm.invalid"
TODAY = date(2026, 11, 30)
PROFILE = SiteProfile(ORIGIN)
TEMPLATE = {
    "fields": [
        {"label": label, "field": field}
        for label, field in (
            ("扣款单号", "deductNumber"), ("模板名称", "templateName"), ("采购组织", "org"),
            ("门店名称", "store"), ("物料", "item"), ("应扣款金额", "deductAmount"),
            ("实际扣款金额", "taxAmount"), ("要求确认日期", "confirmTime"), ("单据状态", "status"),
            ("创建时间", "createTime"), ("最后修改时间", "updateTime"), ("扣款说明", "note"),
        )
    ]
}


def record(index, age, *, lag=None, template="FAKE-QUALITY"):
    created = TODAY - timedelta(days=age)
    return {
        "id": str(2_100_000_000_000_000_000 - index),
        "deductNumber": f"{('Z', 'ZBS', 'S')[index % 3]}-SYNTH-{index:03}",
        "templateNumber": template, "templateVersion": "1", "busAccount": "SYNTHETIC",
        "templateName": "非消费者索赔", "org": "合成采购组织", "store": f"合成测试门店{index}",
        "item": "合成物料", "deductAmount": "1,234.50", "taxAmount": "120.25",
        "confirmTime": (created + timedelta(days=7)).isoformat(),
        "status": index % 3, "status_dictText": ("待供应商确认", "已确认", "作废")[index % 3],
        "createTime": f"{created:%Y-%m-%d} 09:10:11",
        "updateTime": f"{created:%Y-%m-%d} 10:11:12",
        "deductTime": (created + timedelta(days=lag)).isoformat() if lag is not None else None,
        "note": "合成说明",
    }


class FakeSession:
    origin = ORIGIN

    def __init__(self, pages):
        self.expected = iter(pages)
        self.calls = []
        self.closed = False

    def get(self, path, **params):
        assert (path, params["column"], params["order"]) == (engine.LIST_PATH, "id", "desc")
        page = params["pageNo"]
        self.calls.append(page)
        expected_page, records, total = next(self.expected)
        assert page == expected_page, (page, expected_page)
        return {"success": True, "result": {"records": records, "total": total}}

    def close(self):
        self.closed = True


class ScanTests(unittest.TestCase):
    def setUp(self):
        ISOLATED.mkdir(parents=True, exist_ok=True)
        self.directory = TemporaryDirectory(dir=ISOLATED)
        self.addCleanup(self.directory.cleanup)
        self.data = Path(self.directory.name) / "app"
        self.output = Path(self.directory.name) / "exports"
        save_site_profile(self.data, PROFILE)
        self.ledger = Ledger(self.data, ORIGIN)
        self.lines = []
        mock_template = patch.object(engine, "get_template", return_value=TEMPLATE)
        self.template = mock_template.start()
        self.addCleanup(mock_template.stop)
        page_pause = patch.object(engine, "PAGE_PAUSE", 0)
        page_pause.start()
        self.addCleanup(page_pause.stop)

    def refresh(self, session, kind="recent"):
        return engine.refresh_ledger(session, self.data, kind=kind, today=TODAY, progress=self.lines.append)

    def scans(self):
        with closing(sqlite3.connect(self.ledger.path)) as db:
            return db.execute("SELECT ok, kind, pages, seen FROM scans ORDER BY rowid").fetchall()

    def test_recent_includes_whole_cutoff_page_and_every_record_in_last_fourteen_days(self):
        ages = (1, 4, 2, 7, 11, 8, 14, 17, 15, 20, 24, 22, 25, 22, 26, 24, 28, 30)
        rows = [record(index, age) for index, age in enumerate(ages, 1)]
        batches = [rows[index:index + 4] for index in range(0, len(rows), 4)]
        session = FakeSession((page, records, len(rows)) for page, records in enumerate(batches, 1))
        scan, warnings = self.refresh(session)
        self.assertFalse(warnings)
        self.assertEqual(session.calls, [1, 2, 3, 4])
        self.assertEqual((scan.kind, scan.cutoff, scan.pages, scan.seen, scan.total),
                         ("recent", (TODAY - timedelta(days=24)).isoformat(), 4, 16, 18))
        saved = self.ledger.snapshot().records
        self.assertEqual(set(saved), {row["deductNumber"] for row in rows[:16]})
        self.assertTrue(all(row["deductNumber"] in saved for row, age in zip(rows, ages) if age <= 14))

    def test_recent_retries_duplicate_records(self):
        one, two, three = [record(index, index) for index in range(1, 4)]
        session = FakeSession([(1, [one, two], 3), (2, [two], 3), (1, [one, two], 3), (2, [three], 3)])
        scan, _ = self.refresh(session)
        self.assertEqual(session.calls, [1, 2, 1, 2])
        self.assertEqual(self.scans(), [(0, "recent", 1, 2), (1, "full", 2, 3)])
        self.assertEqual(scan.kind, "full")
        self.assertTrue(any("重新核对一次" in line for line in self.lines))

    def test_recent_retries_changed_total(self):
        one, two, three = [record(index, index) for index in range(1, 4)]
        session = FakeSession([(1, [one], 2), (2, [two], 3), (1, [one], 3), (2, [two, three], 3)])
        scan, _ = self.refresh(session)
        self.assertEqual(session.calls, [1, 2, 1, 2])
        self.assertEqual(self.scans(), [(0, "recent", 1, 1), (1, "full", 2, 3)])
        self.assertEqual(scan.seen, 3)

    def test_full_scan_records_two_statistics(self):
        rows = [record(1, 1), record(2, 13, lag=4), record(3, 28, lag=11)]
        scan, _ = self.refresh(FakeSession([(1, rows[:2], 3), (2, rows[2:], 3)]), "full")
        self.assertEqual(self.scans(), [(1, "full", 2, 3)])
        latest = self.ledger.latest_scan("full")
        self.assertEqual(scan, latest)
        self.assertEqual((latest.has_deduct_time, latest.max_deduction_lag), (2, 11))
        self.assertEqual(latest.changed, 6)
        self.assertTrue(any("含扣款日期 2 条" in line and "最多晚 11 天" in line for line in self.lines))
        self.template.assert_called_once()

    def test_second_inconsistent_scan_is_not_a_successful_full(self):
        one = record(1, 1)
        session = FakeSession([(1, [one], 2), (2, [one], 2), (1, [one], 2), (2, [one], 2)])
        with self.assertRaises(engine.InconsistentPagination):
            self.refresh(session, "full")
        self.assertEqual(self.scans(), [(0, "full", 1, 1), (0, "full", 1, 1)])
        self.assertIsNone(self.ledger.latest_scan("full"))

    def test_export_warns_and_continues_if_ledger_write_fails(self):
        session = FakeSession([(1, [record(1, 1)], 1)])
        with patch.object(Ledger, "import_page", side_effect=sqlite3.OperationalError("合成磁盘错误")):
            result = engine.export_reports(
                session, TODAY - timedelta(days=1), TODAY, self.output, self.data, complaints=False,
            )
        self.assertEqual(result.deduct_count, 1)
        self.assertTrue(result.files[0].is_file())
        self.assertEqual(self.scans(), [(0, "full", 1, 1)])
        self.assertIn("底账没有更新：合成磁盘错误", result.warnings)

    def test_export_skips_unreadable_template_and_warns(self):
        rows = [record(1, 1), record(2, 2, template="SYNTHETIC-UNAVAILABLE")]
        def get_template(key, *_):
            if key[0] == "SYNTHETIC-UNAVAILABLE":
                raise ValueError("合成模板文件不可用")
            return TEMPLATE

        self.template.side_effect = get_template
        result = engine.export_reports(
            FakeSession([(1, rows, 2)]), TODAY - timedelta(days=2), TODAY,
            self.output, self.data, complaints=False,
        )
        self.assertEqual(result.deduct_count, 1)
        self.assertEqual(len(self.ledger.snapshot().records), 1)
        self.assertIn("底账有 1 条没更新（读不到模板）", result.warnings)
        self.assertIn("扣款明细有 1 条未导出（读不到模板）", result.warnings)


if __name__ == "__main__":
    unittest.main()
