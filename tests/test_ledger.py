from contextlib import closing
from datetime import date, datetime, timedelta
import json
from pathlib import Path
import re
import sqlite3
import sys
from tempfile import TemporaryDirectory
import unittest


sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "app"))

from ledger import Ledger, PageImport
from summary_report import BASE_FIELDS, DETAIL_FIELDS, build_summary, build_summary_from_data, load_source
from wb_fetch import build_excel


TEST_ROOT = Path(r"D:\lxx\mcp-test\localappdata") / "ledger-tests"
ORIGIN = "https://srm.invalid"
IDENT = ("QA_TEMPLATE", 1, "QA")
FIELD_PAIRS = (
    ("扣款单号", "doc"), ("模板名称", "templateName"), ("采购组织", "org"), ("门店名称", "store"),
    ("物料名称", "material_first"), ("物料名称", "material_last"),
    ("应扣款金额", "due"), ("实际扣款金额", "amount"), ("要求确认日期", "confirm_by"),
    ("单据状态", "status_detail"), ("单据状态", "status_base"), ("创建时间", "createTime"),
    ("最后修改时间", "modified_detail"), ("最后修改时间", "modified_base"), ("索赔类型", "claim"),
    ("最后修改用户", "modifier"), ("发现事件日期", "found"), ("扣款说明", "note"),
    ("客诉品牌", "brand"), ("卸货费备注", "unload_note"),
)
TEMPLATES = {IDENT: {"fields": [{"label": label, "field": key} for label, key in FIELD_PAIRS],
                     "templateNameHint": "模拟模板"}}


def raw(index=1, **overrides):
    return {
        "id": str(7020000000000000000 + index), "doc": f"ZQA{index:04d}",
        "templateNumber": IDENT[0], "templateVersion": IDENT[1], "busAccount": IDENT[2],
        "templateName": "非消费者索赔", "org": "合成组织", "store": "浙江合成街区甲店", "store_dictText": "浙江合成街区乙店",
        "material_first": "合成字段一", "material_last": "=合成字段二", "due": "1,234.5789012345679", "amount": "123.40",
        "confirm_by": "2026-11-29", "status_base": "待供应商确认", "status_detail": "待供应商确认",
        "createTime": "2026-11-20 12:00:00", "modified_base": "2026-11-24 12:00:00",
        "modified_detail": "2026-11-24 12:00:00", "claim": "QC_DEMO", "claim_dictText": "质检单",
        "modifier": "QA-OP", "found": "2026-11-19", "note": "=合成说明\n第二行\r\n第三行\x07",
        "brand": "合成品牌", "unload_note": "11月合成备注", **overrides,
    }


def excel(path, records, *, day="2026-11-29"):
    build_excel(records, TEMPLATES, path, {"start": "2026-11-01", "end": day, "fetched_at": day + " 08:00:00",
                                        "date_field": "测试日期", "scanned": len(records), "matched": len(records)})


def payload(path):
    html = path.read_text(encoding="utf-8")
    return json.loads(re.search(r"^const D=(.*);$", html, re.MULTILINE)[1])


class LedgerTests(unittest.TestCase):
    def setUp(self):
        TEST_ROOT.mkdir(parents=True, exist_ok=True)
        temporary = TemporaryDirectory(prefix="mcp-ledger-", dir=TEST_ROOT)
        self.folder = Path(temporary.name).resolve()
        if not self.folder.is_relative_to(TEST_ROOT.resolve()):
            self.fail("unexpected test directory")
        self.addCleanup(temporary.cleanup)
        self.ledger = Ledger(self.folder / "appdata", ORIGIN)

    def test_group_1_raw_page_matches_xlsx_readback(self):
        records = [raw(), raw(2, doc="ZBSQA0002", org=7123456789123456789, due="inf", amount="2,345.10",
                              status_base="CODE", status_base_dictText="作废", claim_dictText="门店报损"),
                   raw(3, doc="SQA0003", claim_dictText="少称", store="=合成门店\n次行", store_dictText=""),
                   raw(4, doc=""), raw(5, doc="ZUNMAPPED", templateNumber="NO_TEMPLATE")]
        workbook = self.folder / "扣款明细_合成.xlsx"
        excel(workbook, records)
        data, _ = load_source(workbook)
        expected = {"base": {row[0]: dict(zip((key for _, key in BASE_FIELDS), row)) for row in data["base"]},
                    "details": {row[0]: dict(zip((key for _, key in DETAIL_FIELDS), row)) for row in data["details"]}}
        self.assertFalse(self.ledger.has_records())
        self.assertFalse(self.ledger.path.exists())
        self.assertEqual(self.ledger.import_page(records, TEMPLATES), PageImport(6, 1))
        snapshot = self.ledger.snapshot()
        self.assertEqual(snapshot.records, expected["base"])
        self.assertEqual(snapshot.details, expected["details"])
        self.assertEqual(snapshot.records["ZQA0001"]["item"], "=合成字段二")
        self.assertEqual(snapshot.details["ZQA0001"]["material"], "合成字段一")
        self.assertEqual(snapshot.records["ZBSQA0002"]["status"], "作废")
        self.assertEqual(snapshot.details["ZBSQA0002"]["status"], "待供应商确认")
        self.assertEqual(snapshot.details["ZQA0001"]["note"], "=合成说明\n第二行\n\n第三行")
        self.assertEqual(self.ledger.revision, 1)
        with closing(sqlite3.connect(self.ledger.path)) as connection:
            self.assertEqual(connection.execute("PRAGMA journal_mode").fetchone()[0], "wal")
        self.assertFalse(Ledger(self.folder / "appdata").has_records())

    def test_group_2_upsert_is_strict_and_independent(self):
        ledger = self.ledger
        self.assertEqual(ledger.import_page([raw()], TEMPLATES).changed, 2)
        verified = raw(status_base="已确认", modified_base="2026-11-21", modified_detail="2026-11-20", note="不应写入")
        self.assertEqual(ledger.import_page([verified], TEMPLATES).changed, 1)
        snap = ledger.snapshot()
        self.assertEqual(snap.records["ZQA0001"]["status"], "已确认")
        self.assertEqual(snap.details["ZQA0001"]["status"], "待供应商确认")
        self.assertNotEqual(snap.details["ZQA0001"]["note"], "不应写入")

        detailed = raw(status_detail="已确认", modified_detail="2026-11-22", modified_base="2026-11-29",
                       note="已确认的合成说明")
        self.assertEqual(ledger.import_page([detailed], TEMPLATES).changed, 1)
        both = raw(status_base="已确认", status_detail="已确认", modified_base="2026-11-23", modified_detail="2026-11-25",
                   amount="85.50", note="修订后的合成说明")
        self.assertEqual(ledger.import_page([both], TEMPLATES).changed, 2)
        before = ledger.revision
        equal = {**both, "amount": "99", "note": "同时间的内容不覆盖"}
        self.assertEqual(ledger.import_page([equal, verified, detailed, raw()], TEMPLATES).changed, 0)
        snap = ledger.snapshot()
        self.assertEqual(snap.revision, before)
        self.assertEqual(snap.records["ZQA0001"]["amount"], 85.5)
        self.assertEqual(snap.details["ZQA0001"]["note"], "修订后的合成说明")

    def test_group_3_file_only_report_matches_and_persists(self):
        output = self.folder / "output"
        output.mkdir()
        old, new = output / "扣款明细_A.xlsx", output / "扣款明细_B.xlsx"
        excel(old, [raw(), raw(2, doc="ZBSQA0002", claim_dictText="门店报损"), raw(3, doc="SQA0003", claim_dictText="少称")])
        excel(new, [raw(status_base="已确认", status_detail="已确认", modified_base="2026-11-26", modified_detail="2026-11-26"),
                    raw(4, doc="QA-投诉", templateName="消费者索赔 DEMO"), raw(5, doc="QA-罚款", templateName="供应商违规处理"),
                    raw(6, doc="QA-卸货", templateName="卸货费用", status_base="作废", status_detail="作废")], day="2026-11-30")
        requested = []
        self.assertEqual(self.ledger.sync_folder(output, progress=requested.append), ())
        self.assertEqual(requested, [f"正在读取 {old.name}（1/2）", f"正在读取 {new.name}（2/2）"])
        snapshot = self.ledger.snapshot()
        self.assertEqual(snapshot.imported_files, 2)
        self.assertEqual(snapshot.as_of, datetime(2026, 11, 30, 8))
        self.assertEqual(self.ledger.as_of(), snapshot.as_of)
        self.assertEqual(self.ledger.sync_folder(output, progress=self.fail), ())
        self.assertEqual(self.ledger.revision, snapshot.revision)
        files_html, ledger_html = output / "files.html", output / "ledger.html"
        build_summary([old, new], files_html, today=date(2026, 11, 30))
        build_summary_from_data(snapshot.records, snapshot.details, snapshot.sources_meta, ledger_html, today=date(2026, 11, 30))
        from_files, from_ledger = payload(files_html), payload(ledger_html)
        from_files.pop("generated")
        from_ledger.pop("generated")
        self.assertEqual(from_files, from_ledger)
        self.assertEqual(from_ledger["totals"]["duplicates"], 1)
        self.assertNotIn("mcp", from_ledger)
        excel(new, [raw(4, doc="QA-投诉", templateName="消费者索赔 DEMO", status_base="已确认", modified_base="2026-11-30")])
        self.assertEqual(self.ledger.sync_folder(output, progress=requested.append), ())
        self.assertEqual(requested[-1], f"正在读取 {new.name}（1/1）")
        new.unlink()
        self.assertEqual(self.ledger.sync_folder(output, progress=self.fail), ())
        after = self.ledger.snapshot()
        self.assertEqual(after.imported_files, 2)
        self.assertEqual(after.records["QA-投诉"]["status"], "已确认")
        self.assertEqual(len(after.records), 6)

    def test_group_3_scan_sources_and_mcp_rows_do_not_leak_into_html(self):
        self.ledger.import_page([raw()], TEMPLATES)
        latest_full = datetime(2026, 11, 27, 8, 31)
        latest_recent = latest_full + timedelta(days=1)
        failure = latest_recent + timedelta(days=1)
        self.ledger.finish_scan(started=latest_full, finished=latest_full, kind="full", pages=1, seen=1, total=1,
                                changed=2, ok=True, has_deduct_time=1, max_deduction_lag=4)
        self.ledger.finish_scan(started=latest_recent, finished=latest_recent, kind="recent", cutoff=date(2026, 11, 4),
                                pages=1, seen=1, total=1, changed=0, ok=True)
        self.ledger.finish_scan(started=failure, finished=failure, kind="full", pages=0, seen=0, total=None,
                                changed=0, ok=False)
        data = self.ledger.snapshot()
        self.assertEqual(data.last_full.finished, latest_full.isoformat())
        self.assertEqual(data.latest_scan.finished, latest_recent.isoformat())
        self.assertEqual(self.ledger.latest_scan(successful=False).finished, failure.isoformat())
        self.assertEqual(data.as_of, latest_recent)
        self.assertEqual([item["name"] for item in data.sources_meta], ["SRM 全量核对", "SRM 最近刷新"])
        self.assertEqual(data.sources_meta[1]["range"], "2026-11-04 ~ 2026-11-28")
        from summary_report import analyze
        mcp = analyze(data.records, data.details, data.sources_meta, today=date(2026, 11, 30), include_mcp=True)["mcp"]
        self.assertEqual(len(mcp["stores"]), 1)
        self.assertEqual(len(mcp["pending"]), 1)
        self.assertEqual(mcp["documents"][0]["day"], "2026-11-20")
        self.assertNotIn("note", mcp["documents"][0])
        report = self.folder / "ledger.html"
        result = build_summary_from_data(data.records, data.details, data.sources_meta, report, today=date(2026, 11, 30))
        self.assertEqual(result.files, 0)
        html = payload(report)
        self.assertEqual(html["as_of"], "2026-11-28")
        self.assertEqual(html["gaps"], [])
        self.assertEqual(html["ledger"]["last_full"], latest_full.isoformat())
        self.assertNotIn("mcp", html)


if __name__ == "__main__":
    unittest.main()
