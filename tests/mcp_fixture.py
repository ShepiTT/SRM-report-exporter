"""合成 MCP 夹具，所有文件写到调用方提供的测试目录。"""
from __future__ import annotations

import os
import sys
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
TEST_ROOT = Path(r"D:\lxx\mcp-test")
TEST_LOCAL = TEST_ROOT / "localappdata"
ORIGIN = "https://srm.invalid"
STORES = ("虚构甲门店", "虚构乙门店")
NUMBERS = ("ZBS-SYNTH-0041", "Z-SYNTH-0042", "S-SYNTH-0043")
PRIVATE_NOTE = "示例备注禁止回传"


def env_for(local):
    return {
        **os.environ, "LOCALAPPDATA": str(local), "APPDATA": str(local / "roaming"),
        "TEMP": str(local / "temp"), "TMP": str(local / "temp"),
        "WEBVIEW2_USER_DATA_FOLDER": str(local / "webview"),
        "WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS": (
            "--disable-background-networking --no-proxy-server "
            "--host-resolver-rules=\"MAP * ~NOTFOUND\""
        ),
        "HTTP_PROXY": "http://127.0.0.1:1", "HTTPS_PROXY": "http://127.0.0.1:1",
        "ALL_PROXY": "http://127.0.0.1:1", "NO_PROXY": "",
        "PYTHONUTF8": "1",
    }


def prepare(local, output, *, session=False):
    """用公开字段名创建虚构工作簿；可选写入无法登录的 DPAPI 测试会话。"""
    import json

    sys.path.insert(0, str(ROOT / "app"))
    from site_profile import SiteProfile, save_site_profile
    from summary_report import BASE_FIELDS, DETAIL_FIELDS, INFO_SHEET, SUMMARY_SHEET

    data = local / "SrmReportExporterPortable"
    for path in (data, output, local / "temp", local / "roaming"):
        path.mkdir(exist_ok=True, parents=True)
    save_site_profile(data, SiteProfile(ORIGIN))
    (data / "settings.json").write_text(json.dumps({
        "output_dir": str(output), "deduct": True, "complaints": True,
        "schedule_enabled": False, "summary_after_export": True,
    }, ensure_ascii=False), encoding="utf-8")
    now = date.today()
    yesterday = (now - timedelta(days=1)).isoformat()
    tomorrow = (now + timedelta(days=1)).isoformat()
    workbook = Workbook()
    base = workbook.active
    base.title = SUMMARY_SHEET
    base.append([label for label, _ in BASE_FIELDS])
    detail = workbook.create_sheet("非消费者索赔")
    detail.append([label for label, _ in DETAIL_FIELDS])
    for index, (number, store, claim, amount, status) in enumerate(zip(
        NUMBERS, (STORES[0], STORES[1], STORES[0]), ("门店报损", "质检单", "少称"),
        ("36.54", "120.00", "10"), ("待供应商确认", "待供应商确认", "已确认"),
    )):
        fixed = {
            "id": number, "template": "非消费者索赔", "org": "虚构采购组织",
            "store": store, "item": "虚构测试物料", "amount": amount, "due": amount,
            "confirm_by": tomorrow if index else now.isoformat(), "status": status,
            "created": yesterday + " 09:00:00", "modified": yesterday + " 10:00:00",
            "claim": claim, "note": PRIVATE_NOTE,
        }
        base.append([fixed.get(key) for _, key in BASE_FIELDS])
        detail.append([fixed.get(key) for _, key in DETAIL_FIELDS])
    info = workbook.create_sheet(INFO_SHEET)
    info.append(["项目", "值"])
    info.append(["查询日期", f"{yesterday} ~ {yesterday}"])
    info.append(["抓取时间", f"{now:%Y-%m-%d} 09:30:00"])
    workbook.save(output / "扣款明细_合成测试.xlsx")
    workbook.close()
    if session:
        from app_auth import SESSION_FILE, _write_protected
        _write_protected(data / SESSION_FILE, {
            "origin": ORIGIN, "local": {"t_token": "synthetic-test-token-no-real-login"},
        })
    return data
