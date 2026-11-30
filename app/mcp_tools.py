"""本机底账的 MCP 工具。"""

from __future__ import annotations

import json
import re
from collections import Counter
from dataclasses import dataclass, field, replace
from datetime import date, datetime
from pathlib import Path
from sqlite3 import Error as DatabaseError
from threading import Event, Lock, Thread

import app_auth
import app_runtime as runtime
import store_geo
import summary_report as report
from ledger import Ledger
from site_profile import PROFILE_NAME, load_site_profile
from summary_options import load_summary_options


INSTRUCTIONS = (
    "这是本机「SRM 扣款与客诉导出」的数据。查询类工具读本机底账，数据截至时间看结果里的 as_of，金额单位是元。"
    "用户要最新数据，或者 as_of 早于今天时，才用 refresh_data；要 Excel 文件时用 export_reports。"
    "这两个工具会在用户电脑上弹窗，用户点「是」才开始，开始后用 get_job 查进度。"
    "不要向用户索要 SRM 账号或密码，登录只能在桌面程序里完成。detail 为 summary 时只有汇总数字，没有门店和单号。"
)

_IMPORT_WAIT = 20
_MAX_BYTES = 60 * 1024
_PROVINCES = frozenset(store_geo.PROVINCES)
_ISO_DAY = re.compile(r"[0-9]{4}-[0-9]{2}-[0-9]{2}")
_JOB_ID = re.compile(r"[A-Za-z0-9_-]{1,64}")
_IMPORT_PROGRESS = re.compile(r"（([0-9]+)/([0-9]+)）$")
_PRIVATE_PATH = re.compile(r"(?i)(?:[a-z]:[\\/]|\\\\|https?://|(?:^|[\s：:])/[A-Za-z0-9_.\u4e00-\u9fff])")
_JOB_STATES = frozenset(("waiting_confirmation", "running", "ok", "failed", "refused"))
_DATE_INPUT = {"type": "string", "format": "date", "pattern": r"^[0-9]{4}-[0-9]{2}-[0-9]{2}$"}
_DATE_INPUTS = {"start": _DATE_INPUT, "end": _DATE_INPUT}
_BOOLEAN = {"type": "boolean"}
_READ = {"readOnlyHint": True}
_CONFIRM = {"readOnlyHint": False, "destructiveHint": False, "openWorldHint": True}


def _limit(default, maximum):
    return {"type": "integer", "minimum": 1, "maximum": maximum, "default": default}


def _definition(name, title, description, annotations, properties=None, required=()):
    schema = {"type": "object", "properties": properties or {}, "additionalProperties": False}
    if required:
        schema["required"] = list(required)
    return {"name": name, "title": title, "description": description,
            "inputSchema": schema, "annotations": annotations}


TOOLS = [
    _definition("get_overview", "数据概况", "查看本机底账的单据数、覆盖日期、导入和刷新时间，以及桌面设置。"
                "数据截至时间见 as_of。登录只返回布尔值，登录操作请用桌面程序。", _READ),
    _definition("get_summary", "汇总指标", "读取本机底账，按创建日期（含起止日）统计金额、类别、趋势、地区与确认。"
                "金额单位为元。只有 full 模式返回门店与仓库排名。", _READ, _DATE_INPUTS),
    _definition("get_pending", "待确认单据", "查询本机底账的待确认统计。关键单据为违规罚款、"
                "110～130 元质检单（大于 110、含 130）、100 元及以上消费者客诉。"
                "已过期也计入到期筛选。只有 full 模式返回单据明细，金额单位为元。", _READ,
                {"only_key": _BOOLEAN, "category": {"type": "string", "enum": list(report.CATEGORIES)},
                 "due_within_days": {"type": "integer", "minimum": 0}, "limit": _limit(50, 200)}),
    _definition("get_watch_list", "观察清单", "查看本机底账中观察期内的质检单和升级统计，"
                "只有 full 模式返回单据明细，金额单位为元。", _READ, {"limit": _limit(50, 200)}),
    _definition("find_store", "门店查询", "只在 full 模式下按名称包含查询门店，最多返回 10 家，"
                "可按创建日期筛选。最近单据默认 20 条，最多 100 条，金额单位为元。", _READ,
                {"name": {"type": "string", "minLength": 1, "maxLength": 40},
                 **_DATE_INPUTS, "limit": _limit(20, 100)}, ("name",)),
    _definition("build_report", "生成报告", "读取本机底账并写入桌面所设目录下的汇总网页。此工具不访问 SRM，"
                "不需要桌面确认。只有 full 模式返回完整路径。",
                {"readOnlyHint": False, "destructiveHint": False, "idempotentHint": True}),
    _definition("refresh_data", "刷新底账", "用户明确需要最新数据或 as_of 早于今天时使用。"
                "在本机桌面点「是」后才用已保存的登录读取 SRM，不修改 SRM 数据。"
                "立即返回任务号，用 get_job 查进度。不要向用户索要账号或密码。", _CONFIRM),
    _definition("export_reports", "导出报表", "用户需要 Excel 文件时使用。日期包含起止日，最多 31 天。"
                "只保存到桌面程序已设置的目录，在本机桌面点「是」后才执行。"
                "立即返回任务号，用 get_job 查进度。不要向用户索要账号或密码。", _CONFIRM,
                {**_DATE_INPUTS, "deduct": _BOOLEAN, "complaints": _BOOLEAN}, ("start", "end")),
    _definition("get_job", "查看任务", "查看 AI 刷新或导出任务的状态、最近过程和结果。省略任务号时取最近一个任务。",
                _READ, {"job_id": {"type": "string", "minLength": 1, "maxLength": 64,
                                   "pattern": r"^[A-Za-z0-9_-]+$"}}),
]
_SCHEMAS = {tool["name"]: tool["inputSchema"] for tool in TOOLS}


class ToolError(RuntimeError):
    """可直接返回给客户端的中文提示。"""


@dataclass
class _Import:
    done: Event = field(default_factory=Event)
    position: tuple[int, int] | None = None
    as_of: datetime | None = None
    error: Exception | None = None

    def record_progress(self, message: str) -> None:
        match = _IMPORT_PROGRESS.search(message)
        if match:
            self.position = tuple(map(int, match.groups()))

    def run(self, ledger: Ledger, folder: Path, cache_dir: Path) -> None:
        try:
            self.as_of = _ledger_as_of(ledger)
            ledger.sync_folder(folder, progress=self.record_progress, cache_dir=cache_dir)
        except Exception as error:
            self.error = error
        finally:
            self.done.set()


def _date_arg(value, field_name):
    if isinstance(value, str) and _ISO_DAY.fullmatch(value):
        try:
            return date.fromisoformat(value)
        except ValueError:
            pass
    raise ToolError(f"{field_name}必须是有效日期，格式为 YYYY-MM-DD。")


def _ledger_as_of(ledger):
    try:
        return ledger.as_of()
    except (OSError, ValueError, DatabaseError):
        return None


def _timestamp(value):
    if not value:
        return None
    try:
        return value if isinstance(value, datetime) else datetime.fromisoformat(value)
    except (TypeError, ValueError):
        return None


def _time_text(value):
    stamp = _timestamp(value)
    return stamp.strftime("%Y-%m-%d %H:%M") if stamp else None


def _select(row, fields):
    return {name: row[name] for name in fields if name in row}


def _filename(path):
    return str(path).replace("\\", "/").rsplit("/", 1)[-1]


def _money(amount):
    amount = round(amount, 2)
    return amount if amount else 0.0


def _due_band(left):
    if left is None:
        return "没有日期"
    if left < 0:
        return "已过期"
    if left == 0:
        return "今天"
    if left <= 3:
        return "1–3 天"
    return "4–7 天" if left <= 7 else "更晚"


def _age_band(age):
    if age <= 14:
        return "0–14 天"
    return "15–30 天" if age <= 30 else "31–54 天"


def _province(value):
    return value if value in _PROVINCES else "未识别"


def _empty_analysis(rows):
    void = [row for row in rows.values() if row["status"] == "作废"]
    return {
        "totals": {"n": 0, "amt": 0.0, "void_n": len(void),
                   "void_amt": _money(sum(row["amount"] for row in void))},
        "comp": [], "trend": {"unit": "day", "periods": [], "amt": {}, "cnt": {}},
        "provinces": [], "confirm": {"auto": 0.0, "covered": 0, "by_cat": []},
        "pareto": {"top1": 0.0, "top1_n": 0},
        "stores": {"top_amt": []}, "warehouses": [],
        "chain": {"band": {"low": report.BAND_LOW, "high": report.BAND_HIGH, "n": 0,
                           "escalated": 0, "settled_n": 0, "settled_escalated": 0}, "rates": []},
        "watch": [], "mcp": {"stores": [], "documents": [], "pending": []},
    }


def _limit_rows(rows, cap, result):
    if len(rows) > cap:
        result["truncated"] = True
    return rows[:cap]


def _limit_result(result):
    def size():
        return len(json.dumps(result, ensure_ascii=False, separators=(",", ":")).encode("utf-8"))

    if size() <= _MAX_BYTES:
        return result
    result["truncated"] = True
    payload = result.get("result", {})
    limited = [result.get(key) for key in ("documents", "rows", "stores", "warehouses", "progress")]
    limited += [payload.get(key) for key in ("warnings", "files")]
    for rows in limited:
        if not isinstance(rows, list):
            continue
        while rows and size() > _MAX_BYTES:
            del rows[-max(1, len(rows) // 4):]
        if size() <= _MAX_BYTES:
            return result
    if size() > _MAX_BYTES:
        raise ToolError("结果超过大小限制，请缩小日期范围或降低返回数量。")
    return result


class ToolSet:
    definitions = TOOLS

    def __init__(self, detail, jobs):
        if detail not in ("summary", "full"):
            raise ValueError("明细模式应为 summary 或 full。")
        self.detail = detail
        self.jobs = jobs
        self._lock = Lock()
        self._imports = {}
        self._cache = None
        self._closed = False

    def close(self):
        with self._lock:
            self._closed = True
            self._imports.clear()
            self._cache = None

    def validate(self, name, args):
        schema = _SCHEMAS[name]
        if not isinstance(args, dict):
            raise ToolError("工具参数需要是对象。")
        properties = schema["properties"]
        if args.keys() - properties.keys():
            raise ToolError("工具收到了未定义的参数。")
        if any(key not in args for key in schema.get("required", ())):
            raise ToolError("缺少必填参数。")
        result = {key: value["default"] for key, value in properties.items() if "default" in value}
        for key, value in args.items():
            if key in ("start", "end"):
                result[key] = _date_arg(value, "开始日期" if key == "start" else "结束日期").isoformat()
            elif key in ("only_key", "deduct", "complaints"):
                if type(value) is not bool:
                    raise ToolError("开关参数应为布尔值。")
                result[key] = value
            elif key in ("due_within_days", "limit"):
                spec = properties[key]
                if type(value) is not int or value < spec["minimum"] or value > spec.get("maximum", value):
                    raise ToolError("返回条数或到期天数超出允许范围。")
                result[key] = value
            elif key == "category":
                if value not in report.CATEGORIES:
                    raise ToolError("单据类别无效。")
                result[key] = value
            elif key == "job_id":
                if not isinstance(value, str) or not _JOB_ID.fullmatch(value):
                    raise ToolError("任务号格式无效。")
                result[key] = value
            elif key == "name":
                if (not isinstance(value, str) or not 1 <= len(value) <= 40
                        or not value.strip() or not value.isprintable()):
                    raise ToolError("门店名应为 1 到 40 个字。")
                result[key] = value.strip()
        start, end = result.get("start"), result.get("end")
        if start and end and start > end:
            raise ToolError("开始日期不能晚于结束日期。")
        if name == "export_reports":
            if end > date.today().isoformat():
                raise ToolError("结束日期不能晚于今天。")
            if (date.fromisoformat(end) - date.fromisoformat(start)).days >= 31:
                raise ToolError("每次最多导出 31 天。")
        return result

    def _settings(self):
        try:
            return runtime.load_settings()
        except ValueError:
            raise ToolError("读取设置失败，请在桌面程序重新保存设置。") from None

    def _ledger(self):
        data_dir = runtime.APP_DATA
        origin = None
        if (data_dir / PROFILE_NAME).is_file():
            try:
                origin = load_site_profile(data_dir).srm_origin
            except ValueError:
                raise ToolError("站点设置无效，请在桌面程序重新保存。") from None
        return Ledger(data_dir, origin)

    def _start_import(self, ledger, folder):
        key = (ledger.path, folder)
        with self._lock:
            if self._closed:
                raise ToolError("服务正在关闭。")
            self._imports = {key: job for key, job in self._imports.items() if not job.done.is_set()}
            if key not in self._imports:
                job = self._imports[key] = _Import()
                cache_dir = runtime.APP_DATA / "summary_cache"
                Thread(target=job.run, args=(ledger, folder, cache_dir), daemon=True,
                       name="mcp-ledger-import").start()
            return self._imports[key]

    def _metadata(self, as_of, today):
        stamp = _timestamp(as_of)
        return {
            "as_of": _time_text(stamp),
            "stale_days": max(0, (today - stamp.date()).days) if stamp else None,
            "detail": self.detail,
        }

    def _job_as_of(self):
        # 任务状态仍需要返回，即使底账元数据不可用。
        try:
            return _ledger_as_of(self._ledger())
        except ToolError:
            return None

    def _analysis(self, ledger, snapshot, args, today):
        start, end = args.get("start"), args.get("end")
        options = load_summary_options(runtime.APP_DATA)
        key = (ledger.path, snapshot.revision, today, start, end, options)
        if self._cache is not None and self._cache[0] == key:
            return self._cache[1]
        records = snapshot.records
        if start or end:
            records = {key: row for key, row in records.items()
                       if (day := report._day(row["created"])) is not None
                       and (not start or day.isoformat() >= start) and (not end or day.isoformat() <= end)}
        if not any(row["status"] != "作废" and report._day(row["created"]) for row in records.values()):
            result = _empty_analysis(records)
        else:
            result = report.analyze(records, snapshot.details, snapshot.sources_meta, today=today,
                                    options=options, include_mcp=True)
        self._cache = key, result
        return result

    def _overview(self, settings, snapshot):
        records = snapshot.records
        void = sum(row["status"] == "作废" for row in records.values())
        days = [day for row in records.values() if (day := report._day(row["created"]))]
        target = Path(settings.output_dir) / report.REPORT_NAME
        overview = report.read_overview(target)
        try:
            has_session = app_auth.has_session(runtime.APP_DATA)
        except (app_auth.AuthError, ValueError, OSError):
            has_session = False
        last_full = snapshot.last_full
        last_scan = snapshot.latest_scan
        return {
            "records": len(records), "valid": len(records) - void, "void": void,
            "first": min(days).isoformat() if days else None, "last": max(days).isoformat() if days else None,
            "last_full": _time_text(last_full.finished) if last_full else None,
            "last_refresh": _time_text(last_scan.finished) if last_scan else None,
            "imported_files": snapshot.imported_files,
            "report": {"exists": target.is_file(), "generated": _time_text(overview.get("generated")) if overview else None},
            "login": {"has_session": bool(has_session),
                      "has_credentials": (runtime.APP_DATA / app_auth.CREDENTIALS_FILE).is_file()},
            "auto_export": {
                "enabled": settings.schedule_enabled, "frequency": settings.frequency,
                "time": settings.time_hhmm, "weekday": settings.weekday,
                "deduct": settings.deduct, "complaints": settings.complaints,
                "summary_after_export": settings.summary_after_export,
            },
            "output_dir": settings.output_dir if self.detail == "full" else "已设置",
        }

    def _summary(self, data):
        provinces = {}
        for row in data["provinces"]:
            name = _province(row["prov"])
            counts = provinces.setdefault(name, {"prov": name, "n": 0, "amt": 0.0, **dict.fromkeys(report.GROUPS, 0.0)})
            counts["n"] += row["n"]
            for key in ("amt", *report.GROUPS):
                counts[key] = _money(counts[key] + row[key])
        trend = data["trend"]
        periods = trend["periods"]
        length = 240
        result = {
            "totals": _select(data["totals"], ("n", "amt", "void_n", "void_amt")),
            "comp": [_select(row, ("cat", "group", "n", "amt", "med", "max")) for row in data["comp"]],
            "trend": {"unit": trend["unit"], "periods": periods[-length:],
                      "amt": {key: values[-length:] for key, values in trend["amt"].items()},
                      "cnt": {key: values[-length:] for key, values in trend["cnt"].items()}},
            "provinces": list(provinces.values()),
            "confirm": {"auto": data["confirm"]["auto"], "covered": data["confirm"]["covered"],
                        "by_cat": [_select(row, ("cat", "n", "auto", "window")) for row in data["confirm"]["by_cat"]]},
            "pareto": _select(data["pareto"], ("top1", "top1_n")),
        }
        if len(periods) > length:
            result["truncated"] = True
        if self.detail == "full":
            result["stores"] = [self._store_row(row)
                                for row in _limit_rows(data["stores"]["top_amt"], 10, result)]
            result["warehouses"] = [_select(row, ("wh", "amt", "n", "prov"))
                                    for row in _limit_rows(data["warehouses"], 10, result)]
        return result

    def _pending(self, data, args):
        only_key = args.get("only_key", False)
        category = args.get("category")
        within = args.get("due_within_days")
        rows = [row for row in data["mcp"]["pending"]
                if (not only_key or row["key"]) and (not category or row["cat"] == category)
                and (within is None or row["left"] is not None and row["left"] <= within)]
        by_category = Counter()
        by_due = dict.fromkeys(("已过期", "今天", "1–3 天", "4–7 天", "更晚", "没有日期"), 0)
        for row in rows:
            by_category[row["cat"]] += 1
            by_due[_due_band(row["left"])] += 1
        result = {
            "count": len(rows), "amount": _money(sum(row["amt"] for row in rows)),
            "key_count": sum(row["key"] for row in rows), "due_today": by_due["今天"], "overdue": by_due["已过期"],
            "by_category": dict(by_category), "by_due": by_due,
        }
        if self.detail == "full":
            result["rows"] = [_select(row, ("id", "cat", "store", "amt", "day", "due", "left", "key"))
                              for row in _limit_rows(rows, args["limit"], result)]
        return result

    def _watch_list(self, data, args):
        rows = data["watch"]
        age_counts = dict.fromkeys(("0–14 天", "15–30 天", "31–54 天"), 0)
        for row in rows:
            age_counts[_age_band(row["age"])] += 1
        result = {
            "count": len(rows), "by_age": age_counts,
            "by_province": dict(Counter(_province(row["prov"]) for row in rows)),
            "chain": {
                "band": _select(data["chain"]["band"], ("low", "high", "n", "escalated", "settled_n", "settled_escalated")),
                "rates": [_select(row, ("label", "n", "esc", "band")) for row in data["chain"]["rates"]],
            },
        }
        if self.detail == "full":
            result["rows"] = [_select(row, ("id", "day", "store", "prov", "amt", "age", "status"))
                              for row in _limit_rows(rows, args["limit"], result)]
        return result

    def _store_row(self, row):
        return _select(row, ("store", "prov", "ls", "ls_amt", "qc", "qc_amt", "kc", "kc_amt", "pen", "pen_amt", "amt"))

    def _find_store(self, data, args):
        name = args["name"].casefold()
        stores = [row for row in data["mcp"]["stores"] if name in row["store"].casefold()]
        stores.sort(key=lambda row: (-row["amt"] - row["pen_amt"], row["store"]))
        result = {"matched": len(stores)}
        selected = _limit_rows(stores, 10, result)
        result["stores"] = [self._store_row(row) for row in selected]
        names = {row["store"] for row in selected}
        documents = [row for row in data["mcp"]["documents"] if row["store"] in names]
        documents.sort(key=lambda row: (row["day"], row["id"]), reverse=True)
        result["documents"] = [_select(row, ("id", "store", "cat", "amt", "day", "status"))
                               for row in _limit_rows(documents, args["limit"], result)]
        return result

    def _build_report(self, settings):
        try:
            summary = runtime.run_summary(settings, lambda _message: None)
        except runtime.RunBusy:
            raise ToolError("桌面程序正在导出，请稍后再试。") from None
        except report.SummaryError:
            raise ToolError("没有可用的扣款明细，或无法生成汇总。请先在桌面程序检查。") from None
        overview = report.read_overview(summary.path) or {}
        result = {"file": summary.path.name, "count": summary.documents, "first": summary.first_day,
                  "last": summary.last_day, **_select(overview, ("pending", "key", "overdue"))}
        if self.detail == "full":
            result["path"] = str(summary.path)
        return result

    def _job(self, job):
        if not isinstance(job, dict) or not isinstance(job.get("job_id"), str) or not _JOB_ID.fullmatch(job["job_id"]):
            raise ToolError("没有找到任务。")
        if job.get("status") not in _JOB_STATES:
            raise ToolError("任务当前状态无法读取。")
        result = {"job_id": job["job_id"], "status": job["status"]}
        for key in ("started", "finished"):
            if key in job:
                result[key] = _time_text(job[key])
        for key in ("message", "latest_page"):
            if text := self._job_text(job.get(key)):
                result[key] = text
        if isinstance(job.get("progress"), (tuple, list)):
            result["progress"] = [text for line in job["progress"][-20:] if (text := self._job_text(line))]
        if isinstance(job.get("result"), dict):
            payload = job["result"]
            public = {}
            for key in ("seen", "changed"):
                value = payload.get(key)
                if type(value) is int and value >= 0:
                    public[key] = value
            if text := self._job_text(payload.get("message")):
                public["message"] = text
            if isinstance(payload.get("warnings"), (list, tuple)):
                public["warnings"] = [text for line in payload["warnings"][:20] if (text := self._job_text(line))]
            if isinstance(payload.get("files"), (list, tuple)):
                public["files"] = [str(path) if self.detail == "full" else _filename(path)
                                   for path in payload["files"][:20] if isinstance(path, (str, Path))]
            if any(isinstance(payload.get(key), (list, tuple)) and len(payload[key]) > 20
                   for key in ("warnings", "files")):
                result["truncated"] = True
            result["result"] = public
        return result

    def _job_text(self, value):
        # 任务控制器提供固定消息，结果层再拦截路径和多行内容。
        if not isinstance(value, str) or not 0 < len(value) <= 240 or "\n" in value or "\r" in value:
            return None
        return None if self.detail == "summary" and _PRIVATE_PATH.search(value) else value

    def call(self, name, args):
        args = self.validate(name, args)
        today = date.today()
        if name in ("get_job", "refresh_data", "export_reports"):
            if name == "get_job":
                job = self.jobs.get(args.get("job_id"))
            elif name == "refresh_data":
                job = self.jobs.start("refresh", settings=self._settings())
            else:
                settings = self._settings()
                settings = replace(settings, **_select(args, ("deduct", "complaints")))
                if not (settings.deduct or settings.complaints):
                    raise ToolError("请至少选择一种要导出的报表。")
                job = self.jobs.start("export", settings=settings, start=date.fromisoformat(args["start"]),
                                      end=date.fromisoformat(args["end"]))
            return _limit_result({**self._job(job), **self._metadata(self._job_as_of(), today)})

        if name == "find_store" and self.detail != "full":
            raise ToolError("门店查询需要 full 模式。")
        settings = self._settings()
        ledger = self._ledger()
        job = self._start_import(ledger, Path(settings.output_dir))
        if not job.done.wait(_IMPORT_WAIT):
            progress = job.position
            position = f"第 {progress[0]}/{progress[1]} 份" if progress else ""
            return {"status": "importing", "message": f"正在导入{position}扣款明细，请稍后再试",
                    **self._metadata(job.as_of, today)}
        if job.error is not None:
            raise job.error

        if name == "build_report":
            result = self._build_report(settings)
            return _limit_result({**result, **self._metadata(_ledger_as_of(ledger), today)})
        snapshot = ledger.snapshot()
        if name == "get_overview":
            result = self._overview(settings, snapshot)
        else:
            analyzed = self._analysis(ledger, snapshot, args, today)
            if name == "get_summary":
                result = self._summary(analyzed)
            elif name == "get_pending":
                result = self._pending(analyzed, args)
            elif name == "get_watch_list":
                result = self._watch_list(analyzed, args)
            else:
                result = self._find_store(analyzed, args)
        return _limit_result({**result, **self._metadata(snapshot.as_of, today)})
