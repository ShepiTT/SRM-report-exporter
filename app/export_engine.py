"""Read the authenticated SRM list and export the selected Excel reports."""
import hashlib
import json
import sqlite3
import time
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.parse import parse_qs, urlsplit

import requests

import wb_fetch
import wb_fetch_bill
from ledger import Ledger, Scan
from site_profile import load_site_profile
from wb_template_fields import get_template

LIST_PATH = "/els/finance/saleDeductCost/list"
DETAIL_API_PATH = "/gateway/qualitywarning/api/open/customerComplaintForm/queryDetail/"
PAGE_SIZE = 500
PAGE_PAUSE = 1.2
DETAIL_PAUSE = 0.5
DETAIL_CACHE_LIFETIME = 60 * 60 * 24


class ExportError(RuntimeError):
    """An issue that prevents a reliable export."""


class InconsistentPagination(ExportError):
    """The source list changed or repeated while being scanned."""


@dataclass(frozen=True)
class ExportResult:
    files: tuple[Path, ...]
    warnings: tuple[str, ...]
    deduct_count: int
    complaint_count: int


@dataclass
class _ScanState:
    started: datetime = field(default_factory=datetime.now)
    pages: int = 0
    seen: int = 0
    total: int | None = None
    changed: int = 0
    skipped: int = 0
    has_deduct_time: int = 0
    max_deduction_lag: int = 0
    full: bool = False


def _scan_once(session, start, end, progress, *, on_page=None, cutoff=None, state=None):
    state = state if state is not None else _ScanState()
    matched = []
    seen_ids = set()
    unknown_dates = 0
    oldest_created = None
    for page in range(1, 10_001):
        try:
            payload = session.get(
                LIST_PATH, keyWord="", pageSize=PAGE_SIZE, pageNo=page,
                filter="{}", column="id", order="desc",
            )
        except requests.RequestException:
            raise ExportError(f"读取 SRM 第 {page} 页失败，请检查网络后重试。") from None
        result = payload.get("result") if isinstance(payload, dict) else None
        if (not isinstance(result, dict) or payload.get("success") is False
                or not isinstance(result.get("records"), list)):
            raise ExportError(f"SRM 第 {page} 页未返回有效的扣款列表，请核对账号权限或系统状态。")

        records = result["records"]
        page_total = result.get("total")
        if page_total is not None:
            try:
                page_total = int(page_total)
            except (TypeError, ValueError):
                raise ExportError("SRM 返回的扣款总条数格式异常。") from None
            if page_total < 0:
                raise ExportError("SRM 返回的扣款总条数格式异常。")
            if state.total is not None and page_total != state.total:
                raise InconsistentPagination("扫描期间 SRM 扣款总条数发生变化。")
            state.total = page_total

        page_ids = set()
        for record in records:
            if not isinstance(record, dict) or not record.get("id"):
                raise ExportError(f"SRM 第 {page} 页存在缺少标识的记录，无法核对完整性。")
            record_id = str(record["id"])
            if record_id in seen_ids or record_id in page_ids:
                raise InconsistentPagination("SRM 返回了重复扣款记录，无法核对完整性。")
            page_ids.add(record_id)
        count = len(seen_ids) + len(page_ids)
        if state.total is not None and count > state.total:
            raise InconsistentPagination("扫描条数超过 SRM 返回的总条数。")
        if not records and state.total is not None and count != state.total:
            raise InconsistentPagination("SRM 列表已结束，扫描条数与总条数不一致。")

        seen_ids.update(page_ids)
        state.pages = page
        state.seen = count
        for record in records:
            created = _record_date(record, "createTime")
            record_date = _deduction_date(record)
            state.has_deduct_time += bool(record.get("deductTime"))
            if created:
                if oldest_created is None or created < oldest_created:
                    oldest_created = created
                if record_date:
                    state.max_deduction_lag = max(state.max_deduction_lag, (record_date - created).days)
            if record_date is None:
                unknown_dates += 1
            elif start is not None and start <= record_date <= end:
                matched.append(record)

        if on_page is not None and records:
            on_page(records)
        if page == 1 or page % 5 == 0:
            count_text = f"{count}/{state.total}" if state.total is not None else str(count)
            hits = f"，区间命中 {len(matched)} 条" if start is not None else ""
            progress(f"正在读取 SRM 第 {page} 页，已核对 {count_text} 条{hits}。")
        if not records or (state.total is not None and count == state.total):
            state.full = True
            return matched, count, unknown_dates
        if cutoff is not None and oldest_created is not None and oldest_created < cutoff:
            return matched, count, unknown_dates
        time.sleep(PAGE_PAUSE)

    raise ExportError("扫描超过 10,000 页，当前无法核对整个 SRM 列表。")


def _record_date(record, field):
    value = record.get(field)
    if isinstance(value, str):
        try:
            return date.fromisoformat(value[:10])
        except ValueError:
            pass
    return None


def _deduction_date(record):
    return _record_date(record, "deductTime") or _record_date(record, "createTime")


def _complaint_params(link, complaint_origin):
    if not isinstance(link, str) or not link:
        return None
    try:
        url = urlsplit(link)
        portal = urlsplit(complaint_origin)
        if (url.scheme != "https" or url.hostname != portal.hostname
                or url.port not in (None, 443, 7084, portal.port)
                or url.username is not None or url.password is not None
                or url.path != "/customerComplaintDetails"):
            return None
        query = parse_qs(url.query, max_num_fields=16)
    except ValueError:
        return None
    ids, codes = query.get("id", []), query.get("code", [])
    if query.get("type") != ["supplier"] or len(ids) != 1 or len(codes) != 1:
        return None
    return {"id": ids[0], "code": codes[0]}


def _get_complaint_details(records, data_dir, complaint_origin, progress):
    pending = []
    for record in records:
        params = _complaint_params(record.get("exchangeRate"), complaint_origin)
        if params:
            pending.append((str(record["id"]), params))
    if not pending:
        return {}, False

    details = {}
    service_unavailable = False
    now = time.time()
    import contextlib

    detail_url = complaint_origin + DETAIL_API_PATH
    data_dir.mkdir(parents=True, exist_ok=True)
    with contextlib.closing(sqlite3.connect(data_dir / "complaint_details.sqlite3")) as cache:
        cache.execute("CREATE TABLE IF NOT EXISTS details ("
                      "cache_key TEXT PRIMARY KEY, saved REAL NOT NULL, value TEXT NOT NULL)")
        recent_cutoff = now - DETAIL_CACHE_LIFETIME
        consecutive_failures = 0
        with requests.Session() as http:
            for index, (record_id, params) in enumerate(pending, start=1):
                encoded_key = json.dumps([params["id"], params["code"]], ensure_ascii=False)
                cache_key = hashlib.sha256(encoded_key.encode("utf-8")).hexdigest()
                saved = cache.execute(
                    "SELECT value FROM details WHERE cache_key = ? AND saved >= ?",
                    (cache_key, recent_cutoff),
                ).fetchone()
                if saved:
                    details[record_id] = json.loads(saved[0])
                elif not service_unavailable:
                    data, stop, transient_failure = _fetch_complaint_detail(http, detail_url, params)
                    consecutive_failures = consecutive_failures + 1 if transient_failure else 0
                    service_unavailable = stop or consecutive_failures >= 3
                    if data:
                        details[record_id] = data
                        with cache:
                            cache.execute(
                                "INSERT OR REPLACE INTO details(cache_key, saved, value) VALUES (?, ?, ?)",
                                (cache_key, time.time(), json.dumps(data, ensure_ascii=False)),
                            )
                    if not service_unavailable and index < len(pending):
                        time.sleep(DETAIL_PAUSE)
                if index == len(pending) or index % 10 == 0:
                    progress(f"正在核对客诉详情，已核对 {index}/{len(pending)} 条链接。")
    return details, service_unavailable


def _fetch_complaint_detail(http, detail_url, params):
    try:
        response = http.get(detail_url, params=params, timeout=20, allow_redirects=False)
        if response.status_code == 429:
            return None, True, True
        if response.status_code != 200:
            return None, False, response.status_code >= 500
        payload = response.json()
    except (requests.RequestException, ValueError):
        return None, False, True
    if isinstance(payload, dict) and payload.get("success") and isinstance(payload.get("data"), dict):
        return payload["data"], False, False
    return None, False, False


class _Templates:
    def __init__(self, site_cache, origin):
        self.cache_dir = site_cache / "templates"
        self.origin = origin
        self.available = {}
        self.unavailable = set()

    def load(self, records):
        for record in records:
            key = wb_fetch.template_key(record)
            if key in self.available or key in self.unavailable:
                continue
            try:
                template = get_template(key, self.cache_dir, self.origin)
            except (OSError, ValueError, requests.RequestException):
                self.unavailable.add(key)
                continue
            self.available[key] = template
        return self.available


@dataclass
class _LedgerScan:
    matched: list[dict]
    scanned: int
    unknown_dates: int
    templates: _Templates
    scan: Scan | None
    warnings: list[str]
    ledger_error: str | None


def _scan_with_ledger(session, data_dir, site_cache, origin, progress, *, start=None, end=None, cutoff=None):
    templates = _Templates(site_cache, origin)
    ledger_error = None
    ledger = None

    def remember_error(error):
        nonlocal ledger_error
        if ledger_error is None:
            ledger_error = f"底账没有更新：{error or type(error).__name__}"

    try:
        ledger = Ledger(data_dir, origin)
    except Exception as error:  # 底账不可用时，原有 Excel 导出仍可运行。
        remember_error(error)

    def save_page(records):
        if ledger is None or ledger_error:
            return
        try:
            imported = ledger.import_page(records, templates.load(records))
            state.changed += imported.changed
            state.skipped += imported.skipped
        except Exception as error:
            remember_error(error)

    def finish_scan(ok):
        if ledger is None:
            return None
        full = cutoff is None or state.full
        try:
            return ledger.finish_scan(
                started=state.started, kind="full" if full else "recent",
                cutoff=None if full else cutoff, pages=state.pages, seen=state.seen,
                total=state.total, changed=state.changed, ok=ok and not ledger_error,
                has_deduct_time=state.has_deduct_time if full else 0,
                max_deduction_lag=state.max_deduction_lag if full else 0,
            )
        except Exception as error:
            remember_error(error)
            return None

    for attempt in (1, 2):
        state = _ScanState()
        try:
            matched, scanned, unknown_dates = _scan_once(
                session, start, end, progress, on_page=save_page, cutoff=cutoff, state=state,
            )
        except Exception as error:
            finish_scan(False)
            if isinstance(error, InconsistentPagination) and attempt == 1:
                progress("扣款列表在扫描期间发生变化，正在重新核对一次。")
                continue
            if ledger_error:
                progress(ledger_error)
            raise
        else:
            scan = finish_scan(True)
            break

    warnings = []
    if state.skipped:
        warnings.append(f"底账有 {state.skipped} 条没更新（读不到模板）")
    if ledger_error:
        warnings.append(ledger_error)
    if state.full:
        progress(f"全量扫描统计：含扣款日期 {state.has_deduct_time} 条，"
                 f"筛选日期比创建日期最多晚 {state.max_deduction_lag} 天。")
    return _LedgerScan(matched, scanned, unknown_dates, templates, scan, warnings, ledger_error)


def _scan_context(session, data_dir):
    profile = load_site_profile(data_dir)
    if getattr(session, "origin", None) != profile.srm_origin:
        raise ExportError("当前 SRM 会话与站点配置不一致，请重新登录后重试。")
    cache_key = json.dumps([profile.srm_origin, profile.complaint_origin], ensure_ascii=False)
    site_cache = data_dir / "site_cache" / hashlib.sha256(cache_key.encode("utf-8")).hexdigest()
    return profile, site_cache


def refresh_ledger(session, data_dir: Path, *, kind: str, today: date | None = None,
                   progress=lambda _message: None) -> tuple[Scan, tuple[str, ...]]:
    """Refresh the local ledger without composing an Excel export."""
    if kind not in ("full", "recent"):
        raise ValueError("无效的底账刷新方式。")
    data_dir = Path(data_dir)
    profile, site_cache = _scan_context(session, data_dir)
    cutoff = (today or date.today()) - timedelta(days=24) if kind == "recent" else None
    progress("开始全量核对 SRM 底账。" if cutoff is None else "开始刷新最近 14 天的底账，另向前核对 10 天。")
    result = _scan_with_ledger(session, data_dir, site_cache, profile.srm_origin, progress, cutoff=cutoff)
    if result.ledger_error or result.scan is None:
        raise ExportError(result.ledger_error or "无法记录底账刷新结果。")
    progress(f"已核对 {result.scanned} 条 SRM 记录，底账新增或更新 {result.scan.changed} 行。")
    return result.scan, tuple(result.warnings)


def export_reports(session, start: date, end: date, output_dir: Path, data_dir: Path, *,
                   deduct: bool = True, complaints: bool = True, progress=lambda _message: None):
    """Export every authorized record matching the inclusive SRM deduction-date range."""
    if start > end:
        raise ExportError("开始日期不能晚于结束日期。")
    if not (deduct or complaints):
        raise ExportError("请至少选择一份报表。")
    output_dir, data_dir = Path(output_dir), Path(data_dir)
    profile, site_cache = _scan_context(session, data_dir)
    try:
        output_dir.mkdir(parents=True, exist_ok=True)
        data_dir.mkdir(parents=True, exist_ok=True)
    except OSError:
        raise ExportError("无法创建报表目录或程序数据目录，请检查目录权限。") from None

    progress("开始读取 SRM 扣款列表并按日期筛选。")
    scan = _scan_with_ledger(session, data_dir, site_cache, profile.srm_origin, progress, start=start, end=end)
    records, scanned, unknown_dates = scan.matched, scan.scanned, scan.unknown_dates

    progress(f"已核对 {scanned} 条 SRM 记录，所选日期命中 {len(records)} 条。")
    warnings = scan.warnings
    if unknown_dates:
        warnings.append(f"有 {unknown_dates} 条 SRM 记录的扣款和创建日期都无效，未能归入任何日期。")
    complaint_template_ids = set(profile.complaint_template_ids)
    complaint_records = [record for record in records
                         if str(record.get("templateNumber")) in complaint_template_ids
                         or str(record.get("templateName", "")).startswith("消费者索赔")]
    detail_data = {}
    try:
        if complaints and not profile.complaint_origin:
            warnings.append("未配置客诉门户，客诉账单仅包含 SRM 可取得的字段。")
        elif complaints and complaint_records:
            progress(f"正在获取 {len(complaint_records)} 条客诉扣款相应的详情。")
            detail_data, unavailable = _get_complaint_details(
                complaint_records, site_cache, profile.complaint_origin, progress,
            )
            if unavailable:
                warnings.append("客诉详情服务暂不可用或限流，本次保留可用详情。")
            missing_count = len(complaint_records) - len(detail_data)
            if missing_count:
                warnings.append(f"有 {missing_count} 条客诉无法取得详情，已导出其 SRM 扣款字段。")
            warnings.append("客诉详情未提供的字段留空，详见客诉账单的「抓取说明」。")
    except (OSError, sqlite3.Error, ValueError):
        raise ExportError("无法读取客诉详情缓存，请检查程序数据目录及磁盘空间。") from None

    label = f"{start.isoformat()}_{end.isoformat()}"
    files = []
    deduct_count = 0
    try:
        with TemporaryDirectory(prefix="报表导出_", dir=output_dir) as temporary:
            staging = Path(temporary)
            reports = []
            if deduct:
                progress("正在生成扣款明细 Excel。")
                name = f"扣款明细_{label}.xlsx"
                loaded = scan.templates.load(records)
                templates, exported_deductions = {}, []
                for record in records:
                    key = wb_fetch.template_key(record)
                    if key in loaded:
                        exported_deductions.append(record)
                        if key not in templates:
                            templates[key] = {**loaded[key], "templateNameHint": record.get("templateName") or key[0]}
                deduct_count = len(exported_deductions)
                skipped = len(records) - deduct_count
                if skipped:
                    warnings.append(f"扣款明细有 {skipped} 条未导出（读不到模板）")
                wb_fetch.build_excel(exported_deductions, templates, staging / name, {
                    "fetched_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "start": start.isoformat(),
                    "end": end.isoformat(),
                    "date_field": "要求扣款日期，缺失时按创建日期",
                    "scanned": scanned,
                    "matched": deduct_count,
                })
                reports.append(name)
            if complaints:
                progress("正在生成客诉账单 Excel。")
                name = f"客诉账单_{label}.xlsx"
                wb_fetch_bill.build_excel(
                    complaint_records, detail_data, staging / name, start, end,
                    portal_configured=bool(profile.complaint_origin),
                )
                reports.append(name)
            for name in reports:
                target = output_dir / name
                (staging / name).replace(target)
                files.append(target)
    except OSError:
        completed = f"已更新 {len(files)} 份报表。" if files else ""
        raise ExportError(f"{completed}写入报表失败，请关闭已打开的同名 Excel，并检查目录权限与磁盘空间后重试。") from None

    return ExportResult(tuple(files), tuple(warnings), deduct_count,
                        len(complaint_records) if complaints else 0)
