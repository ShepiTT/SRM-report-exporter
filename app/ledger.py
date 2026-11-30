"""本机扣款底账，桌面程序和 MCP 通过短事务共用。"""

from __future__ import annotations

import hashlib
import sqlite3
import time
from contextlib import contextmanager
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from threading import Lock

import wb_fetch
from summary_report import BASE_FIELDS, DETAIL_FIELDS, SummaryError, _source_columns, _source_row, find_sources, load_source


SCHEMA_VERSION = 1
_TIMEOUT = 30
_RECORD_COLUMNS = tuple(key for _, key in BASE_FIELDS)
_DETAIL_COLUMNS = tuple(key for _, key in DETAIL_FIELDS)
_SCAN_COLUMNS = ("started", "finished", "kind", "cutoff", "pages", "seen", "total", "changed", "ok",
                 "has_deduct_time", "max_deduction_lag")
_SCHEMA = """
CREATE TABLE IF NOT EXISTS records (
    id TEXT PRIMARY KEY, template TEXT NOT NULL, org TEXT NOT NULL, store TEXT NOT NULL,
    item TEXT NOT NULL, due REAL NOT NULL, amount REAL NOT NULL, confirm_by TEXT NOT NULL,
    status TEXT NOT NULL, created TEXT NOT NULL, modified TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS details (
    id TEXT PRIMARY KEY, status TEXT NOT NULL, modified TEXT NOT NULL, claim TEXT NOT NULL,
    modifier TEXT NOT NULL, found TEXT NOT NULL, note TEXT NOT NULL, brand TEXT NOT NULL,
    unload_note TEXT NOT NULL, material TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS files (
    name TEXT PRIMARY KEY, size INTEGER NOT NULL, mtime_ns INTEGER NOT NULL, rows INTEGER NOT NULL,
    range TEXT NOT NULL, fetched TEXT NOT NULL, imported TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS scans (
    id INTEGER PRIMARY KEY, started TEXT NOT NULL, finished TEXT NOT NULL,
    kind TEXT NOT NULL CHECK (kind IN ('full', 'recent')), cutoff TEXT,
    pages INTEGER NOT NULL, seen INTEGER NOT NULL, total INTEGER, changed INTEGER NOT NULL,
    ok INTEGER NOT NULL CHECK (ok IN (0, 1)), has_deduct_time INTEGER NOT NULL, max_deduction_lag INTEGER NOT NULL
);
CREATE INDEX IF NOT EXISTS scans_latest ON scans(ok, finished DESC, id DESC);
CREATE TABLE IF NOT EXISTS meta (
    id INTEGER PRIMARY KEY CHECK (id = 1), schema_version INTEGER NOT NULL, srm_origin TEXT,
    revision INTEGER NOT NULL
);
"""


def _upsert_sql(table: str, columns: tuple[str, ...]) -> str:
    names = ", ".join(columns)
    values = ", ".join("?" for _ in columns)
    updates = ", ".join(f"{name} = excluded.{name}" for name in columns if name != "id")
    return f"""INSERT INTO {table} ({names}) VALUES ({values})
        ON CONFLICT(id) DO UPDATE SET {updates}
        WHERE (excluded.status = '已确认', excluded.modified) > ({table}.status = '已确认', {table}.modified)"""


_RECORD_UPSERT = _upsert_sql("records", _RECORD_COLUMNS)
_DETAIL_UPSERT = _upsert_sql("details", _DETAIL_COLUMNS)
_FILE_UPSERT = """INSERT INTO files(name, size, mtime_ns, rows, range, fetched, imported) VALUES (?, ?, ?, ?, ?, ?, ?)
    ON CONFLICT(name) DO UPDATE SET size=excluded.size, mtime_ns=excluded.mtime_ns, rows=excluded.rows,
        range=excluded.range, fetched=excluded.fetched, imported=excluded.imported"""
_BASE_COLUMNS = _source_columns(wb_fetch.SUMMARY_HEADERS, BASE_FIELDS)


@dataclass(frozen=True)
class PageImport:
    changed: int
    skipped: int


@dataclass(frozen=True)
class Scan:
    started: str
    finished: str
    kind: str
    cutoff: str | None
    pages: int
    seen: int
    total: int | None
    changed: int
    ok: bool
    has_deduct_time: int
    max_deduction_lag: int


@dataclass(frozen=True)
class LedgerSnapshot:
    records: dict[str, dict]
    details: dict[str, dict]
    sources_meta: list[dict]
    revision: int
    latest_scan: Scan | None
    last_full: Scan | None
    imported_files: int
    as_of: datetime | None


def _parsed_time(value) -> datetime | None:
    if value is None:
        return None
    try:
        timestamp = value if isinstance(value, datetime) else datetime.fromisoformat(str(value))
    except ValueError:
        return None
    return timestamp.astimezone().replace(tzinfo=None) if timestamp.tzinfo else timestamp


def _as_of(files, scan: Scan | None) -> datetime | None:
    candidates = [_parsed_time(item["fetched"]) for item in files]
    if scan:
        candidates.append(_parsed_time(scan.finished))
    return max((item for item in candidates if item is not None), default=None)


def _latest_scan(db, kind: str | None = None, *, successful: bool = True) -> Scan | None:
    row = db.execute(
        f"SELECT {', '.join(_SCAN_COLUMNS)} FROM scans WHERE (? IS NULL OR kind=?) AND (?=0 OR ok=1)"
        " ORDER BY finished DESC, id DESC LIMIT 1",
        (kind, kind, successful),
    ).fetchone()
    return Scan(**{**dict(row), "ok": bool(row["ok"])}) if row else None


def _file_stamp(path: Path) -> tuple[int, int]:
    stat = path.stat()
    return stat.st_size, stat.st_mtime_ns


def _rows_from_page(raw_records, tpl_map) -> tuple[list[list], list[list], int]:
    records, details, skipped = [], [], 0
    converters = {}
    for record in raw_records:
        key = wb_fetch.template_key(record)
        if key not in converters:
            template = tpl_map.get(key)
            fields = template.get("fields") if template else None
            converters[key] = (
                wb_fetch.summary_index(fields), fields,
                _source_columns([wb_fetch.readback_cell(field["label"]) for field in fields], DETAIL_FIELDS),
            ) if fields else None
        converter = converters[key]
        if converter is None:
            skipped += 1
            continue
        index, fields, columns = converter
        cells = [wb_fetch.readback_cell(cell) for cell in wb_fetch.summary_row(record, index)]
        values = _source_row(cells, _BASE_COLUMNS)
        if values:
            records.append(values)
        if columns:
            cells = [wb_fetch.readback_cell(cell) for cell in wb_fetch.detail_row(record, fields)]
            values = _source_row(cells, columns)
            if values:
                details.append(values)
    return records, details, skipped


class Ledger:
    def __init__(self, data_dir: Path, srm_origin: str | None = None):
        self.data_dir = Path(data_dir)
        self.srm_origin = srm_origin or None
        stem = hashlib.sha256(self.srm_origin.encode("utf-8")).hexdigest()[:16] if self.srm_origin else "local"
        self.path = self.data_dir / "ledger" / f"{stem}.sqlite3"
        self._setup_lock = Lock()
        self._ready = False

    @contextmanager
    def _connection(self, *, write: bool = False):
        location = self.path if write else self.path.absolute().as_uri() + "?mode=ro"
        db = sqlite3.connect(location, uri=not write, timeout=_TIMEOUT)
        try:
            db.row_factory = sqlite3.Row
            db.execute(f"PRAGMA busy_timeout = {_TIMEOUT * 1000}")
            with db:
                yield db
        finally:
            db.close()

    def _validate_meta(self, db) -> None:
        row = db.execute("SELECT schema_version, srm_origin FROM meta WHERE id=1").fetchone()
        if row is None or (row["schema_version"], row["srm_origin"]) != (SCHEMA_VERSION, self.srm_origin):
            raise ValueError("底账版本或站点不匹配，请核对底账文件。")

    @contextmanager
    def _read(self):
        if not self.path.is_file():
            yield None
            return
        with self._connection() as db:
            db.execute("BEGIN")
            created = db.execute("SELECT 1 FROM sqlite_schema WHERE type='table' AND name='meta'").fetchone()
            if created is None:
                yield None
                return
            self._validate_meta(db)
            yield db

    def _prepare(self) -> None:
        with self._setup_lock:
            if self._ready and self.path.is_file():
                return
            self.path.parent.mkdir(parents=True, exist_ok=True)
            with self._connection(write=True) as db:
                # 新库同时打开时，切换日志模式可能先于 busy_timeout 返回忙。
                deadline = time.monotonic() + _TIMEOUT
                while True:
                    try:
                        if db.execute("PRAGMA journal_mode=WAL").fetchone()[0] != "wal":
                            raise sqlite3.OperationalError("无法为底账启用 WAL 模式。")
                        break
                    except sqlite3.OperationalError as error:
                        if (getattr(error, "sqlite_errorcode", None) not in (sqlite3.SQLITE_BUSY, sqlite3.SQLITE_LOCKED)
                                or time.monotonic() >= deadline):
                            raise
                        time.sleep(0.05)
                db.executescript("BEGIN IMMEDIATE;\n" + _SCHEMA)
                db.execute("INSERT OR IGNORE INTO meta VALUES (1, ?, ?, 0)", (SCHEMA_VERSION, self.srm_origin))
                self._validate_meta(db)
            self._ready = True

    def _write_rows(self, db, records, details) -> int:
        return db.executemany(_RECORD_UPSERT, records).rowcount + db.executemany(_DETAIL_UPSERT, details).rowcount

    def import_page(self, raw_records, tpl_map) -> PageImport:
        records, details, skipped = _rows_from_page(raw_records, tpl_map)
        if not records and not details:
            return PageImport(0, skipped)
        self._prepare()
        with self._connection(write=True) as db:
            db.execute("BEGIN IMMEDIATE")
            changed = self._write_rows(db, records, details)
            if changed:
                db.execute("UPDATE meta SET revision = revision + 1 WHERE id=1")
        return PageImport(changed, skipped)

    def sync_folder(self, folder: Path, *, progress=lambda _message: None, cache_dir: Path | None = None) -> tuple[str, ...]:
        cache_dir = self.data_dir / "summary_cache" if cache_dir is None else cache_dir
        known = {}
        with self._read() as db:
            if db is not None:
                known = {row["name"]: (row["size"], row["mtime_ns"]) for row in
                         db.execute("SELECT name, size, mtime_ns FROM files")}
        candidates, warnings = [], []
        for path in find_sources(folder):
            try:
                stamp = _file_stamp(path)
            except OSError:
                warnings.append(f"无法读取「{path.name}」，已跳过。")
                continue
            if known.get(path.name) != stamp:
                candidates.append((path, stamp))
        for number, (path, stamp) in enumerate(candidates, 1):
            progress(f"正在读取 {path.name}（{number}/{len(candidates)}）")
            try:
                data, _cache_name = load_source(path, cache_dir)
            except SummaryError as error:
                warnings.append(str(error))
                continue
            except OSError:
                warnings.append(f"无法读取「{path.name}」，已跳过。")
                continue
            self._prepare()
            with self._connection(write=True) as db:
                db.execute("BEGIN IMMEDIATE")
                try:
                    if _file_stamp(path) != stamp:
                        warnings.append(f"「{path.name}」在读取期间有变化，已跳过，下次会重新读取。")
                        continue
                except OSError:
                    warnings.append(f"无法读取「{path.name}」，已跳过。")
                    continue
                existing = db.execute("SELECT size, mtime_ns FROM files WHERE name=?", (path.name,)).fetchone()
                if existing is not None and tuple(existing) == stamp:
                    continue
                self._write_rows(db, data["base"], data["details"])
                info = data["info"]
                db.execute(_FILE_UPSERT, (path.name, *stamp, len(data["base"]), info.get("日期区间", ""),
                                         info.get("抓取时间", ""), datetime.now().isoformat(timespec="seconds")))
                db.execute("UPDATE meta SET revision = revision + 1 WHERE id=1")
        return tuple(warnings)

    def finish_scan(self, *, started, finished=None, kind: str, cutoff=None, pages: int, seen: int,
                    total: int | None, changed: int, ok: bool, has_deduct_time: int = 0,
                    max_deduction_lag: int = 0) -> Scan:
        start = _parsed_time(started)
        end = datetime.now() if finished is None else _parsed_time(finished)
        if start is None or end is None or kind not in ("full", "recent"):
            raise ValueError("扫描记录的时间或方式无效。")
        limit = date.fromisoformat(str(cutoff)[:10]).isoformat() if cutoff is not None else None
        scan = Scan(start.isoformat(), end.isoformat(), kind, limit, pages, seen, total, changed, bool(ok),
                    has_deduct_time, max_deduction_lag)
        self._prepare()
        with self._connection(write=True) as db:
            db.execute(f"INSERT INTO scans ({', '.join(_SCAN_COLUMNS)}) VALUES ({', '.join('?' for _ in _SCAN_COLUMNS)})",
                       tuple(getattr(scan, name) for name in _SCAN_COLUMNS))
            db.execute("UPDATE meta SET revision = revision + 1 WHERE id=1")
        return scan

    def latest_scan(self, kind: str | None = None, *, successful: bool = True) -> Scan | None:
        with self._read() as db:
            return _latest_scan(db, kind, successful=successful) if db is not None else None

    @property
    def revision(self) -> int:
        with self._read() as db:
            return db.execute("SELECT revision FROM meta WHERE id=1").fetchone()[0] if db is not None else 0

    def has_records(self) -> bool:
        with self._read() as db:
            return db is not None and bool(db.execute("SELECT EXISTS(SELECT 1 FROM records)").fetchone()[0])

    def as_of(self) -> datetime | None:
        with self._read() as db:
            return _as_of(db.execute("SELECT fetched FROM files"), _latest_scan(db)) if db is not None else None

    def snapshot(self) -> LedgerSnapshot:
        with self._read() as db:
            if db is None:
                return LedgerSnapshot({}, {}, [], 0, None, None, 0, None)
            records = {row["id"]: dict(row) for row in db.execute("SELECT * FROM records ORDER BY rowid")}
            details = {row["id"]: dict(row) for row in db.execute("SELECT * FROM details ORDER BY rowid")}
            files = [dict(row) for row in db.execute("SELECT name, rows, range, fetched FROM files ORDER BY name")]
            revision = db.execute("SELECT revision FROM meta WHERE id=1").fetchone()[0]
            latest, full = _latest_scan(db), _latest_scan(db, "full")
        sources_meta = list(files)
        if full:
            sources_meta.append({"name": "SRM 全量核对", "rows": full.seen, "range": "", "fetched": full.finished,
                                 "kind": "srm_full"})
            if latest and latest.kind == "recent" and latest.finished >= full.finished:
                sources_meta.append({"name": "SRM 最近刷新", "rows": latest.seen,
                                     "range": f"{latest.cutoff} ~ {latest.finished[:10]}",
                                     "fetched": latest.finished, "kind": "srm_recent"})
        return LedgerSnapshot(records, details, sources_meta, revision, latest, full, len(files), _as_of(files, latest))
