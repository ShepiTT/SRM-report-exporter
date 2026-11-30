"""本机 MCP 协议、桌面确认与后台任务。"""
from __future__ import annotations

import json
import logging
import math
import msvcrt
import re
from collections import deque
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from threading import Event, Lock, Thread
from time import monotonic
from uuid import uuid4

from app_auth import has_credentials, has_session
from app_runtime import (
    APP_DATA, RunBusy, export_message, load_settings, open_run_log, public_error, refresh_kind,
    run_export, run_lock, run_refresh,
)
from ledger import Ledger
from mcp_confirmation import confirm_on_desktop
from mcp_tools import INSTRUCTIONS, TOOLS, ToolError, ToolSet
from run_history import RunRecorder, is_progress, period_label
from site_profile import load_site_profile


VERSIONS = ("2025-11-25", "2025-06-18", "2025-03-26", "2024-11-05")
SERVER_VERSION = "1.0.0"
_TOOL_NAMES = {tool["name"] for tool in TOOLS}
_SHUTDOWN_SECONDS = 900
_SAFE_PROGRESS = {
    "正在连接 SRM…", "开始读取 SRM 扣款列表并按日期筛选。",
    "扣款列表在扫描期间发生变化，正在重新核对一次。",
    "SRM 会话已过期，正在重新登录后重试。",
    "正在生成扣款明细 Excel。", "正在生成客诉账单 Excel。",
    "正在合并去重并计算汇总。",
}
_SAFE_NUMERIC_PROGRESS = re.compile(
    r"正在读取 SRM 第 [0-9]+ 页[，。0-9 条已核对区间命中]*"
    r"|正在核对客诉详情，已核对 [0-9]+/[0-9]+ 条链接。"
    r"|已核对 [0-9]+ 条 SRM 记录，所选日期命中 [0-9]+ 条。"
    r"|正在获取 [0-9]+ 条客诉扣款相应的详情。"
    r"|本次区间 [0-9-]+ 至 [0-9-]+"
)


def _stamp() -> str:
    return datetime.now().isoformat(sep=" ", timespec="seconds")


def _safe_error(error: Exception) -> str:
    message = public_error(error)
    if re.fullmatch(r"读取 SRM 第 [0-9]+ 页失败，请检查网络后重试。", message):
        return message
    if type(error).__module__ in ("builtins", "requests.exceptions") and message == str(error):
        return "操作失败，请检查网络和本机设置后重试。"
    if message == str(error) and type(error).__module__ not in ("app_auth", "site_profile"):
        return "操作失败，请查看本机运行记录或日志。"
    return message


def _log(level: int, message: str, *args, exc_info=False) -> None:
    try:
        logger = open_run_log()
    except OSError:
        logging.getLogger(__name__).log(level, message, *args, exc_info=exc_info)
        return
    try:
        logger.log(level, message, *args, exc_info=exc_info)
    finally:
        for handler in logger.handlers:
            handler.close()


@dataclass
class Job:
    kind: str
    recorder: RunRecorder
    gate: object
    job_id: str = field(default_factory=lambda: uuid4().hex[:12])
    status: str = "waiting_confirmation"
    started: str = field(default_factory=_stamp)
    finished: str | None = None
    progress: deque = field(default_factory=lambda: deque(maxlen=20))
    latest_page: str | None = None
    result: dict | None = None
    worker: Thread | None = None

    def public(self) -> dict:
        return {
            "job_id": self.job_id, "status": self.status, "started": self.started,
            "finished": self.finished, "progress": list(self.progress),
            "latest_page": self.latest_page, "result": self.result,
        }


class Jobs:
    def __init__(self):
        self.lock = Lock()
        self.stopped = Event()
        self.recent: dict[str, Job] = {}
        self.active: Job | None = None

    def start(self, kind, *, settings=None, start=None, end=None) -> dict:
        with self.lock:
            if self.stopped.is_set() or self.active:
                raise ToolError("已有任务在等待确认或正在运行，请稍后再试。")
            settings = settings or load_settings()
            settings.validate()
            if kind == "export" and (
                not isinstance(start, date) or not isinstance(end, date)
                or not start <= end <= date.today() or (end - start).days >= 31
            ):
                raise ToolError("请选择不超过 31 天且截止到今天的有效导出区间。")
            profile = load_site_profile(APP_DATA)
            if not (has_session(APP_DATA) or has_credentials(APP_DATA)):
                raise ToolError("本机没有可用的 SRM 登录，请先在桌面程序登录。")
            try:
                with run_lock():
                    pass
            except RunBusy:
                raise ToolError("桌面程序正在导出，请稍后再试。") from None

            scan_kind = None
            if kind == "refresh":
                last = Ledger(APP_DATA, profile.srm_origin).latest_scan()
                if last:
                    finished = datetime.fromisoformat(last.finished)
                    if datetime.now() - finished < timedelta(minutes=10):
                        raise ToolError(f"刚刷新过（{finished:%H:%M}），请稍后再试。")
                scan_kind = refresh_kind()
                mode = "全量核对（几分钟）" if scan_kind == "full" else "最近 14 天（约 1 分钟）"
                prompt = (
                    f"AI 客户端请求刷新本机底账：\n\n方式：{mode}\n\n"
                    "会使用本机已保存的 SRM 登录，只读取 SRM，不会改动 SRM 上的任何数据。允许吗？"
                )
                title, sub = "AI 刷新底账", mode
            else:
                sheets = "、".join(label for enabled, label in (
                    (settings.deduct, "扣款明细"), (settings.complaints, "客诉账单"),
                ) if enabled)
                prompt = (
                    f"AI 客户端请求导出 SRM 报表：\n\n日期：{start:%Y-%m-%d} 至 {end:%Y-%m-%d}"
                    f"（{(end - start).days + 1} 天）\n报表：{sheets}\n保存到：{settings.output_dir}\n\n"
                    "会使用本机已保存的 SRM 登录，大约需要几分钟。允许吗？"
                )
                title, sub = "AI 导出", period_label(start, end)

            APP_DATA.mkdir(exist_ok=True, parents=True)
            gate = (APP_DATA / "mcp-job.lock").open("a+b")
            try:
                gate.seek(0)
                msvcrt.locking(gate.fileno(), msvcrt.LK_NBLCK, 1)
            except OSError:
                gate.close()
                raise ToolError("已有 AI 任务在等待确认或正在运行，请稍后再试。") from None
            job = Job(kind, RunRecorder(APP_DATA, "mcp", title, sub), gate)
            self.recent[job.job_id] = job
            if len(self.recent) > 50:
                del self.recent[next(iter(self.recent))]
            self.active = job
            job.worker = Thread(
                target=self._run, name=title, daemon=True,
                args=(job, prompt, settings, start, end, profile.srm_origin, scan_kind),
            )
            try:
                job.worker.start()
            except RuntimeError:
                self._finish(job, "failed", "无法启动后台任务。")
                raise
            return job.public()

    def get(self, job_id=None) -> dict:
        with self.lock:
            job = self.recent.get(job_id) if job_id is not None else next(reversed(self.recent.values()), None)
            if job is None:
                raise ToolError("没有找到这项任务。")
            return job.public()

    def _finish(self, job, status, message, **result) -> None:
        if job is not self.active:
            return
        job.status, job.finished = status, _stamp()
        job.result = {"message": message, **result}
        try:
            job.recorder.finish(status == "ok", message)
        finally:
            job.gate.close()
            self.active = None

    def _run(self, job, prompt, settings, start, end, origin, scan_kind):
        def report(text):
            text = str(text)
            job.recorder.add(text)
            with self.lock:
                if is_progress(text):
                    if _SAFE_NUMERIC_PROGRESS.fullmatch(text):
                        job.latest_page = text
                elif text in _SAFE_PROGRESS or _SAFE_NUMERIC_PROGRESS.fullmatch(text):
                    job.progress.append(text)
                elif text.startswith("正在读取 "):
                    job.progress.append("正在读取本机扣款明细。")
                elif text.startswith("已更新汇总报告"):
                    job.progress.append("已更新汇总报告。")

        try:
            decision = confirm_on_desktop(prompt, self.stopped)
            with self.lock:
                if job is not self.active:
                    return
                if self.stopped.is_set() or decision != "yes":
                    message = "已在桌面拒绝" if decision == "no" and not self.stopped.is_set() else "没有确认，已取消"
                    self._finish(job, "refused", message)
                    return
                job.status = "running"

            warnings = []

            def saved(outcome):
                for path in outcome.files:
                    job.recorder.add(f"已保存 {path.name}", "ok")

            if job.kind == "export":
                outcome = run_export(settings, start, end, report, saved=saved, approved_origin=origin)
                message = export_message(outcome)
                result = {"files": [str(path) for path in outcome.files]}
            else:
                outcome = run_refresh(report, approved_origin=origin, approved_kind=scan_kind)
                message = "已刷新本机底账"
                result = {"seen": outcome.scan.seen, "changed": outcome.scan.changed}
                if outcome.summary:
                    message += "，汇总已更新"
            for warning in outcome.warnings:
                job.recorder.add(warning, "warn")
                if str(warning).startswith("底账有 ") and re.fullmatch(r"底账有 [0-9]+ 条没更新（读不到模板）[。]?", warning):
                    warnings.append(warning)
                elif str(warning).startswith("底账没有更新"):
                    warnings.append("底账没有更新，请查看本机日志。")
                elif "报表附有提醒，请查看文件和本机运行记录。" not in warnings:
                    warnings.append("报表附有提醒，请查看文件和本机运行记录。")
            if outcome.summary_error:
                warnings.append("汇总没有更新，请查看本机运行记录。")
            with self.lock:
                self._finish(job, "ok", message, warnings=warnings, **result)
        except Exception as error:
            _log(logging.ERROR, "MCP %s 后台任务失败", job.kind, exc_info=True)
            with self.lock:
                self._finish(job, "failed", _safe_error(error))

    def close(self) -> None:
        with self.lock:
            self.stopped.set()
            job = self.active
            if job and job.status == "waiting_confirmation":
                self._finish(job, "refused", "没有确认，已取消")
                return
        if job and job.worker:
            job.worker.join(_SHUTDOWN_SECONDS)


def _json(value) -> str:
    return json.dumps(value, ensure_ascii=False, separators=(",", ":"), allow_nan=False)


def _error(request_id, code, message) -> dict:
    return {"jsonrpc": "2.0", "id": request_id, "error": {"code": code, "message": message}}


class Server:
    def __init__(self, detail):
        self.jobs = Jobs()
        self.tools = ToolSet(detail, self.jobs)
        self.write_lock = Lock()

    def _tool(self, request_id, params):
        name = params.get("name") if isinstance(params, dict) else None
        if not isinstance(name, str) or name not in _TOOL_NAMES:
            _log(logging.INFO, "MCP 未知工具 参数={} 耗时=0ms 成功=false")
            return _error(request_id, -32602, "没有这个工具。")
        started = monotonic()
        validated = {}
        ok = False
        try:
            arguments = params.get("arguments", {})
            validated = self.tools.validate(name, arguments)
            value = self.tools.call(name, arguments)
            payload = _json(value)
            ok = True
        except ToolError as error:
            payload = str(error)
        except Exception as error:
            _log(logging.ERROR, "MCP %s 内部异常", name, exc_info=True)
            payload = _safe_error(error)
        finally:
            _log(logging.INFO, "MCP %s 参数=%s 耗时=%dms 成功=%s", name, _json(validated),
                 round((monotonic() - started) * 1000), "true" if ok else "false")
        return {"jsonrpc": "2.0", "id": request_id, "result": {
            "content": [{"type": "text", "text": payload}], "isError": not ok,
        }}

    def _request(self, request):
        if not isinstance(request, dict) or request.get("jsonrpc") != "2.0" or not isinstance(request.get("method"), str):
            return _error(None, -32600, "无效的 JSON-RPC 请求。")
        if "id" not in request:
            return None
        request_id = request["id"]
        if (request_id is not None and type(request_id) not in (str, int, float)
                or isinstance(request_id, float) and not math.isfinite(request_id)):
            return _error(None, -32600, "无效的请求编号。")
        method, params = request["method"], request.get("params", {})
        if method == "initialize":
            version = params.get("protocolVersion") if isinstance(params, dict) else None
            result = {
                "protocolVersion": version if version in VERSIONS else "2025-06-18",
                "capabilities": {"tools": {"listChanged": False}},
                "serverInfo": {"name": "srm-report-exporter", "version": SERVER_VERSION},
                "instructions": INSTRUCTIONS,
            }
        elif method == "ping":
            result = {}
        elif method == "tools/list":
            result = {"tools": TOOLS}
        elif method == "tools/call":
            return self._tool(request_id, params)
        else:
            return _error(request_id, -32601, "没有这个方法。")
        return {"jsonrpc": "2.0", "id": request_id, "result": result}

    def serve(self, source, sink):
        try:
            for line in source:
                try:
                    def reject_constant(value):
                        raise ValueError(value)

                    request = json.loads(line.decode("utf-8"), parse_constant=reject_constant)
                except (UnicodeError, ValueError, RecursionError):
                    response = _error(None, -32700, "无法解析 JSON。")
                else:
                    if isinstance(request, list):
                        response = [answer for entry in request if (answer := self._request(entry)) is not None]
                        if not request:
                            response = _error(None, -32600, "批量请求不能为空。")
                    else:
                        response = self._request(request)
                if response is not None and response != []:
                    with self.write_lock:
                        sink.write((_json(response) + "\n").encode("utf-8", "backslashreplace"))
                        sink.flush()
        except (BrokenPipeError, KeyboardInterrupt):
            pass
        finally:
            self.jobs.close()
            self.tools.close()
