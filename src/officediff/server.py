"""本机 HTTP 服务：为 Word / Excel / PowerPoint / WPS 任务窗格加载项提供对比与自动跟踪接口。

纯标准库（http.server + ssl），零第三方依赖：

- `GET /`、`GET /taskpane.html`   任务窗格页面（也可直接用浏览器打开）
- `POST /api/diff`                 multipart 上传两份文件，返回统计 + 报告地址
- `GET /report/<token>`            并排 HTML 报告（?only=1 只看差异，?download=1 下载，?format=json）
- `POST /api/track/check`          自动检查当前文档：首次自动记录基线 v1；内容变化时返回 vN→当前 的差异
- `POST /api/track/commit`         把当前文档记录为新版本（内容与基线相同则不入库）
- `POST /api/track/compare`        对比历史版本（vA↔vB 或 vA↔当前文档）
- `GET /api/track/history`         版本列表（?doc_key=...）
- `POST /api/track/forget`         清空某个文档的跟踪记录
- `GET /api/info`、`GET /healthz`  健康检查
- `GET /assets/<name>`             加载项图标

文件只在本机浏览器 / Office 与 127.0.0.1 之间传输，报告只在内存里保留最近 `keep` 份；
版本快照按 sha256 内容寻址存到本地历史目录（相同内容只存一份），同一时刻只执行一个对比任务。
"""
from __future__ import annotations

import json
import os
import re
import secrets
import shutil
import ssl
import subprocess
import sys
import threading
import traceback
from collections import OrderedDict
from html import escape
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, unquote, urlparse

from . import __version__
from .history import History, HistoryError
from .models import Report
from .render_html import iter_html

__all__ = [
    "App", "ClientError", "MAX_BYTES", "ensure_selfsigned", "export_addin",
    "make_server", "parse_multipart",
]

MAX_BYTES = 50 * 1024 * 1024
_KINDS = {".docx": "docx", ".pptx": "pptx", ".xlsx": "xlsx"}
_ADDIN_DIR = Path(__file__).resolve().parent / "addin"
_TOKEN_RE = re.compile(r"^[A-Za-z0-9_-]{4,32}$")
_ASSET_RE = re.compile(r"^[A-Za-z0-9_.-]+$")
_LOOPBACK_HOSTS = {"localhost", "127.0.0.1", "::1"}


class ClientError(Exception):
    """Client-facing error with an HTTP status."""

    def __init__(self, message: str, status: int = 400):
        super().__init__(message)
        self.message = message
        self.status = status


def _kind_from_name(name: str) -> str:
    return _KINDS.get(Path(name).suffix.lower(), "")


def _clean_name(raw: str | None, default: str) -> str:
    name = (raw or "").replace("\\", "/").rsplit("/", 1)[-1].strip()
    return name or default


def _text_field(fields: dict, name: str) -> str:
    item = fields.get(name)
    if not item:
        return ""
    return item[1].decode("utf-8", "replace").strip()


def _validate_key(key: str) -> str:
    if not key or len(key) > 2048:
        raise ClientError("缺少或无效的 doc_key")
    if any(ord(ch) < 32 for ch in key):
        raise ClientError("doc_key 含非法字符")
    return key


def _check_size(app: "App", *blobs: bytes) -> None:
    for blob in blobs:
        if len(blob) > app.max_bytes:
            raise ClientError(f"文件过大：单文件上限 {app.max_bytes // (1024 * 1024)} MB", 413)


def _stats_payload(report: Report) -> dict:
    st = report.stats
    return {"changed": st.changed, "added": st.added, "removed": st.removed,
            "unchanged": st.unchanged, "diff_count": st.diff_count}


def _public_versions(meta: dict) -> list[dict]:
    return [
        {"v": int(entry["v"]), "created_at": entry.get("created_at", ""),
         "size": int(entry.get("size", 0)), "hash": str(entry.get("hash", ""))[:10]}
        for entry in meta.get("versions", [])
    ]


def parse_multipart(content_type: str, body: bytes) -> dict[str, tuple[str | None, bytes]]:
    """Minimal multipart/form-data parser (stdlib only).

    Returns ``field name -> (filename or None, payload)``. Good enough for the
    FormData uploads the task pane sends.
    """
    ctype, _, params = content_type.partition(";")
    if ctype.strip().lower() != "multipart/form-data":
        raise ValueError("请求需为 multipart/form-data")
    boundary = ""
    for part in params.split(";"):
        key, _, value = part.strip().partition("=")
        if key.strip().lower() == "boundary":
            boundary = value.strip().strip('"')
    if not boundary:
        raise ValueError("multipart 请求缺少 boundary")
    delim = b"--" + boundary.encode("latin-1")
    pos = body.find(delim)
    if pos < 0:
        raise ValueError("multipart 请求缺少 boundary 分隔符")
    pos += len(delim)
    fields: dict[str, tuple[str | None, bytes]] = {}
    while pos < len(body):
        if body.startswith(b"--", pos):
            break
        if body.startswith(b"\r\n", pos):
            pos += 2
        elif body.startswith(b"\n", pos):
            pos += 1
        head_end = body.find(b"\r\n\r\n", pos)
        sep_len = 4
        if head_end < 0:
            head_end = body.find(b"\n\n", pos)
            sep_len = 2
        if head_end < 0:
            raise ValueError("multipart 请求头不完整")
        raw_headers = body[pos:head_end].decode("utf-8", "replace")
        data_start = head_end + sep_len
        next_delim = body.find(b"\r\n" + delim, data_start)
        skip = 2
        if next_delim < 0:
            next_delim = body.find(b"\n" + delim, data_start)
            skip = 1
        if next_delim < 0:
            data = body[data_start:]
            pos = len(body)
        else:
            data = body[data_start:next_delim]
            pos = next_delim + skip + len(delim)
        name = None
        filename = None
        for line in raw_headers.splitlines():
            if not line.lower().startswith("content-disposition:"):
                continue
            for seg in line.split(";")[1:]:
                key, _, value = seg.strip().partition("=")
                value = value.strip().strip('"')
                if key.strip().lower() == "name":
                    name = unquote(value)
                elif key.strip().lower() == "filename":
                    filename = unquote(value)
        if name:
            fields[name] = (filename, data)
    return fields


class App:
    """Holds the report LRU cache, runs comparisons (one at a time) and tracks versions."""

    def __init__(self, keep: int = 6, max_bytes: int = MAX_BYTES, quiet: bool = True,
                 history: History | None = None):
        self.keep = max(1, int(keep))
        self.max_bytes = max(1024, int(max_bytes))
        self.quiet = quiet
        self.history = history
        self.host = "127.0.0.1"
        self.allow_any_host = False
        self.tls = False
        self._reports: "OrderedDict[str, Report]" = OrderedDict()
        self._track_last: "OrderedDict[tuple[str, int, str], str]" = OrderedDict()
        self._lock = threading.Lock()
        self._work_lock = threading.Lock()
        self._pane_html: str | None = None

    # -- report cache -----------------------------------------------------
    def store(self, report: Report) -> str:
        token = secrets.token_urlsafe(9)
        with self._lock:
            self._reports[token] = report
            self._reports.move_to_end(token)
            while len(self._reports) > self.keep:
                self._reports.popitem(last=False)
        return token

    def get(self, token: str) -> Report | None:
        with self._lock:
            report = self._reports.get(token)
            if report is not None:
                self._reports.move_to_end(token)
            return report

    # -- comparison -------------------------------------------------------
    def _diff(self, kind: str, old_bytes: bytes, new_bytes: bytes, *,
              old_name: str | None = None, new_name: str | None = None) -> Report:
        from . import diff_bytes

        try:
            return diff_bytes(kind, old_bytes, new_bytes,
                              old_name=old_name, new_name=new_name)
        except Exception as exc:  # noqa: BLE001 - surface parser errors as a readable message
            text = str(exc).strip() or exc.__class__.__name__
            raise ClientError(f"无法解析文件：{text}") from exc

    def compare(self, kind: str, old_bytes: bytes, new_bytes: bytes, *,
                old_name: str | None = None, new_name: str | None = None) -> tuple[str, Report]:
        with self._work_lock:
            report = self._diff(kind, old_bytes, new_bytes,
                                old_name=old_name, new_name=new_name)
            token = self.store(report)
        return token, report

    # -- tracking ---------------------------------------------------------
    def _require_history(self) -> History:
        if self.history is None:
            raise ClientError("未启用文档跟踪：启动服务时需配置历史目录（officediff serve --data-dir ...）", 503)
        return self.history

    @staticmethod
    def _validate_document(kind: str, data: bytes) -> None:
        """Parse once before accepting a new baseline, so a corrupt upload is never stored."""
        from io import BytesIO

        try:
            if kind == "docx":
                from .docx_diff import extract_docx
                extract_docx(BytesIO(data))
            elif kind == "pptx":
                from .pptx_diff import extract_slides
                extract_slides(BytesIO(data))
            else:
                from .xlsx_diff import extract_sheets
                extract_sheets(BytesIO(data))
        except Exception as exc:  # noqa: BLE001
            text = str(exc).strip() or exc.__class__.__name__
            raise ClientError(f"无法解析文件：{text}") from exc

    @staticmethod
    def _track_kind(name: str, stored: str | None) -> str:
        kind = _kind_from_name(name)
        if kind == "":
            raise ClientError("仅支持 .docx / .pptx / .xlsx 文件")
        if stored is not None and kind != stored:
            raise ClientError(f"文档类型不一致：跟踪记录是 {stored}，上传的是 {kind}（{name}）")
        return stored or kind

    def _track_payload(self, meta: dict, *, created: bool = False, changed: bool = False,
                       token: str | None = None, report: Report | None = None,
                       version: int | None = None) -> dict:
        payload = {
            "ok": True,
            "doc_id": meta["doc_id"],
            "name": meta["name"],
            "kind": meta["kind"],
            "head": int(meta["versions"][-1]["v"]),
            "versions": _public_versions(meta),
            "created": bool(created),
            "changed": bool(changed),
        }
        if version is not None:
            payload["version"] = int(version)
        if changed and token is not None and report is not None:
            payload["stats"] = _stats_payload(report)
            payload["old_name"] = report.old_name
            payload["new_name"] = report.new_name
            payload["report_url"] = f"/report/{token}"
            payload["download_url"] = f"/report/{token}?download=1"
        return payload

    def track_check(self, key: str, name: str, data: bytes) -> dict:
        key = _validate_key(key)
        name = _clean_name(name, "当前文档.docx")
        hist = self._require_history()
        with self._work_lock:
            meta = hist.get_by_key(key)
            if meta is None:
                kind = self._track_kind(name, None)
                self._validate_document(kind, data)
                meta, _ = hist.create(key, name, kind, data)
                return self._track_payload(meta, created=True, changed=False)
            kind = self._track_kind(name, meta["kind"])
            head = meta["versions"][-1]
            digest = History.digest(data)
            if digest == head["hash"]:
                return self._track_payload(meta, created=False, changed=False)
            cache_key = (meta["doc_id"], int(head["v"]), digest)
            cached_token = self._track_last.get(cache_key)
            if cached_token:
                cached_report = self.get(cached_token)
                if cached_report is not None:
                    self._track_last.move_to_end(cache_key)
                    return self._track_payload(meta, created=False, changed=True,
                                               token=cached_token, report=cached_report)
            report = self._diff(kind, hist.read_blob(head["hash"]), data,
                                old_name=f"v{head['v']} · {meta['name']}",
                                new_name=f"当前文档 · {name}")
            token = self.store(report)
            self._track_last[cache_key] = token
            while len(self._track_last) > 32:
                self._track_last.popitem(last=False)
            return self._track_payload(meta, created=False, changed=True,
                                       token=token, report=report)

    def track_commit(self, key: str, name: str, data: bytes) -> dict:
        key = _validate_key(key)
        name = _clean_name(name, "当前文档.docx")
        hist = self._require_history()
        with self._work_lock:
            meta = hist.get_by_key(key)
            if meta is None:
                kind = self._track_kind(name, None)
                self._validate_document(kind, data)
                new_meta, _ = hist.create(key, name, kind, data)
                return self._track_payload(new_meta, created=True, changed=False)
            kind = self._track_kind(name, meta["kind"])
            head = meta["versions"][-1]
            if History.digest(data) == head["hash"]:
                return self._track_payload(meta, created=False, changed=False)
            prev_bytes = hist.read_blob(head["hash"])
            new_meta, previous, created = hist.commit(key, meta["name"], kind, data)
            if previous is None:
                return self._track_payload(new_meta, created=created, changed=False)
            new_version = int(new_meta["versions"][-1]["v"])
            report = self._diff(kind, prev_bytes, data,
                                old_name=f"v{previous['v']} · {new_meta['name']}",
                                new_name=f"v{new_version} · {new_meta['name']}")
            token = self.store(report)
            return self._track_payload(new_meta, created=False, changed=True,
                                       token=token, report=report, version=new_version)

    def track_compare(self, key: str, old_v: int, new_v: int | None = None,
                      data: bytes | None = None) -> dict:
        key = _validate_key(key)
        if old_v < 1:
            raise ClientError("无效的版本号")
        hist = self._require_history()
        with self._work_lock:
            meta = hist.get_by_key(key)
            if meta is None:
                raise ClientError("该文档还没有跟踪记录")
            old_entry = hist.version(meta, old_v)
            old_bytes = hist.read_blob(old_entry["hash"])
            old_name = f"v{old_v} · {meta['name']}"
            if data is not None:
                new_bytes = data
                new_label = "当前文档"
                new_name = f"当前文档 · {meta['name']}"
            else:
                if new_v is None:
                    new_v = int(meta["versions"][-1]["v"])
                if new_v == old_v:
                    raise ClientError("选择的两个版本相同，无需对比")
                new_entry = hist.version(meta, new_v)
                new_bytes = hist.read_blob(new_entry["hash"])
                new_label = f"v{new_v}"
                new_name = f"v{new_v} · {meta['name']}"
            report = self._diff(meta["kind"], old_bytes, new_bytes,
                                old_name=old_name, new_name=new_name)
            token = self.store(report)
            return {
                "ok": True, "kind": meta["kind"], "doc_id": meta["doc_id"],
                "old_label": f"v{old_v}", "new_label": new_label,
                "old_name": report.old_name, "new_name": report.new_name,
                "stats": _stats_payload(report),
                "report_url": f"/report/{token}",
                "download_url": f"/report/{token}?download=1",
            }

    def track_history(self, key: str) -> dict:
        key = _validate_key(key)
        hist = self._require_history()
        meta = hist.get_by_key(key)
        if meta is None:
            return {"ok": True, "exists": False, "versions": []}
        payload = self._track_payload(meta)
        payload["exists"] = True
        return payload

    def track_forget(self, key: str) -> dict:
        key = _validate_key(key)
        hist = self._require_history()
        return {"ok": True, "removed": hist.forget(key)}

    # -- static files -----------------------------------------------------
    def pane_html(self) -> str | None:
        if self._pane_html is None:
            page = _ADDIN_DIR / "taskpane.html"
            if not page.is_file():
                return None
            self._pane_html = page.read_text(encoding="utf-8")
        return self._pane_html

    @property
    def assets_dir(self) -> Path:
        return _ADDIN_DIR / "assets"


def _handler_for(app: App):
    class Handler(BaseHTTPRequestHandler):
        server_version = f"officediff/{__version__}"
        sys_version = ""

        # -- plumbing ------------------------------------------------------
        def log_message(self, fmt: str, *args) -> None:  # noqa: N802 (stdlib name)
            if not app.quiet:
                sys.stderr.write("[%s] %s\n" % (self.log_date_time_string(), fmt % args))

        def _send(self, status: int, body, ctype: str, extra: dict[str, str] | None = None) -> None:
            if isinstance(body, str):
                body = body.encode("utf-8")
            self.send_response(status)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("X-Content-Type-Options", "nosniff")
            self.send_header("Referrer-Policy", "no-referrer")
            for key, value in (extra or {}).items():
                self.send_header(key, value)
            self.end_headers()
            try:
                self.wfile.write(body)
            except (BrokenPipeError, ConnectionResetError):
                pass

        def _json(self, status: int, payload: dict) -> None:
            self._send(status, json.dumps(payload, ensure_ascii=False),
                       "application/json; charset=utf-8", {"Cache-Control": "no-store"})

        def _error_json(self, status: int, message: str) -> None:
            self._json(status, {"ok": False, "error": message})

        def _html_error(self, status: int, message: str) -> None:
            page = (
                '<!doctype html>\n<html lang="zh-CN"><head><meta charset="utf-8">'
                '<meta name="viewport" content="width=device-width, initial-scale=1">'
                "<title>officediff</title><style>"
                "body{margin:0;min-height:100vh;display:grid;place-items:center;background:#f6f8fa;"
                "color:#1f2328;font-family:-apple-system,'Segoe UI','Microsoft YaHei',sans-serif}"
                ".box{max-width:420px;padding:26px 30px;background:#fff;border:1px solid #d8dee4;"
                "border-radius:12px;text-align:center}.brand{font-weight:700;font-size:16px;margin-bottom:8px}"
                "p{margin:0;color:#656d76;font-size:14px;line-height:1.65}</style></head><body>"
                f'<div class="box"><div class="brand">⇄ officediff</div><p>{escape(message)}</p></div>'
                "</body></html>"
            )
            self._send(status, page, "text/html; charset=utf-8", {"Cache-Control": "no-store"})

        def _host_ok(self) -> bool:
            if app.allow_any_host:
                return True
            host = (self.headers.get("Host") or "").strip()
            if not host:
                return True
            name = (urlparse("//" + host).hostname or "").lower()
            return name in _LOOPBACK_HOSTS or name == app.host.lower()

        def _origin_ok(self) -> bool:
            origin = self.headers.get("Origin")
            if not origin:
                return True
            try:
                parts = urlparse(origin)
            except ValueError:
                return False
            if parts.scheme not in ("http", "https"):
                return False
            name = (parts.hostname or "").lower()
            return name in _LOOPBACK_HOSTS or name == app.host.lower()

        # -- assets / pages ------------------------------------------------
        def _serve_pane(self) -> None:
            html = app.pane_html()
            if html is None:
                return self._error_json(500, "找不到任务窗格页面（addin/taskpane.html）")
            self._send(200, html, "text/html; charset=utf-8", {"Cache-Control": "no-cache"})

        def _serve_asset(self, name: str) -> None:
            if not name or not _ASSET_RE.fullmatch(name) or name in (".", ".."):
                return self._error_json(404, "未找到该资源")
            base = app.assets_dir.resolve()
            path = (base / name).resolve()
            if path.parent != base or not path.is_file():
                return self._error_json(404, "未找到该资源")
            ctype = {
                ".png": "image/png",
                ".svg": "image/svg+xml",
                ".ico": "image/x-icon",
            }.get(path.suffix.lower(), "application/octet-stream")
            self._send(200, path.read_bytes(), ctype, {"Cache-Control": "public, max-age=86400"})

        # -- reports -------------------------------------------------------
        def _serve_report(self, token: str, qs: dict[str, list[str]]) -> None:
            if not _TOKEN_RE.fullmatch(token):
                return self._html_error(404, "报告不存在")
            report = app.get(token)
            if report is None:
                return self._html_error(404, "报告已过期：服务重启或超出保留数量，请重新对比。")
            if qs.get("format", [""])[0] == "json":
                return self._json(200, report.to_dict())
            only = qs.get("only", ["0"])[0] in ("1", "true", "yes")
            download = qs.get("download", ["0"])[0] in ("1", "true", "yes")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("X-Content-Type-Options", "nosniff")
            self.send_header("Cache-Control", "no-store")
            if download:
                stem = f"officediff-{report.old_name[:40]}-vs-{report.new_name[:40]}.html"
                encoded = quote(stem, safe="")
                self.send_header(
                    "Content-Disposition",
                    "attachment; filename=\"officediff-report.html\"; "
                    f"filename*=UTF-8''{encoded}",
                )
            self.end_headers()
            try:
                for chunk in iter_html(report, include_unchanged=not only):
                    self.wfile.write(chunk.encode("utf-8"))
            except (BrokenPipeError, ConnectionResetError):
                pass

        # -- routes --------------------------------------------------------
        def do_GET(self) -> None:  # noqa: N802
            parsed = urlparse(self.path)
            path, qs = parsed.path, parse_qs(parsed.query)
            if not self._host_ok():
                return self._error_json(403, "Host 不受信任：本机服务仅允许 localhost / 127.0.0.1 访问")
            if path in ("/", "/index.html", "/taskpane.html"):
                return self._serve_pane()
            if path == "/favicon.ico":
                return self._serve_asset("icon-32.png")
            if path.startswith("/assets/"):
                return self._serve_asset(path[len("/assets/"):])
            if path == "/api/info":
                payload = {
                    "ok": True, "name": "officediff", "version": __version__,
                    "max_bytes": app.max_bytes, "keep": app.keep,
                    "hosts": ["docx", "pptx", "xlsx"], "tls": app.tls,
                    "tracking": app.history is not None,
                }
                if app.history is not None:
                    payload["history"] = {
                        "keep_versions": app.history.keep_versions,
                        "max_bytes": app.history.max_total_bytes,
                    }
                return self._json(200, payload)
            if path == "/healthz":
                return self._send(200, "ok\n", "text/plain; charset=utf-8")
            if path.startswith("/report/"):
                return self._serve_report(unquote(path[len("/report/"):]), qs)
            if path == "/api/track/history":
                try:
                    return self._json(200, app.track_history(qs.get("doc_key", [""])[0]))
                except ClientError as exc:
                    return self._error_json(exc.status, exc.message)
                except HistoryError as exc:
                    return self._error_json(400, str(exc))
            if path in ("/api/diff",) or path.startswith("/api/track/"):
                return self._error_json(405, "请使用 POST 提交请求")
            return self._error_json(404, "未找到该地址")

        # -- POST helpers --------------------------------------------------
        def _read_form(self) -> dict | None:
            ctype = self.headers.get("Content-Type", "")
            if not ctype.lower().startswith("multipart/form-data"):
                self._error_json(400, "请求需为 multipart/form-data")
                return None
            try:
                length = int(self.headers.get("Content-Length", ""))
            except ValueError:
                self._error_json(411, "缺少 Content-Length")
                return None
            limit = 2 * app.max_bytes + 1024 * 1024
            if length < 0 or length > limit:
                self.close_connection = True
                self._error_json(413, f"请求过大：单文件上限 {app.max_bytes // (1024 * 1024)} MB")
                return None
            body = self.rfile.read(length)
            if len(body) < length:
                self._error_json(400, "上传中断，请重试")
                return None
            try:
                return parse_multipart(ctype, body)
            except ValueError as exc:
                self._error_json(400, str(exc))
                return None

        def _post_diff(self, fields: dict) -> dict:
            old_field, new_field = fields.get("old"), fields.get("new")
            if not old_field or not new_field or not old_field[1] or not new_field[1]:
                raise ClientError("缺少文件：需要 old（旧版本）与 new（新版本）两个文件")
            old_name = _clean_name(old_field[0], "旧版本")
            new_name = _clean_name(new_field[0], "新版本")
            old_bytes, new_bytes = old_field[1], new_field[1]
            _check_size(app, old_bytes, new_bytes)
            kind_old, kind_new = _kind_from_name(old_name), _kind_from_name(new_name)
            kind = kind_old or kind_new
            if not kind:
                raise ClientError("仅支持 .docx / .pptx / .xlsx 文件")
            if kind_old and kind_new and kind_old != kind_new:
                raise ClientError(
                    f"两个文件类型不同：{old_name} 与 {new_name}（需同为 .docx / .pptx / .xlsx 中的一种）")
            token, report = app.compare(kind, old_bytes, new_bytes,
                                        old_name=old_name, new_name=new_name)
            return {
                "ok": True, "token": token, "kind": report.kind,
                "old_name": report.old_name, "new_name": report.new_name,
                "stats": _stats_payload(report),
                "report_url": f"/report/{token}",
                "download_url": f"/report/{token}?download=1",
            }

        def _track_upload(self, fields: dict):
            key = _validate_key(_text_field(fields, "doc_key"))
            doc = fields.get("doc")
            if not doc or not doc[1]:
                raise ClientError("缺少文件：需要 doc（当前文档）")
            name = _clean_name(doc[0], "当前文档.docx")
            _check_size(app, doc[1])
            return key, name, doc[1]

        def _post_track_check(self, fields: dict) -> dict:
            key, name, data = self._track_upload(fields)
            return app.track_check(key, name, data)

        def _post_track_commit(self, fields: dict) -> dict:
            key, name, data = self._track_upload(fields)
            return app.track_commit(key, name, data)

        def _post_track_compare(self, fields: dict) -> dict:
            key = _validate_key(_text_field(fields, "doc_key"))
            try:
                old_v = int(_text_field(fields, "old"))
            except ValueError:
                raise ClientError("缺少或无效的版本号 old") from None
            raw_new = _text_field(fields, "new")
            new_v = None
            if raw_new:
                try:
                    new_v = int(raw_new)
                except ValueError:
                    raise ClientError("无效的版本号 new") from None
            doc = fields.get("doc")
            data = None
            if doc and doc[1]:
                _check_size(app, doc[1])
                data = doc[1]
            return app.track_compare(key, old_v, new_v=new_v, data=data)

        def _post_track_forget(self, fields: dict) -> dict:
            key = _validate_key(_text_field(fields, "doc_key"))
            return app.track_forget(key)

        def do_POST(self) -> None:  # noqa: N802
            path = urlparse(self.path).path
            if not self._host_ok():
                return self._error_json(403, "Host 不受信任：本机服务仅允许 localhost / 127.0.0.1 访问")
            if not self._origin_ok():
                return self._error_json(403, "仅允许本机任务窗格 / 浏览器页面调用接口")
            routes = {
                "/api/diff": self._post_diff,
                "/api/track/check": self._post_track_check,
                "/api/track/commit": self._post_track_commit,
                "/api/track/compare": self._post_track_compare,
                "/api/track/forget": self._post_track_forget,
            }
            handler = routes.get(path)
            if handler is None:
                return self._error_json(404, "未找到该地址")
            fields = self._read_form()
            if fields is None:
                return
            try:
                payload = handler(fields)
            except ClientError as exc:
                return self._error_json(exc.status, exc.message)
            except HistoryError as exc:
                return self._error_json(400, str(exc))
            except Exception as exc:  # noqa: BLE001 - never leak a traceback to the pane
                if not app.quiet:
                    traceback.print_exc()
                return self._error_json(500, f"服务内部错误：{exc.__class__.__name__}")
            return self._json(200, payload)

    return Handler


def make_server(host: str = "127.0.0.1", port: int = 8765, app: App | None = None, *,
                certfile=None, keyfile=None,
                quiet: bool | None = None) -> ThreadingHTTPServer:
    """Create (but do not start) the local HTTP(S) server."""
    app = app or App(quiet=bool(quiet) if quiet is not None else True)
    if quiet is not None:
        app.quiet = quiet
    if bool(certfile) != bool(keyfile):
        raise ValueError("certfile 与 keyfile 必须同时提供")
    app.host = host
    app.allow_any_host = host in ("0.0.0.0", "::", "")
    handler = _handler_for(app)
    httpd = ThreadingHTTPServer((host, port), handler)
    httpd.daemon_threads = True
    httpd.app = app
    if certfile:
        ctx = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
        ctx.minimum_version = ssl.TLSVersion.TLSv1_2
        ctx.load_cert_chain(certfile=str(certfile), keyfile=str(keyfile))
        httpd.socket = ctx.wrap_socket(httpd.socket, server_side=True)
        app.tls = True
    return httpd


def ensure_selfsigned(cert_dir, hostname: str = "localhost") -> tuple[Path, Path]:
    """Create (or reuse) a self-signed certificate for localhost with openssl."""
    folder = Path(cert_dir).expanduser()
    cert, key = folder / "cert.pem", folder / "key.pem"
    if cert.is_file() and key.is_file():
        return cert, key
    exe = shutil.which("openssl")
    if not exe:
        raise RuntimeError(
            "未找到 openssl：请先安装 OpenSSL，或用 --cert/--key 指定已有证书；"
            "不启用 HTTPS 可直接省略 --tls（浏览器模式仍可使用）")
    folder.mkdir(parents=True, exist_ok=True)
    base_cmd = [
        exe, "req", "-x509", "-newkey", "rsa:2048", "-nodes", "-sha256",
        "-keyout", str(key), "-out", str(cert), "-days", "825",
        "-subj", f"/CN={hostname}",
    ]
    san = f"subjectAltName=DNS:{hostname},DNS:localhost,IP:127.0.0.1"
    result = subprocess.run(base_cmd + ["-addext", san], capture_output=True, text=True)
    if result.returncode != 0:
        # Older OpenSSL (< 1.1.1) has no -addext.
        result = subprocess.run(base_cmd, capture_output=True, text=True)
    if result.returncode != 0:
        detail = (result.stderr or result.stdout or "").strip().splitlines()
        reason = detail[-1] if detail else "openssl 返回非零退出码"
        raise RuntimeError(f"生成自签证书失败：{reason}")
    try:
        os.chmod(key, 0o600)
    except OSError:
        pass
    return cert, key


def export_addin(out_dir, base_url: str = "https://localhost:8765") -> list[Path]:
    """Copy manifests, the task pane page and icons into *out_dir*, rewriting the service URL."""
    base = (base_url or "").strip().rstrip("/")
    parsed = urlparse(base)
    if parsed.scheme not in ("http", "https") or not parsed.netloc:
        raise ValueError("--url 需形如 https://localhost:8765")
    if not _ADDIN_DIR.is_dir():
        raise OSError(f"找不到加载项资源目录：{_ADDIN_DIR}")
    dest = Path(out_dir).expanduser()
    dest.mkdir(parents=True, exist_ok=True)
    written: list[Path] = []
    for src in sorted(_ADDIN_DIR.glob("*.xml")):
        text = src.read_text(encoding="utf-8").replace("https://localhost:8765", base)
        target = dest / src.name
        target.write_text(text, encoding="utf-8")
        written.append(target)
    page = _ADDIN_DIR / "taskpane.html"
    if page.is_file():
        target = dest / "taskpane.html"
        shutil.copyfile(page, target)
        written.append(target)
    assets = _ADDIN_DIR / "assets"
    if assets.is_dir():
        adest = dest / "assets"
        adest.mkdir(exist_ok=True)
        for src in sorted(assets.glob("*.png")):
            target = adest / src.name
            shutil.copyfile(src, target)
            written.append(target)
    return written
