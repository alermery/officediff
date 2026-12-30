from __future__ import annotations

import contextlib
import http.client
import io
import json
import os
import shutil
import signal
import socket
import ssl
import subprocess
import sys
import threading
import time
import unittest
from pathlib import Path
from urllib.error import HTTPError
from urllib.request import Request, urlopen

from officediff.cli import main
from officediff.history import History
from officediff.server import (App, ensure_selfsigned, export_addin, make_server,
                               parse_multipart)

from helpers import TmpCase, make_docx


def multipart(fields):
    """fields: list of (name, filename_or_None, bytes_or_str) -> (content_type, body)."""
    boundary = "----officediffTestBoundary123456"
    chunks = []
    for name, filename, data in fields:
        if isinstance(data, str):
            data = data.encode("utf-8")
        disp = f'Content-Disposition: form-data; name="{name}"'
        if filename is not None:
            disp += f'; filename="{filename}"'
        chunks.append(f"--{boundary}\r\n{disp}\r\n\r\n".encode("utf-8"))
        chunks.append(data)
        chunks.append(b"\r\n")
    chunks.append(f"--{boundary}--\r\n".encode("utf-8"))
    return f"multipart/form-data; boundary={boundary}", b"".join(chunks)


class ServerCase(TmpCase):
    def setUp(self):
        super().setUp()
        self.old = make_docx(self.tmp / "旧版.docx", ["第一段 原文", "第二段 不变"])
        self.new = make_docx(self.tmp / "新版.docx", ["第一段 修改后", "第二段 不变"])
        self._servers = []

    def tearDown(self):
        for srv, thread in self._servers:
            srv.shutdown()
            srv.server_close()
            thread.join(timeout=3)
        super().tearDown()

    def start(self, app=None, certfile=None, keyfile=None):
        app = app or App(quiet=True)
        srv = make_server("127.0.0.1", 0, app=app, certfile=certfile, keyfile=keyfile, quiet=True)
        thread = threading.Thread(target=srv.serve_forever, daemon=True)
        thread.start()
        self._servers.append((srv, thread))
        port = srv.server_address[1]
        return srv, f"http://127.0.0.1:{port}"

    def request(self, base, path, *, method="GET", body=None, headers=None, timeout=10, ssl_ctx=None):
        req = Request(base + path, data=body, headers=headers or {}, method=method)
        try:
            with urlopen(req, timeout=timeout, context=ssl_ctx) as resp:
                return resp.status, dict(resp.headers), resp.read()
        except HTTPError as exc:
            return exc.code, dict(exc.headers), exc.read()

    def diff(self, base, old_bytes=None, new_bytes=None, old_name=None, new_name=None, headers=None):
        old_bytes = self.old.read_bytes() if old_bytes is None else old_bytes
        new_bytes = self.new.read_bytes() if new_bytes is None else new_bytes
        fields = [
            ("old", old_name or self.old.name, old_bytes),
            ("new", new_name or self.new.name, new_bytes),
        ]
        ctype, body = multipart(fields)
        h = {"Content-Type": ctype}
        h.update(headers or {})
        return self.request(base, "/api/diff", method="POST", body=body, headers=h)

    def track(self, base, endpoint, key, name, data, **extra):
        fields = [("doc_key", None, key), ("doc", name, data)]
        for field, value in extra.items():
            fields.append((field, None, str(value)))
        ctype, body = multipart(fields)
        return self.request(base, "/api/track/" + endpoint, method="POST", body=body,
                            headers={"Content-Type": ctype})


class ServerTests(ServerCase):
    def test_info_pane_and_assets(self):
        srv, base = self.start(App(keep=4, max_bytes=2 * 1024 * 1024, quiet=True))
        status, headers, body = self.request(base, "/api/info")
        self.assertEqual(status, 200)
        info = json.loads(body)
        self.assertTrue(info["ok"])
        self.assertEqual(info["name"], "officediff")
        self.assertEqual(info["keep"], 4)
        self.assertEqual(info["max_bytes"], 2 * 1024 * 1024)
        self.assertEqual(info["hosts"], ["docx", "pptx", "xlsx"])
        self.assertFalse(info["tls"])

        for path in ("/", "/taskpane.html"):
            status, headers, body = self.request(base, path)
            self.assertEqual(status, 200)
            self.assertIn("text/html", headers["Content-Type"])
            html = body.decode("utf-8")
            self.assertIn("officediff", html)
            self.assertIn("开始对比", html)
            self.assertIn("/api/diff", html)

        status, headers, body = self.request(base, "/assets/icon-32.png")
        self.assertEqual(status, 200)
        self.assertEqual(headers["Content-Type"], "image/png")
        self.assertTrue(body.startswith(b"\x89PNG\r\n\x1a\n"))

        status, headers, body = self.request(base, "/favicon.ico")
        self.assertEqual(status, 200)
        self.assertTrue(body.startswith(b"\x89PNG"))

        status, _, body = self.request(base, "/healthz")
        self.assertEqual((status, body), (200, b"ok\n"))

        for path in ("/assets/../server.py", "/assets/nope.png", "/nope", "/api/diff"):
            status, _, body = self.request(base, path)
            self.assertIn(status, (404, 405))
            self.assertFalse(json.loads(body)["ok"])

    def test_diff_report_and_flags(self):
        srv, base = self.start()
        status, headers, body = self.diff(base)
        self.assertEqual(status, 200, body[:300])
        data = json.loads(body)
        self.assertTrue(data["ok"])
        self.assertEqual(data["kind"], "docx")
        self.assertEqual(data["old_name"], "旧版.docx")
        self.assertEqual(data["new_name"], "新版.docx")
        self.assertEqual(data["stats"]["changed"], 1)
        self.assertEqual(data["stats"]["added"], 0)
        self.assertEqual(data["stats"]["removed"], 0)
        self.assertEqual(data["stats"]["unchanged"], 1)
        self.assertEqual(data["stats"]["diff_count"], 1)
        self.assertTrue(data["report_url"].startswith("/report/"))
        self.assertIsNotNone(srv.app.get(data["token"]))

        status, headers, body = self.request(base, data["report_url"])
        self.assertEqual(status, 200)
        self.assertEqual(headers["Content-Type"], "text/html; charset=utf-8")
        html = body.decode("utf-8")
        self.assertIn("<!doctype html>", html)
        self.assertIn("第一段", html)
        self.assertIn('class="row r-equal"', html)
        self.assertNotIn("Content-Disposition", headers)

        status, _, body = self.request(base, data["report_url"] + "?only=1")
        self.assertEqual(status, 200)
        self.assertNotIn('class="row r-equal"', body.decode("utf-8"))

        status, headers, _ = self.request(base, data["download_url"])
        self.assertEqual(status, 200)
        self.assertIn("attachment", headers.get("Content-Disposition", ""))
        self.assertIn("filename*=UTF-8''", headers.get("Content-Disposition", ""))

        status, _, body = self.request(base, data["report_url"] + "?format=json")
        self.assertEqual(status, 200)
        payload = json.loads(body)
        self.assertEqual(payload["kind"], "docx")
        self.assertEqual(payload["stats"]["changed"], 1)

        for path in ("/report/nosuchtoken", "/report/..%2F..%2Fetc", "/report/abc"):
            status, _, body = self.request(base, path)
            self.assertEqual(status, 404)
            self.assertIn("officediff", body.decode("utf-8"))

    def test_errors(self):
        srv, base = self.start()
        # missing field
        ctype, body = multipart([("old", self.old.name, self.old.read_bytes())])
        status, _, resp = self.request(base, "/api/diff", method="POST", body=body,
                                       headers={"Content-Type": ctype})
        self.assertEqual(status, 400)
        self.assertIn("缺少文件", json.loads(resp)["error"])
        # kind mismatch
        status, _, resp = self.diff(base, new_name="表.xlsx")
        self.assertEqual(status, 400)
        self.assertIn("类型不同", json.loads(resp)["error"])
        # unsupported extension
        status, _, resp = self.diff(base, old_name="a.txt", new_name="b.txt")
        self.assertEqual(status, 400)
        self.assertIn("仅支持", json.loads(resp)["error"])
        # corrupted zip
        status, _, resp = self.diff(base, old_bytes=b"not a zip at all", new_bytes=b"still not a zip")
        self.assertEqual(status, 400)
        self.assertIn("无法解析文件", json.loads(resp)["error"])
        # not multipart
        status, _, resp = self.request(base, "/api/diff", method="POST", body=b"x",
                                       headers={"Content-Type": "application/json"})
        self.assertEqual(status, 400)
        # unknown POST path
        status, _, resp = self.request(base, "/api/nope", method="POST", body=b"x",
                                       headers={"Content-Type": "multipart/form-data; boundary=x"})
        self.assertEqual(status, 404)
        # cross-origin POST rejected, loopback origin accepted
        status, _, resp = self.diff(base, headers={"Origin": "https://evil.example"})
        self.assertEqual(status, 403)
        status, _, resp = self.diff(base, headers={"Origin": "https://localhost:8765"})
        self.assertEqual(status, 200)
        # DNS-rebinding style Host header rejected
        conn = http.client.HTTPConnection("127.0.0.1", srv.server_address[1], timeout=5)
        try:
            conn.request("GET", "/api/info", headers={"Host": "evil.example"})
            resp = conn.getresponse()
            self.assertEqual(resp.status, 403)
            resp.read()
        finally:
            conn.close()

    def test_size_limit_and_keep_eviction(self):
        _, base = self.start(App(keep=2, max_bytes=1024, quiet=True))
        status, _, body = self.diff(base)
        self.assertEqual(status, 413)
        self.assertIn("过大", json.loads(body)["error"])

        big = App(keep=2, quiet=True)
        _, base2 = self.start(big)
        tokens = []
        for _ in range(3):
            status, _, body = self.diff(base2)
            self.assertEqual(status, 200)
            tokens.append(json.loads(body)["token"])
        self.assertIsNone(big.get(tokens[0]))
        self.assertIsNotNone(big.get(tokens[1]))
        self.assertIsNotNone(big.get(tokens[2]))
        status, _, _ = self.request(base2, "/report/" + tokens[0])
        self.assertEqual(status, 404)

        # oversized declared Content-Length is refused before reading the body
        status, _, body = self.request(base2, "/api/diff", method="POST", body=b"x",
                                       headers={"Content-Type": "multipart/form-data; boundary=x",
                                                "Content-Length": str(3 * big.max_bytes + 5)})
        self.assertEqual(status, 413)

    def test_parse_multipart_unit(self):
        ctype, body = multipart([("old", "旧 版.docx", b"abc\r\n--not-boundary"),
                                 ("note", None, "说明")])
        fields = parse_multipart(ctype, body)
        self.assertEqual(fields["old"][0], "旧 版.docx")
        self.assertEqual(fields["old"][1], b"abc\r\n--not-boundary")
        self.assertEqual(fields["note"], (None, "说明".encode("utf-8")))
        with self.assertRaises(ValueError):
            parse_multipart("text/plain", b"x")
        with self.assertRaises(ValueError):
            parse_multipart("multipart/form-data; boundary=nope", b"no boundary here")

    def test_export_addin(self):
        out = self.tmp / "addin-out"
        files = export_addin(out, base_url="http://127.0.0.1:9000/")
        names = {p.name for p in files}
        self.assertTrue({"manifest-word.xml", "manifest-excel.xml", "manifest-powerpoint.xml",
                         "taskpane.html", "icon-32.png", "icon-64.png"} <= names)
        word = (out / "manifest-word.xml").read_text(encoding="utf-8")
        self.assertIn("http://127.0.0.1:9000/taskpane.html?office=1&amp;host=word", word)
        self.assertNotIn("https://localhost:8765", word)
        self.assertTrue((out / "assets" / "icon-32.png").is_file())
        with self.assertRaises(ValueError):
            export_addin(out, base_url="localhost:8765")

    def test_selfsigned_tls(self):
        if not shutil.which("openssl"):
            self.skipTest("openssl not available")
        certs = self.tmp / "certs"
        cert, key = ensure_selfsigned(certs)
        self.assertTrue(cert.is_file() and key.is_file())
        first = cert.read_bytes()
        cert2, key2 = ensure_selfsigned(certs)  # reused, not regenerated
        self.assertEqual((cert2, key2), (cert, key))
        self.assertEqual(cert2.read_bytes(), first)
        with self.assertRaises(ValueError):
            make_server("127.0.0.1", 0, certfile=cert, keyfile=None)

        srv, base = self.start(App(quiet=True), certfile=cert, keyfile=key)
        self.assertTrue(srv.app.tls)
        ctx = ssl.create_default_context()
        ctx.check_hostname = False
        ctx.verify_mode = ssl.CERT_NONE
        https_base = base.replace("http://", "https://")
        status, _, body = self.request(https_base, "/api/info", ssl_ctx=ctx)
        self.assertEqual(status, 200)
        self.assertTrue(json.loads(body)["tls"])
        ctype, payload = multipart([("old", self.old.name, self.old.read_bytes()),
                                    ("new", self.new.name, self.new.read_bytes())])
        status, _, body = self.request(https_base, "/api/diff", method="POST", body=payload,
                                       headers={"Content-Type": ctype}, ssl_ctx=ctx)
        self.assertEqual(status, 200)
        data = json.loads(body)
        status, _, html = self.request(https_base, data["report_url"], ssl_ctx=ctx)
        self.assertEqual(status, 200)
        self.assertIn("第一段", html.decode("utf-8"))

    def test_cli_serve_validation(self):
        for argv in (["serve", "--cert", "only.pem"],
                     ["serve", "--max-mb", "0"],
                     ["serve", "--keep", "0"],
                     ["serve", "--history-keep", "0"],
                     ["serve", "--history-mb", "0"],
                     ["serve", "--port", "70000"]):
            err = io.StringIO()
            with contextlib.redirect_stderr(err):
                self.assertEqual(main(argv), 3)
            self.assertIn("错误", err.getvalue())
        with contextlib.redirect_stdout(io.StringIO()):
            with self.assertRaises(SystemExit) as cm:
                main(["serve", "--help"])
        self.assertEqual(cm.exception.code, 0)

    def test_cli_addin_export(self):
        out = self.tmp / "cli-addin"
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            code = main(["addin", "-o", str(out), "--url", "https://localhost:9999"])
        self.assertEqual(code, 0)
        self.assertTrue((out / "manifest-excel.xml").is_file())
        self.assertIn("https://localhost:9999/taskpane.html", (out / "manifest-excel.xml").read_text(encoding="utf-8"))
        err = io.StringIO()
        with contextlib.redirect_stderr(err):
            self.assertEqual(main(["addin", "-o", str(out), "--url", "not-a-url"]), 3)
        self.assertIn("错误", err.getvalue())

    def test_cli_serve_subprocess(self):
        root = Path(__file__).resolve().parent.parent
        with socket.socket() as s:
            s.bind(("127.0.0.1", 0))
            port = s.getsockname()[1]
        env = dict(os.environ)
        env["PYTHONPATH"] = str(root / "src") + os.pathsep + env.get("PYTHONPATH", "")
        data_dir = self.tmp / "cli-history"
        proc = subprocess.Popen(
            [sys.executable, "-m", "officediff", "serve", "--port", str(port), "--quiet",
             "--data-dir", str(data_dir)],
            cwd=str(root), env=env, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
        )
        base = f"http://127.0.0.1:{port}"
        try:
            deadline = time.time() + 15
            info = None
            while time.time() < deadline:
                if proc.poll() is not None:
                    self.fail("serve exited early：" + (proc.stderr.read() or ""))
                try:
                    status, _, body = self.request(base, "/api/info", timeout=2)
                    if status == 200:
                        info = json.loads(body)
                        break
                except Exception:
                    time.sleep(0.15)
            self.assertIsNotNone(info, "服务未在 15 秒内就绪")
            self.assertEqual(info["version"], "0.2.0")
            self.assertTrue(info["tracking"])
            self.assertEqual(info["history"]["keep_versions"], 20)
            status, _, body = self.diff(base)
            self.assertEqual(status, 200)
            data = json.loads(body)
            status, _, html = self.request(base, data["report_url"])
            self.assertEqual(status, 200)
            self.assertIn("第一段", html.decode("utf-8"))
            # auto tracking through the real CLI service + history persisted in --data-dir
            key = "word|file:///C:/docs/cli.docx"
            status, _, body = self.track(base, "check", key, "cli.docx", self.old.read_bytes())
            self.assertEqual(status, 200, body[:300])
            self.assertTrue(json.loads(body)["created"])
            self.assertTrue(any((data_dir / "docs").glob("*.json")))
            self.assertTrue(any((data_dir / "blobs").glob("*/*")))
        finally:
            proc.send_signal(signal.SIGTERM)  # graceful shutdown (same path as Ctrl+C)
            try:
                out, err = proc.communicate(timeout=5)
            except subprocess.TimeoutExpired:
                proc.kill()
                out, err = proc.communicate()
            self.assertEqual(proc.returncode, 0, err)
            self.assertIn("本机服务已启动", out)
            self.assertIn("版本历史目录", out)
            self.assertIn("已停止 officediff 服务", out)


class TrackingTests(ServerCase):
    KEY = "word|file:///C:/docs/报告.docx"

    def history(self, base, key):
        from urllib.parse import quote
        return self.request(base, "/api/track/history?doc_key=" + quote(key))

    def test_track_check_commit_history_compare(self):
        hist_dir = self.tmp / "hist"
        srv, base = self.start(App(quiet=True, history=History(hist_dir)))
        old_bytes, new_bytes = self.old.read_bytes(), self.new.read_bytes()

        # first sight auto-records the baseline (v1) — no manual setup needed
        status, _, body = self.track(base, "check", self.KEY, "报告.docx", old_bytes)
        self.assertEqual(status, 200, body[:300])
        data = json.loads(body)
        self.assertTrue(data["created"])
        self.assertFalse(data["changed"])
        self.assertEqual(data["head"], 1)
        self.assertEqual(data["kind"], "docx")
        self.assertEqual(data["name"], "报告.docx")
        self.assertEqual(len(data["versions"]), 1)
        self.assertEqual(len(data["doc_id"]), 16)

        # unchanged content -> clean status
        status, _, body = self.track(base, "check", self.KEY, "报告.docx", old_bytes)
        data = json.loads(body)
        self.assertFalse(data["changed"])
        self.assertFalse(data["created"])
        self.assertEqual(data["head"], 1)

        # edited content -> automatic diff vs baseline, nothing committed yet
        status, _, body = self.track(base, "check", self.KEY, "报告.docx", new_bytes)
        self.assertEqual(status, 200)
        data = json.loads(body)
        self.assertTrue(data["changed"])
        self.assertEqual(data["head"], 1)
        self.assertEqual(data["stats"]["changed"], 1)
        self.assertEqual(data["stats"]["diff_count"], 1)
        status, _, html = self.request(base, data["report_url"])
        self.assertEqual(status, 200)
        html_text = html.decode("utf-8")
        self.assertIn("v1 · 报告.docx", html_text)
        self.assertIn("当前文档 · 报告.docx", html_text)
        status, _, rep = self.request(base, data["report_url"] + "?format=json")
        self.assertEqual(json.loads(rep)["stats"]["changed"], 1)

        # confirm -> records v2 with the diff against v1
        status, _, body = self.track(base, "commit", self.KEY, "报告.docx", new_bytes)
        self.assertEqual(status, 200)
        data = json.loads(body)
        self.assertTrue(data["changed"])
        self.assertEqual(data["version"], 2)
        self.assertEqual(data["head"], 2)
        self.assertEqual([v["v"] for v in data["versions"]], [1, 2])
        self.assertEqual(data["stats"]["changed"], 1)
        status, _, html = self.request(base, data["report_url"])
        self.assertIn("v1 · 报告.docx", html.decode("utf-8"))
        self.assertIn("v2 · 报告.docx", html.decode("utf-8"))

        # committing the same content again is a no-op
        status, _, body = self.track(base, "commit", self.KEY, "报告.docx", new_bytes)
        data = json.loads(body)
        self.assertFalse(data["changed"])
        self.assertEqual(data["head"], 2)
        self.assertEqual(len(data["versions"]), 2)

        # after commit the working copy matches HEAD again
        status, _, body = self.track(base, "check", self.KEY, "报告.docx", new_bytes)
        self.assertFalse(json.loads(body)["changed"])

        # history listing
        status, _, body = self.history(base, self.KEY)
        data = json.loads(body)
        self.assertTrue(data["exists"])
        self.assertEqual([v["v"] for v in data["versions"]], [1, 2])
        self.assertEqual(data["versions"][0]["size"], len(old_bytes))

        # compare two stored versions
        status, _, body = self.track(base, "compare", self.KEY, "", b"", old=1, new=2)
        self.assertEqual(status, 200, body[:300])
        data = json.loads(body)
        self.assertEqual((data["old_label"], data["new_label"]), ("v1", "v2"))
        self.assertEqual(data["stats"]["changed"], 1)
        status, _, html = self.request(base, data["report_url"])
        self.assertIn("v1 · 报告.docx", html.decode("utf-8"))

        # compare a version against the current (uploaded) document
        status, _, body = self.track(base, "compare", self.KEY, "报告.docx", old_bytes,
                                     old=1)
        # (doc file present takes precedence; old=1 vs current==old_bytes -> identical)
        data = json.loads(body)
        self.assertEqual(data["new_label"], "当前文档")
        self.assertEqual(data["stats"]["diff_count"], 0)

        status, _, body = self.track(base, "compare", self.KEY, "报告.docx", new_bytes, old=1)
        self.assertEqual(json.loads(body)["stats"]["changed"], 1)

        # identical version pair is rejected, unknown version too
        status, _, body = self.track(base, "compare", self.KEY, "", b"", old=2, new=2)
        self.assertEqual(status, 400)
        self.assertIn("相同", json.loads(body)["error"])
        status, _, body = self.track(base, "compare", self.KEY, "", b"", old=9, new=2)
        self.assertEqual(status, 400)
        self.assertIn("不存在", json.loads(body)["error"])

        # forget drops the document, next check starts a fresh baseline
        status, _, body = self.track(base, "forget", self.KEY, "", b"")
        self.assertEqual(status, 200)
        self.assertTrue(json.loads(body)["removed"])
        status, _, body = self.history(base, self.KEY)
        self.assertFalse(json.loads(body)["exists"])
        status, _, body = self.track(base, "check", self.KEY, "报告.docx", old_bytes)
        data = json.loads(body)
        self.assertTrue(data["created"])
        self.assertEqual(data["head"], 1)
        self.assertTrue((hist_dir / "blobs").is_dir())

    def test_track_errors_limits_and_disabled(self):
        hist = History(self.tmp / "hist")
        app = App(quiet=True, history=hist, max_bytes=200 * 1024)
        _, base = self.start(app)
        old_bytes = self.old.read_bytes()

        status, _, body = self.track(base, "check", "", "报告.docx", old_bytes)
        self.assertEqual(status, 400)
        self.assertIn("doc_key", json.loads(body)["error"])
        status, _, body = self.track(base, "check", self.KEY, "", b"")
        self.assertEqual(status, 400)
        self.assertIn("缺少文件", json.loads(body)["error"])
        status, _, body = self.track(base, "check", self.KEY, "报告.txt", old_bytes)
        self.assertEqual(status, 400)
        self.assertIn("仅支持", json.loads(body)["error"])
        status, _, body = self.track(base, "check", self.KEY, "报告.docx", b"not a zip")
        self.assertEqual(status, 400)
        self.assertIn("无法解析文件", json.loads(body)["error"])

        # baseline then wrong kind for the same tracked document
        self.track(base, "check", self.KEY, "报告.docx", old_bytes)
        status, _, body = self.track(base, "check", self.KEY, "报告.pptx", old_bytes)
        self.assertEqual(status, 400)
        self.assertIn("类型不一致", json.loads(body)["error"])

        # compare needs a valid old version
        status, _, body = self.track(base, "compare", self.KEY, "", b"", old="x", new=1)
        self.assertEqual(status, 400)
        self.assertIn("old", json.loads(body)["error"])
        status, _, body = self.track(base, "compare", self.KEY, "", b"", old=1, new="x")
        self.assertEqual(status, 400)

        # bad routes / methods / origin
        status, _, body = self.request(base, "/api/track/check")
        self.assertEqual(status, 405)
        status, _, body = self.track(base, "nope", self.KEY, "", b"")
        self.assertEqual(status, 404)
        ctype, payload = multipart([("doc_key", None, self.KEY),
                                    ("doc", "报告.docx", old_bytes)])
        status, _, body = self.request(base, "/api/track/check", method="POST", body=payload,
                                       headers={"Content-Type": ctype,
                                                "Origin": "https://evil.example"})
        self.assertEqual(status, 403)

        # size limit
        status, _, body = self.track(base, "check", self.KEY, "报告.docx", b"x" * (201 * 1024))
        self.assertEqual(status, 413)

        # tracking disabled when the app has no history store
        _, base2 = self.start(App(quiet=True))
        status, _, body = self.track(base2, "check", self.KEY, "报告.docx", old_bytes)
        self.assertEqual(status, 503)
        self.assertIn("未启用文档跟踪", json.loads(body)["error"])
        status, _, body = self.history(base2, self.KEY)
        self.assertEqual(status, 503)
        status, _, body = self.request(base2, "/api/info")
        info = json.loads(body)
        self.assertFalse(info["tracking"])

        status, _, body = self.request(base, "/api/info")
        info = json.loads(body)
        self.assertTrue(info["tracking"])
        self.assertEqual(info["history"]["keep_versions"], 20)

    def test_track_persists_across_restart(self):
        hist_dir = self.tmp / "hist"
        _, base1 = self.start(App(quiet=True, history=History(hist_dir, keep_versions=5)))
        self.track(base1, "check", self.KEY, "报告.docx", self.old.read_bytes())
        self.track(base1, "commit", self.KEY, "报告.docx", self.new.read_bytes())

        # a brand new History instance + server on the same directory sees both versions
        _, base2 = self.start(App(quiet=True, history=History(hist_dir)))
        status, _, body = self.history(base2, self.KEY)
        data = json.loads(body)
        self.assertTrue(data["exists"])
        self.assertEqual([v["v"] for v in data["versions"]], [1, 2])
        status, _, body = self.track(base2, "compare", self.KEY, "", b"", old=1, new=2)
        self.assertEqual(status, 200)
        self.assertEqual(json.loads(body)["stats"]["changed"], 1)
        # unchanged check after restart is still clean
        status, _, body = self.track(base2, "check", self.KEY, "报告.docx", self.new.read_bytes())
        self.assertFalse(json.loads(body)["changed"])


if __name__ == "__main__":
    unittest.main()
