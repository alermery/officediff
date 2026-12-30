"""Measure the add-in path end to end (HTTP upload -> diff -> streamed report).

Runs the real local service in a child process so the RSS figure reflects the
server, not the benchmark client. Requires the dev extras for fixture generation.
"""
from __future__ import annotations

import json
import os
import socket
import subprocess
import sys
import time
from pathlib import Path
from urllib.request import Request, urlopen

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))
import benchmark  # noqa: E402


def multipart(path_old: Path, path_new: Path):
    boundary = "----officediffBenchBoundary"
    chunks = [
        f'--{boundary}\r\nContent-Disposition: form-data; name="old"; '
        f'filename="{path_old.name}"\r\nContent-Type: application/octet-stream\r\n\r\n'.encode(),
        path_old.read_bytes(),
        b"\r\n",
        f'--{boundary}\r\nContent-Disposition: form-data; name="new"; '
        f'filename="{path_new.name}"\r\nContent-Type: application/octet-stream\r\n\r\n'.encode(),
        path_new.read_bytes(),
        b"\r\n",
        f"--{boundary}--\r\n".encode(),
    ]
    return f"multipart/form-data; boundary={boundary}", b"".join(chunks)


def rss_hwm_mb(pid: int) -> float:
    try:
        for line in Path(f"/proc/{pid}/status").read_text().splitlines():
            if line.startswith("VmHWM:"):
                return int(line.split()[1]) / 1024
    except OSError:
        pass
    return 0.0


def main() -> None:
    benchmark._TMP.mkdir(parents=True, exist_ok=True)
    old, new = benchmark.gen_xlsx(20000)
    size_mb = (old.stat().st_size + new.stat().st_size) / 1048576
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        port = s.getsockname()[1]
    env = dict(os.environ)
    env["PYTHONPATH"] = str(ROOT / "src")
    proc = subprocess.Popen(
        [sys.executable, "-m", "officediff", "serve", "--port", str(port), "--quiet",
         "--data-dir", str(benchmark._TMP / "history")],
        cwd=str(ROOT), env=env, stdout=subprocess.DEVNULL, stderr=subprocess.PIPE, text=True,
    )
    base = f"http://127.0.0.1:{port}"
    try:
        for _ in range(100):
            try:
                urlopen(base + "/api/info", timeout=1).read()
                break
            except Exception:
                time.sleep(0.1)
        ctype, body = multipart(old, new)
        req = Request(base + "/api/diff", data=body, headers={"Content-Type": ctype})
        t0 = time.perf_counter()
        with urlopen(req, timeout=180) as resp:
            data = json.loads(resp.read())
        t_diff = time.perf_counter() - t0
        if not data.get("ok"):
            raise SystemExit(f"diff failed: {data}")
        t0 = time.perf_counter()
        with urlopen(base + data["report_url"], timeout=180) as resp:
            html = resp.read()
        t_report = time.perf_counter() - t0
        hwm = rss_hwm_mb(proc.pid)
        print(
            f"xlsx 20000 行（两份共 {size_mb:.1f} MB）: POST /api/diff {t_diff:.2f}s · "
            f"报告流式输出 {t_report:.2f}s（{len(html) / 1048576:.1f} MB，{data['stats']['diff_count']} 处差异）· "
            f"服务进程峰值 RSS {hwm:.1f} MB"
        )
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            proc.kill()


if __name__ == "__main__":
    main()
