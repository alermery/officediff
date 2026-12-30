"""End-to-end browser check for the add-in task pane + screenshots.

Starts the real local service (officediff serve), drives it with Chromium:
1. narrow manual compare flow with docx files (upload -> compare -> preview iframe)
2. wide browser mode with xlsx + "only diff" option
3. file type mismatch guard
4. mocked Office host: read the open document via getFileAsync
5. mocked Office host + tracking: auto baseline v1, proactive polling detects an
   edit without any click, commit v2, compare v1<->v2 and v1<->current, forget
"""
from __future__ import annotations

import base64
import json
import os
import shutil
import socket
import subprocess
import sys
import time
from pathlib import Path
from urllib.request import urlopen

from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent.parent
FILES = BASE / "examples" / "files"
OUT = BASE / "docs" / "screenshots"
TMP = BASE / "tests" / "_tmp" / "addin_e2e"


def free_port() -> int:
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


def wait_server(base: str, timeout: float = 15.0) -> dict:
    deadline = time.time() + timeout
    last = None
    while time.time() < deadline:
        try:
            with urlopen(base + "/api/info", timeout=2) as resp:
                return json.loads(resp.read())
        except Exception as exc:  # noqa: BLE001
            last = exc
            time.sleep(0.2)
    raise RuntimeError(f"server not ready: {last}")


MOCK_OFFICE = """
(function () {
  var slices = [];
  var SLICE = 8192;
  window.__mockSlices = 0;
  window.__mockSetDoc = function (b64) {
    var bin = atob(b64);
    var all = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) all[i] = bin.charCodeAt(i);
    slices = [];
    for (var off = 0; off < all.length; off += SLICE) {
      slices.push(Array.prototype.slice.call(all.subarray(off, off + SLICE)));
    }
    window.__mockSlices = slices.length;
  };
  window.__mockSetDoc(window.__MOCK_DOC_B64);
  window.Office = {
    onReady: function (cb) { setTimeout(function () { cb({ host: 'Word', platform: 'PC' }); }, 10); },
    FileType: { Compressed: 3 },
    AsyncResultStatus: { Succeeded: 'succeeded', Failed: 'failed' },
    context: {
      document: {
        url: 'https://contoso.sharepoint.com/sites/demo/Shared%20Documents/report.docx',
        getFileAsync: function (type, opts, cb) {
          setTimeout(function () {
            var current = slices;
            cb({ status: 'succeeded', value: {
              sliceCount: current.length,
              getSliceAsync: function (i, cb2) {
                setTimeout(function () {
                  cb2({ status: 'succeeded', value: { data: current[i] } });
                }, 3);
              },
              closeAsync: function () {}
            } });
          }, 10);
        }
      },
      ui: {}
    }
  };
})();
"""


def b64(path: Path) -> str:
    return base64.b64encode(path.read_bytes()).decode("ascii")


def wait_text(page, selector: str, needle: str, timeout: int = 8000) -> None:
    page.wait_for_function(
        "(args) => { var el = document.querySelector(args.sel);"
        " return !!el && el.textContent.indexOf(args.needle) >= 0; }",
        arg={"sel": selector, "needle": needle}, timeout=timeout)


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    shutil.rmtree(TMP, ignore_errors=True)
    data_dir = TMP / "history"
    certs = TMP / "certs"
    env = dict(os.environ)
    env["PYTHONPATH"] = str(BASE / "src") + os.pathsep + env.get("PYTHONPATH", "")
    port = free_port()
    proc = subprocess.Popen(
        [sys.executable, "-m", "officediff", "serve", "--port", str(port), "--quiet",
         "--data-dir", str(data_dir), "--cert-dir", str(certs)],
        cwd=str(BASE), env=env, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
    )
    base = f"http://127.0.0.1:{port}"
    try:
        info = wait_server(base)
        print("service:", info["name"], info["version"], "tracking", info["tracking"])
        with sync_playwright() as p:
            browser = p.chromium.launch()
            errs = []

            def watch(page):
                page.on("console", lambda m: errs.append("console: " + m.text) if m.type == "error" else None)
                page.on("pageerror", lambda e: errs.append("pageerror: " + str(e)))

            # 1) narrow manual pane (docx) in browser mode
            pg = browser.new_page(viewport={"width": 380, "height": 840})
            watch(pg)
            pg.goto(base + "/taskpane.html")
            pg.wait_for_selector("#connDot.ok", timeout=8000)
            badge = pg.inner_text("#hostBadge")
            track_tab_hidden = pg.is_hidden("#tabTrack")
            pg.screenshot(path=str(OUT / "addin_pane.png"))
            pg.set_input_files("#file-old", str(FILES / "report_v1.docx"))
            pg.set_input_files("#file-new", str(FILES / "report_v2.docx"))
            enabled = pg.is_enabled("#compare")
            pg.click("#compare")
            pg.wait_for_selector("#mResult:not([hidden])", timeout=15000)
            pg.wait_for_timeout(500)
            frame = pg.frame_locator("#mPreview")
            frame.locator(".sec").first.wait_for(timeout=8000)
            rows = frame.locator(".row").count()
            stats = pg.eval_on_selector_all("#mResult .stats b", "els => els.map(e => e.textContent)")
            print("manual pane: badge=%r track_tab_hidden=%s enabled=%s verdict=%r stats=%s preview_rows=%d" % (
                badge, track_tab_hidden, enabled, pg.inner_text("#mVerdict"), stats, rows))
            assert enabled and rows > 0 and track_tab_hidden
            assert "浏览器模式" == badge
            pg.screenshot(path=str(OUT / "addin_pane_result.png"))

            # 2) wide browser mode (xlsx) with "only differences"
            pg2 = browser.new_page(viewport={"width": 1280, "height": 900})
            watch(pg2)
            pg2.goto(base + "/")
            pg2.wait_for_selector("#connDot.ok", timeout=8000)
            pg2.set_input_files("#file-old", str(FILES / "budget_v1.xlsx"))
            pg2.set_input_files("#file-new", str(FILES / "budget_v2.xlsx"))
            pg2.check("#onlyChanges")
            pg2.click("#compare")
            pg2.wait_for_selector("#mResult:not([hidden])", timeout=20000)
            pg2.wait_for_timeout(700)
            frame2 = pg2.frame_locator("#mPreview")
            frame2.locator(".sec").first.wait_for(timeout=8000)
            xrows = frame2.locator(".row").count()
            dl = pg2.get_attribute("#mDownload", "href")
            print("browser: verdict=%r preview_rows=%d download=%s" % (
                pg2.inner_text("#mVerdict"), xrows, dl))
            assert "only=1" in dl
            pg2.screenshot(path=str(OUT / "addin_browser.png"))

            # 3) mismatched types are blocked with a clear message
            pg3 = browser.new_page(viewport={"width": 380, "height": 720})
            watch(pg3)
            pg3.goto(base + "/taskpane.html")
            pg3.wait_for_selector("#connDot.ok", timeout=8000)
            pg3.set_input_files("#file-old", str(FILES / "report_v1.docx"))
            pg3.set_input_files("#file-new", str(FILES / "deck_v1.pptx"))
            disabled = pg3.is_disabled("#compare")
            err = pg3.inner_text("#error")
            print("mismatch: disabled=%s error=%r" % (disabled, err))
            assert disabled and "类型不同" in err
            pg3.screenshot(path=str(OUT / "addin_pane_error.png"))

            # 4) mocked Office host: read the open document + manual compare tab
            pg4 = browser.new_page(viewport={"width": 380, "height": 840})
            watch(pg4)
            pg4.route("**/appsforoffice.microsoft.com/**",
                      lambda route: route.fulfill(status=200, content_type="application/javascript",
                                                  body="/* stubbed office.js */"))
            pg4.add_init_script("window.__MOCK_DOC_B64 = '" + b64(FILES / "report_v1.docx") + "';" + MOCK_OFFICE)
            pg4.goto(base + "/taskpane.html?office=1&host=word")
            pg4.wait_for_selector("#tabTrack:not([hidden])", timeout=8000)
            wait_text(pg4, "#trackStatusText", "基线 v1", 8000)
            office_badge = pg4.inner_text("#hostBadge")
            doc_name = pg4.inner_text("#trackDocName")
            slices = pg4.evaluate("window.__mockSlices")
            print("office track: badge=%r doc=%r slices=%d status=%r" % (
                office_badge, doc_name, slices, pg4.inner_text("#trackStatusText")))
            assert office_badge == "Word"
            assert doc_name == "report.docx"
            assert slices > 1, "应通过分片读取当前文档"
            assert not pg4.is_hidden("#trackHistoryWrap")
            assert pg4.locator("#trackHistory li").count() == 1
            pg4.screenshot(path=str(OUT / "addin_track_baseline.png"))

            # manual tab still offers "use current document" inside Office
            pg4.click("#tabManual")
            pg4.click("#useCurrent")
            pg4.wait_for_function(
                "document.getElementById('name-new').textContent.indexOf('当前文档.docx') === 0",
                timeout=8000)
            pg4.click("#tabTrack")

            # 5) proactive tracking: edit the "open document", wait for polling (no clicks)
            pg4.select_option("#trackInterval", "5")
            pg4.evaluate("window.__mockSetDoc('" + b64(FILES / "report_v2.docx") + "')")
            wait_text(pg4, "#trackStatusText", "检测到", 9000)
            pg4.wait_for_selector("#tResult:not([hidden])", timeout=6000)
            pg4.wait_for_timeout(400)
            tframe = pg4.frame_locator("#tPreview")
            tframe.locator(".sec").first.wait_for(timeout=8000)
            live_status = pg4.inner_text("#trackStatusText")
            live_verdict = pg4.inner_text("#tVerdict")
            print("auto-detect: status=%r verdict=%r" % (live_status, live_verdict))
            assert pg4.is_visible("#trackCommit")
            pg4.screenshot(path=str(OUT / "addin_track_diff.png"))

            # commit -> v2 recorded, history now shows v2 (head) + v1
            pg4.click("#trackCommit")
            wait_text(pg4, "#trackStatusText", "已记录基线 v2", 8000)
            note = pg4.inner_text("#trackNote")
            heads = pg4.locator("#trackHistory li").count()
            print("commit: status=%r note=%r history_items=%d" % (
                pg4.inner_text("#trackStatusText"), note, heads))
            assert heads == 2 and "已记录为 v2" in note
            assert pg4.is_hidden("#trackCommit")

            # revert the open document to v1: polling detects it against baseline v2
            pg4.evaluate("window.__mockSetDoc('" + b64(FILES / "report_v1.docx") + "')")
            wait_text(pg4, "#trackStatusText", "检测到", 9000)
            assert pg4.is_visible("#trackCommit")

            # freeze polling so history comparisons stay on screen
            pg4.select_option("#trackInterval", "0")
            wait_text(pg4, "#trackStatusText", "检测到", 1000)

            row_v2 = pg4.locator("#trackHistory li", has_text="v2").first
            row_v2.get_by_role("button", name="与上一版").click()
            wait_text(pg4, "#tPreviewTitle", "v1 ↔ v2", 6000)
            wait_text(pg4, "#tVerdict", "发现", 6000)
            hist_verdict = pg4.inner_text("#tVerdict")
            print("history compare v1<->v2:", hist_verdict, "| status:", pg4.inner_text("#trackStatusText"))
            assert "v1 ↔ v2" in pg4.inner_text("#tPreviewTitle")
            pg4.screenshot(path=str(OUT / "addin_track_history.png"))

            row_v1 = pg4.locator("#trackHistory li", has_text="v1").first
            row_v1.get_by_role("button", name="对比当前").click()
            wait_text(pg4, "#tPreviewTitle", "v1 ↔ 当前文档", 6000)
            wait_text(pg4, "#tVerdict", "一致", 6000)
            print("history compare v1<->current:", pg4.inner_text("#tVerdict"))
            assert "没有差异" in pg4.inner_text("#tVerdict")

            # forget (two clicks, no native confirm) -> fresh baseline
            pg4.click("#trackForget")
            assert "再点一次" in pg4.inner_text("#trackForget")
            pg4.click("#trackForget")
            wait_text(pg4, "#trackStatusText", "已自动记录基线 v1", 8000)
            assert pg4.locator("#trackHistory li").count() == 1
            print("forget: status=%r" % pg4.inner_text("#trackStatusText"))

            print("js errors:", errs)
            assert not errs, errs
            browser.close()
        print("history files:", len(list((data_dir / "docs").glob("*.json"))), "docs,",
              len(list((data_dir / "blobs").glob("*/*"))), "blobs")
        assert any((data_dir / "docs").glob("*.json"))
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            proc.kill()
        shutil.rmtree(TMP, ignore_errors=True)


if __name__ == "__main__":
    main()
