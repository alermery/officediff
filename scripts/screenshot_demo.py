import sys
from pathlib import Path
from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent.parent
OUT = BASE / "docs" / "screenshots"


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    with sync_playwright() as p:
        b = p.chromium.launch()
        pg = b.new_page(viewport={"width": 1440, "height": 960})
        errs = []
        pg.on("console", lambda m: errs.append(m.text) if m.type == "error" else None)
        pg.on("pageerror", lambda e: errs.append(str(e)))
        pg.goto((BASE / "examples/out/report.html").resolve().as_uri())
        pg.wait_for_timeout(100)
        total = pg.eval_on_selector_all(".row", "els => els.length")
        vis1 = pg.eval_on_selector_all(".row", "els => els.filter(e => e.offsetParent !== null).length")
        pg.click("#only-changes")
        vis2 = pg.eval_on_selector_all(".row", "els => els.filter(e => e.offsetParent !== null).length")
        print("report rows total=%d only-changes=%d after-uncheck=%d" % (total, vis1, vis2))
        pg.screenshot(path=str(OUT / "report_full.png"), full_page=True)
        for name in ("report", "deck", "budget"):
            pg.goto((BASE / "examples/out" / f"{name}.html").resolve().as_uri())
            pg.wait_for_timeout(80)
            pg.screenshot(path=str(OUT / f"{name}.png"), full_page=True)
        pg2 = b.new_page(viewport={"width": 420, "height": 800})
        pg2.goto((BASE / "examples/out/report.html").resolve().as_uri())
        pg2.wait_for_timeout(80)
        pg2.screenshot(path=str(OUT / "report_mobile.png"), full_page=True)
        print("js errors:", errs)
        b.close()


if __name__ == "__main__":
    main()
