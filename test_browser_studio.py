"""End-to-end test of real WebAssembly processing, not mocked responses."""
import subprocess
import sys
import tempfile
from pathlib import Path
from threading import Thread
from functools import partial
from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright, expect
from build_web import build

expect.set_options(timeout=180000)

def main():
    with tempfile.TemporaryDirectory() as tmp:
        dist = build(Path(tmp) / "site")
        server = ThreadingHTTPServer(("127.0.0.1", 0), partial(SimpleHTTPRequestHandler, directory=str(dist)))
        thread = Thread(target=server.serve_forever, daemon=True)
        thread.start()
        try:
            with sync_playwright() as p:
                browser = p.chromium.launch()
                page = browser.new_page(viewport={"width": 1440, "height": 900}, accept_downloads=True)
                page.set_default_timeout(180000)
                errors = []
                page.on("pageerror", lambda error: errors.append(str(error)))
                page.goto(f"http://127.0.0.1:{server.server_port}/")
                page.get_by_role("button", name="Load sample data").click()
                expect(page.locator("#sourceCount")).to_have_text("7 selected")
                page.locator("#inspect").click()
                expect(page.locator("#mapCount")).to_have_text("7 workbooks")
                page.locator("#merge").click()
                expect(page.locator("#previewCount")).to_have_text("42 of 42 preview records")
                page.get_by_role("searchbox").fill("E-111")
                expect(page.locator("#previewCount")).to_have_text("1 of 42 preview records")
                page.get_by_label("Schedule for E-111").fill("08:00 - 16:00")
                page.get_by_label("Travel for E-111").fill("Cordoba")
                page.get_by_label("Notes for E-111").fill("=literal text")
                page.get_by_role("button", name="Refresh using this master").click()
                expect(page.locator("#priorName")).to_contain_text("current session")
                page.locator("#inspect").click()
                page.locator("#merge").click()
                expect(page.locator("#previewCount")).to_have_text("42 of 42 preview records")
                expect(page.locator("#metrics .metric").filter(has_text="Retained IDs")).to_contain_text("42")
                expect(page.get_by_label("Schedule for E-111")).to_have_value("08:00 - 16:00")
                expect(page.get_by_label("Travel for E-111")).to_have_value("Cordoba")
                with page.expect_download() as event:
                    page.locator("#download").click()
                path = Path(tmp) / "result.xlsx"
                event.value.save_as(path)
                wb = load_workbook(path)
                try:
                    assert wb["Master"].max_row == 43
                    row = next(row for row in wb["Master"].iter_rows(min_row=2) if row[0].value == "E-111")
                    assert row[3].value == "08:00 - 16:00"
                    assert row[4].value == "Cordoba"
                    assert row[5].value == "=literal text" and row[5].data_type == "s"
                finally:
                    wb.close()
                page.screenshot(path="web-desktop.png", full_page=True)
                page.set_viewport_size({"width": 390, "height": 844})
                assert page.evaluate("document.documentElement.scrollWidth <= innerWidth"), "Mobile page overflows"
                page.screenshot(path="web-mobile.png", full_page=True)
                assert not errors, errors
                browser.close()
        finally:
            server.shutdown()
            server.server_close()

if __name__ == "__main__":
    main()
