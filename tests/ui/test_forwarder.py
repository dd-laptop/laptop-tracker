"""The sticker site (site/index.html) forwards ?i=<serial> to the configured target.

Builds the page the way pages.yml does (placeholders replaced) and checks where
a scan lands, for the Apps Script page and for a FormSG form.
"""
import pathlib
from urllib.parse import parse_qs, urlparse

import pytest
from playwright.sync_api import sync_playwright

ROOT = pathlib.Path(__file__).resolve().parents[2]
SRC = (ROOT / "site" / "index.html").read_text()
EXEC = "https://script.google.com/macros/s/AKfyTEST/exec"
FORM = "https://form.gov.sg/66f1c0ffee0123456789abcd"
FIELD = "66f1c0ffee0123456789abce"


@pytest.fixture(scope="module")
def browser():
    with sync_playwright() as p:
        b = p.chromium.launch()
        yield b
        b.close()


def landing(browser, tmp_path, target, param, query):
    page_file = tmp_path / "index.html"
    page_file.write_text(SRC.replace("__TARGET_URL__", target).replace("__SERIAL_PARAM__", param))
    ctx = browser.new_context()
    hits = []
    # Answer the forward locally so the test never leaves the machine.
    ctx.route(lambda url: url.startswith("https://"), lambda route: (hits.append(route.request.url), route.fulfill(body="ok")))
    page = ctx.new_page()
    page.goto(page_file.as_uri() + query)
    page.wait_for_timeout(300)
    ctx.close()
    return hits


@pytest.mark.parametrize("serial", ["PF69N3H1", "225 954 6010 952", "Set 1; NJF381R007828P2202", "CN-0FYYTT-WSL00-34Q-129L; (2NJM3P3)"])
def test_formsg_gets_the_serial_prefilled(browser, tmp_path, serial):
    from urllib.parse import quote
    hits = landing(browser, tmp_path, FORM, FIELD, "?i=" + quote(serial, safe=""))
    assert len(hits) == 1
    u = urlparse(hits[0])
    assert f"{u.scheme}://{u.netloc}{u.path}" == FORM
    assert parse_qs(u.query) == {FIELD: [serial]}


def test_locker_sign_opens_the_form_with_no_serial(browser, tmp_path):
    hits = landing(browser, tmp_path, FORM, FIELD, "?i=")
    assert hits == [FORM + "?" + FIELD + "="]


def test_apps_script_target_keeps_working(browser, tmp_path):
    hits = landing(browser, tmp_path, EXEC, "i", "?i=PF69N3H1")
    assert hits == [EXEC + "?i=PF69N3H1"]


def test_unconfigured_page_does_not_forward(browser, tmp_path):
    page_file = tmp_path / "index.html"
    page_file.write_text(SRC)
    ctx = browser.new_context()
    hits = []
    ctx.route(lambda url: url.startswith("https://"), lambda route: (hits.append(route.request.url), route.fulfill(body="ok")))
    page = ctx.new_page()
    page.goto(page_file.as_uri() + "?i=X")
    page.wait_for_timeout(300)
    assert hits == []
    assert "Tap here" in page.inner_text("body")
    ctx.close()
