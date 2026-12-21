"""The sticker site (site/index.html) forwards ?i=<serial> to the borrower page.

Builds the page the way pages.yml does (placeholder replaced) and checks where
a scan lands. Also checks the commented-out FormSG block works once switched on
as the comment in index.html describes, so cutover day holds no surprises.
"""
import pathlib
import re
from urllib.parse import parse_qs, quote, urlparse

import pytest
from playwright.sync_api import sync_playwright

ROOT = pathlib.Path(__file__).resolve().parents[2]
SRC = (ROOT / "site" / "index.html").read_text()
EXEC = "https://script.google.com/macros/s/AKfyTEST/exec"
FORM = "https://form.gov.sg/66f1c0ffee0123456789abcd"
FIELD = "66f1c0ffee0123456789abce"
SERIALS = ["PF69N3H1", "225 954 6010 952", "Set 1; NJF381R007828P2202", "CN-0FYYTT-WSL00-34Q-129L; (2NJM3P3)"]


@pytest.fixture(scope="module")
def browser():
    with sync_playwright() as p:
        b = p.chromium.launch()
        yield b
        b.close()


def landing(browser, tmp_path, html, query):
    page_file = tmp_path / "index.html"
    page_file.write_text(html)
    ctx = browser.new_context()
    hits = []
    # Answer the forward locally so the test never leaves the machine.
    ctx.route(lambda url: url.startswith("https://"), lambda route: (hits.append(route.request.url), route.fulfill(body="ok")))
    page = ctx.new_page()
    page.goto(page_file.as_uri() + query)
    page.wait_for_timeout(300)
    body = page.inner_text("body") if not hits else ""
    ctx.close()
    return hits, body


def deployed():
    return SRC.replace("__BORROWER_URL__", EXEC)


def switched_to_formsg():
    """index.html after following its own cutover comment."""
    html = re.sub(r"\n  var TARGET = .*?\n\n  var id = .*?\n  var dest = .*?\n", "\n", SRC, flags=re.S)
    html = html.replace("// var ", "var ")
    html = html.replace("https://form.gov.sg/<form id>", FORM).replace("<Serial ID field id>", FIELD)
    assert "__BORROWER_URL__" not in html and html.count("var dest") == 1
    return html


@pytest.mark.parametrize("serial", SERIALS)
def test_borrower_page_gets_the_serial(browser, tmp_path, serial):
    hits, _ = landing(browser, tmp_path, deployed(), "?i=" + quote(serial, safe=""))
    assert len(hits) == 1
    assert parse_qs(urlparse(hits[0]).query) == {"i": [serial]}
    assert hits[0].startswith(EXEC + "?i=")


def test_locker_sign_opens_the_borrower_search(browser, tmp_path):
    hits, _ = landing(browser, tmp_path, deployed(), "?i=")
    assert hits == [EXEC + "?i="]


def test_unconfigured_page_does_not_forward(browser, tmp_path):
    hits, body = landing(browser, tmp_path, SRC, "?i=X")
    assert hits == []
    assert "Tap here" in body


@pytest.mark.parametrize("serial", SERIALS)
def test_formsg_block_prefills_the_serial(browser, tmp_path, serial):
    hits, _ = landing(browser, tmp_path, switched_to_formsg(), "?i=" + quote(serial, safe=""))
    assert len(hits) == 1
    u = urlparse(hits[0])
    assert f"{u.scheme}://{u.netloc}{u.path}" == FORM
    assert parse_qs(u.query) == {FIELD: [serial]}


def test_formsg_block_locker_sign_opens_a_blank_form(browser, tmp_path):
    hits, _ = landing(browser, tmp_path, switched_to_formsg(), "?i=")
    assert hits == [FORM + "?" + FIELD + "="]
