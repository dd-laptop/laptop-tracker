"""Browser tests for Borrow.html and Admin.html against a mocked backend.

Run:  pip install playwright pytest && playwright install chromium
      pytest tests/ui -q
"""
import json
import pathlib

import pytest
from playwright.sync_api import sync_playwright

ROOT = pathlib.Path(__file__).resolve().parents[2]
BORROW = (ROOT / "apps-script" / "Borrow.html").as_uri()
ADMIN = (ROOT / "apps-script" / "Admin.html").as_uri()
MOCK = (pathlib.Path(__file__).parent / "mock.js").read_text()


@pytest.fixture(scope="module")
def browser():
    with sync_playwright() as p:
        b = p.chromium.launch()
        yield b
        b.close()


def open_page(browser, url, mock=None, width=390):
    ctx = browser.new_context(viewport={"width": width, "height": 844})
    page = ctx.new_page()
    errors = []
    page.on("pageerror", lambda e: errors.append(str(e)))
    page.on("dialog", lambda d: d.accept())
    page.add_init_script("window.__MOCK = %s;" % json.dumps(mock or {}))
    page.add_init_script(MOCK)
    page.goto(url)
    page.errors = errors
    return page


def calls(page, name):
    return [c[1] for c in page.evaluate("window.__calls") if c[0] == name]


# ---------------------------------------------------------------- borrower page
def test_item_view_shows_who_has_it(browser):
    page = open_page(browser, BORROW)
    page.wait_for_selector(".serial")
    assert page.inner_text(".serial") == "PF69N3H1"
    assert "With Lee Jun Hong Eric" in page.inner_text(".holder")
    assert "charger missing" in page.inner_text(".note")
    assert page.is_disabled("#go")
    assert page.errors == []


def test_taking_remembers_the_name(browser):
    page = open_page(browser, BORROW)
    page.wait_for_selector("#nameSel")
    page.select_option("#nameSel", "Tang Zhi Wei")
    assert page.inner_text("#go") == "Take PF69N3H1"
    page.click("#go")
    page.wait_for_selector(".done")
    assert calls(page, "logFromPage")[-1] == {"id": "PF69N3H1", "holder": "Tang Zhi Wei", "when": "", "note": "", "name": "Tang Zhi Wei"}
    assert page.evaluate("localStorage.getItem('laptopTracker.name')") == "Tang Zhi Wei"
    page.reload()
    page.wait_for_selector("#changeName")
    assert "You're Tang Zhi Wei" in page.inner_text("#action")
    assert page.errors == []


def test_returning_to_a_locker_with_date_and_note(browser):
    page = open_page(browser, BORROW)
    page.wait_for_selector(".serial")
    page.click("[data-mode=return]")
    assert page.is_disabled("#go")
    page.click("[data-locker='Lvl 12 Lab']")
    page.click("#more summary")
    page.fill("#when", "2026-12-01")
    page.fill("#note", "no charger")
    assert page.inner_text("#go") == "Return to Lvl 12 Lab"
    page.click("#go")
    page.wait_for_selector(".done")
    assert calls(page, "logFromPage")[-1]["holder"] == "Lvl 12 Lab"
    assert calls(page, "logFromPage")[-1]["when"] == "2026-12-01"
    assert calls(page, "logFromPage")[-1]["note"] == "no charger"
    assert "Returned" in page.inner_text(".done h1")


def test_cannot_log_a_move_to_the_current_holder(browser):
    page = open_page(browser, BORROW, {"i": "LOCK1"})
    page.wait_for_selector(".serial")
    page.click("[data-mode=return]")
    page.click("[data-locker='Lvl 3 Lab']")
    assert page.is_disabled("#go")
    assert "already there" in page.inner_text("#go")


def test_save_error_is_shown_and_retry_works(browser):
    page = open_page(browser, BORROW, {"failOnce": True})
    page.wait_for_selector(".serial")
    page.click("[data-mode=pass]")
    page.select_option("#otherSel", "Melissa")
    page.click("#go")
    page.wait_for_function("document.getElementById('err').textContent.length > 0")
    assert "Someone else is saving" in page.inner_text("#err")
    assert not page.is_disabled("#go")
    page.click("#go")
    page.wait_for_selector(".done")
    assert "Passed on" in page.inner_text(".done h1")


def test_retired_and_ssd_items_offer_no_actions(browser):
    for item, text in [("OLD1", "retired"), ("SSD1", "admins only")]:
        page = open_page(browser, BORROW, {"i": item})
        page.wait_for_selector(".notice")
        assert text in page.inner_text(".notice")
        assert page.is_hidden("#bar")


def test_search_lists_every_item_not_just_the_first_40(browser):
    page = open_page(browser, BORROW, {"i": ""})
    page.wait_for_selector(".result")
    assert page.locator(".result").count() == 150
    page.fill("#q", "bulk14")
    assert page.locator(".result").count() == 10  # BULK140..149
    page.fill("#q", "zzz")
    assert "Nothing matches" in page.inner_text("#results")


def test_unknown_sticker_explains_and_offers_search(browser):
    page = open_page(browser, BORROW, {"i": "NOPE99"})
    page.wait_for_selector(".page-title")
    assert "no item called NOPE99" in page.inner_text(".lede")


def test_hostile_text_in_the_sheet_is_shown_not_run(browser):
    page = open_page(browser, BORROW, {"i": "XSS1"})
    page.wait_for_selector(".serial")
    page.click("text=What's in the kit")
    page.wait_for_timeout(200)
    assert page.evaluate("window.__pwned") is None
    assert "<img" in page.inner_text(".model")
    assert page.locator("img").count() == 0


def test_desktop_width_has_no_errors(browser):
    page = open_page(browser, BORROW, width=1280)
    page.wait_for_selector(".serial")
    assert page.errors == []


# ------------------------------------------------------------------- admin page
def test_admin_list_filters_and_verify(browser):
    page = open_page(browser, ADMIN, width=1150)
    page.wait_for_selector("tr.row")
    assert page.locator("tr.row").count() == 4  # retired hidden by default
    page.check("#fRetired")
    assert page.locator("tr.row").count() == 5
    page.uncheck("#fRetired")
    page.select_option("#fType", "SSD")
    assert page.locator("tr.row").count() == 1
    page.select_option("#fType", "")
    page.check("input.sel[data-id='PF69N3H1']")
    page.check("input.sel[data-id='LOCK1']")
    page.click("#verifySel")
    page.wait_for_timeout(150)
    assert sorted(calls(page, "verifyItems")[-1]) == ["LOCK1", "PF69N3H1"]
    assert page.errors == []


def test_admin_log_move_and_add_item(browser):
    page = open_page(browser, ADMIN, width=1150)
    page.wait_for_selector("tr.row")
    page.click("tr.row[data-id='SSD1'] td:nth-child(2)")
    page.select_option("#mHolder", "In a laptop")
    assert page.is_visible("#ssdHint")
    page.select_option("#mHolder", "Lvl 3 Lab")
    page.click("#saveMove")
    page.wait_for_timeout(150)
    assert calls(page, "logMove")[-1]["holder"] == "Lvl 3 Lab"
    page.keyboard.press("Escape")
    page.wait_for_timeout(250)
    page.click("#add")
    page.fill("#aId", "NEW-01")
    page.select_option("#aType", "Accessory")
    page.select_option("#aHolder", "Melissa")
    page.click("#saveAdd")
    page.wait_for_timeout(150)
    added = calls(page, "saveItem")[-1]
    assert added["isNew"] is True and added["id"] == "NEW-01" and added["startHolder"] == "Melissa"
    assert page.errors == []


def test_non_admin_sees_view_only(browser):
    page = open_page(browser, ADMIN, {"admin": False}, width=1150)
    page.wait_for_selector("tr.row")
    assert "View only" in page.inner_text("#banner")
    assert page.is_hidden("#add")
    assert page.locator("input.sel").count() == 0
    page.click("tr.row[data-id='PF69N3H1'] td:nth-child(1)")
    page.wait_for_timeout(150)
    assert page.locator("#saveMove").count() == 0


def test_admin_escapes_hostile_text(browser):
    page = open_page(browser, ADMIN, width=1150)
    page.wait_for_selector("tr.row")
    page.click("tr.row[data-id='XSS1'] td:nth-child(2)")
    page.wait_for_timeout(200)
    assert page.evaluate("window.__pwned") is None


def test_empty_item_list_says_so(browser):
    page = open_page(browser, BORROW, {"i": "", "emptyList": True})
    page.wait_for_selector("#results")
    assert "no items yet" in page.inner_text("#results")


def test_search_load_failure_is_visible_with_retry(browser):
    page = open_page(browser, BORROW, {"i": "", "failSearch": True})
    page.wait_for_selector("#retry")
    assert "Can't load the item list" in page.inner_text(".page-title")
    assert "Service unavailable" in page.inner_text(".lede")


def test_no_answer_from_server_lets_you_try_again(browser):
    page = open_page(browser, BORROW, {"hang": True})
    page.clock.install()
    page.wait_for_selector("#nameSel")
    page.select_option("#nameSel", "Melissa")
    page.click("#go")
    assert page.inner_text("#go") == "Saving…"
    page.clock.run_for(31000)
    assert "No answer from the server" in page.inner_text("#err")
    assert not page.is_disabled("#go")
