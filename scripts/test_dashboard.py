from pathlib import Path
import json
import sys

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "vendor" / "python"))
from playwright.sync_api import sync_playwright

results = {}
with sync_playwright() as playwright:
    browser = playwright.chromium.launch(headless=True)
    context = browser.new_context(viewport={"width": 1440, "height": 1000}, accept_downloads=True, ignore_https_errors=True)
    page = context.new_page()
    errors = []
    page.on("pageerror", lambda error: errors.append(str(error)))
    page.goto((ROOT / "index.html").as_uri(), wait_until="domcontentloaded")
    page.wait_for_selector("#metric-grants:text-is('341')")
    assert page.evaluate("MISSION_DATA.metadata.source") == "ME Distributions Graphs 2005 - 2026_KD.xlsx"
    assert page.evaluate("MISSION_DATA.disbursements.filter(r => r.area === 'N').length") == 109
    assert page.evaluate("MISSION_DATA.disbursements.some(r => r.area === 'G')") is False
    assert page.locator("#metric-total").inner_text() == "$508,446"
    assert page.locator("#metric-organizations").inner_text() == "97"
    assert page.locator("#time-chart .chart-bar").count() > 0
    assert page.locator("#record-table-body tr").count() == 20
    assert page.locator("#region-buttons button").count() == 3
    assert page.locator("#region-chart .region-row").count() == 3
    national_label = page.locator("#region-chart [data-only-region='N']")
    assert national_label.locator("br").count() == 1
    assert national_label.evaluate("label => label.scrollWidth <= label.clientWidth")
    assert page.locator("#time-legend span").count() == 3
    assert page.locator("[data-metric='amount']").inner_text() == "Funding"
    assert page.locator("[data-metric='count']").inner_text() == "Number of disbursements"
    assert "unassigned" not in page.locator("body").inner_text().lower()
    results["initial_render"] = "passed"

    assert page.locator("#mission-endowment-history").is_hidden()
    page.locator("#read-more").click()
    assert page.locator("#read-more").get_attribute("aria-expanded") == "true"
    assert page.locator("#read-more").inner_text() == "Read Less"
    assert page.locator("#mission-endowment-history").is_visible()
    page.locator("#read-more").click()
    assert page.locator("#read-more").get_attribute("aria-expanded") == "false"
    assert page.locator("#mission-endowment-history").is_hidden()
    results["read_more_toggle"] = "passed"

    page.locator("[data-metric='count']").click()
    assert page.locator("[data-metric='count']").get_attribute("aria-pressed") == "true"
    assert page.locator("#time-chart-title").inner_text() == "Number of disbursements"
    page.locator("[data-time-view='cumulative']").click()
    assert page.locator("#time-chart-title").inner_text() == "Number of disbursements"
    assert page.locator("#time-chart .chart-point").count() == 22
    page.locator("[data-metric='amount']").click()
    page.locator("[data-time-view='annual']").click()
    results["metric_and_time_toggles"] = "passed"

    page.locator("#year-from").select_option("2025")
    assert page.locator("#metric-grants").inner_text() == str(page.evaluate("MISSION_DATA.disbursements.filter(r => r.year >= 2025).length"))
    page.locator("#year-to").select_option("2025")
    assert page.locator("#metric-grants").inner_text() == str(page.evaluate("MISSION_DATA.disbursements.filter(r => r.year === 2025).length"))
    page.locator("#reset-filters").click()
    results["year_filters_and_reset"] = "passed"

    page.locator("#country-filter").select_option("Tanzania")
    assert page.locator("#metric-grants").inner_text() == str(page.evaluate("MISSION_DATA.disbursements.filter(r => r.country === 'Tanzania').length"))
    page.locator("#reset-filters").click()
    page.locator("#search-filter").fill("Moscow Food Bank")
    expected = page.evaluate("MISSION_DATA.disbursements.filter(r => [r.organization,r.action,r.country,r.state,r.city,r.year].filter(Boolean).join(' ').toLocaleLowerCase().includes('moscow food bank')).length")
    assert page.locator("#metric-grants").inner_text() == str(expected)
    page.locator("#reset-filters").click()
    results["country_and_search_filters"] = "passed"

    for area in ["L", "R", "N"]:
        page.locator(f"#region-buttons [data-region='{area}']").click()
    assert page.locator("#metric-grants").inner_text() == "0"
    page.locator("#reset-filters").click()
    page.locator("#region-chart [data-only-region='L']").click()
    assert page.locator("#region-buttons [data-region='L']").get_attribute("aria-pressed") == "true"
    assert page.locator("#region-buttons [data-region='N']").get_attribute("aria-pressed") == "false"
    page.locator("#reset-filters").click()
    results["region_filters"] = "passed"

    page.locator("#time-chart .chart-bar").first.click()
    assert page.locator("#year-from").input_value() == "2005"
    assert page.locator("#year-to").input_value() == "2005"
    page.locator("#reset-filters").click()
    results["chart_linked_filter"] = "passed"
    page.locator("#time-chart .chart-bar").first.focus()
    page.keyboard.press("Enter")
    assert page.locator("#year-from").input_value() == "2005"
    page.locator("#reset-filters").click()
    results["chart_keyboard_filter"] = "passed"

    page.locator("#organization-table-body .org-button").first.click()
    assert page.locator("#organization-dialog").evaluate("dialog => dialog.open")
    assert page.locator("#dialog-table-body tr").count() > 0
    assert "disbursements" in page.locator("#dialog-summary span").first.inner_text()
    page.locator("#dialog-close").click()
    page.locator("#toggle-organizations").click()
    assert page.locator("#organization-table-body tr").count() == 97
    single_organization = page.evaluate("Object.entries(MISSION_DATA.disbursements.reduce((counts, record) => { counts[record.organization] = (counts[record.organization] || 0) + 1; return counts; }, {})).find(([, count]) => count === 1)[0]")
    page.locator("#search-filter").fill(single_organization)
    page.locator("#organization-table-body .org-button").first.click()
    assert page.locator("#dialog-summary span").first.inner_text() == "1 disbursement"
    page.locator("#dialog-close").click()
    page.locator("#reset-filters").click()
    results["organization_details_and_table"] = "passed"

    page.locator("#records-next").click()
    assert "Showing 21–40 of 341 records" == page.locator("#record-range").inner_text()
    page.locator("#records-previous").click()
    with page.expect_download() as download_info:
        page.locator("#download-csv").click()
    download = download_info.value
    csv_path = ROOT / "validation" / "filtered-export.csv"
    download.save_as(csv_path)
    lines = csv_path.read_text(encoding="utf-8-sig").splitlines()
    assert len(lines) == 342
    results["pagination_and_csv"] = "passed"

    assert page.locator("#map-table-body tr").count() > 0
    assert page.locator("#unmapped-note").inner_text().startswith("1 selected record")
    assert page.evaluate("document.documentElement.scrollWidth <= window.innerWidth")
    page.screenshot(path=ROOT / "validation" / "dashboard-desktop.png", full_page=True)
    results["map_and_desktop_layout"] = "passed"

    page.add_script_tag(path=str(ROOT / "vendor" / "axe.min.js"))
    accessibility = page.evaluate("async () => await axe.run(document, {runOnly: {type: 'tag', values: ['wcag2a','wcag2aa','wcag21aa']}})")
    (ROOT / "validation" / "accessibility.json").write_text(json.dumps(accessibility["violations"], indent=2), encoding="utf-8")
    results["accessibility_violations"] = len(accessibility["violations"])

    mobile = context.new_page()
    mobile.set_viewport_size({"width": 390, "height": 844})
    mobile.goto((ROOT / "index.html").as_uri(), wait_until="domcontentloaded")
    mobile.wait_for_selector("#metric-grants:text-is('341')")
    assert mobile.evaluate("document.documentElement.scrollWidth <= window.innerWidth")
    mobile.screenshot(path=ROOT / "validation" / "dashboard-mobile.png", full_page=True)
    results["mobile_layout"] = "passed"
    mobile.add_script_tag(path=str(ROOT / "vendor" / "axe.min.js"))
    mobile_accessibility = mobile.evaluate("async () => await axe.run(document, {runOnly: {type: 'tag', values: ['wcag2a','wcag2aa','wcag21aa']}})")
    (ROOT / "validation" / "accessibility-mobile.json").write_text(json.dumps(mobile_accessibility["violations"], indent=2), encoding="utf-8")
    results["mobile_accessibility_violations"] = len(mobile_accessibility["violations"])

    fallback = context.new_page()
    fallback.route("**/vendor/leaflet.js", lambda route: route.abort())
    fallback.goto((ROOT / "index.html").as_uri(), wait_until="domcontentloaded")
    fallback.wait_for_selector("#metric-grants:text-is('341')")
    assert fallback.locator("#map-fallback").is_visible()
    assert fallback.locator("#map-table-body tr").count() > 0
    results["map_failure_fallback"] = "passed"
    results["javascript_errors"] = errors
    assert not errors
    browser.close()

(ROOT / "validation" / "results.json").write_text(json.dumps(results, indent=2), encoding="utf-8")
print(json.dumps(results, indent=2))
