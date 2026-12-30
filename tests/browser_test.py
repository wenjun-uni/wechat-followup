"""Run a local Chromium check with Python 3.12 and Playwright."""
import os
from pathlib import Path
from playwright.sync_api import expect, sync_playwright


def check(page):
    errors = []
    page.on('pageerror', lambda exception: errors.append(str(exception)))
    page.set_default_timeout(10000)
    page.route('https://**/*', lambda route: route.abort())
    page.route('http://**/*', lambda route: route.abort())
    page.goto((Path(__file__).resolve().parents[1] / 'dist/index.html').as_uri())
    page.locator('#paste').fill('微信号,姓名\ndemo_one,甲\ndemo_one,重复\ndemo_two,乙')
    page.locator('#previewBtn').click()
    page.locator('#commit').click()
    expect(page.locator('#list button.item')).to_have_count(2)
    expect(page.locator('#list')).not_to_contain_text('重复')
    assert not errors, errors


if __name__ == '__main__':
    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True, executable_path=os.getenv('CHROMIUM_PATH') or None)
        try:
            check(browser.new_page(viewport={'width': 1280, 'height': 850}))
        finally:
            browser.close()
    print('Passed: Bundle the single file and check contact deduplication')
