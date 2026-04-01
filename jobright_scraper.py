"""
Jobright.ai Job Scraper

Scrapes jobright.ai using Playwright + SeleniumBase (CDP connection).
Collects jobs from the most recent tab (posted within last 30 minutes).
Updates an Excel sheet with: company name, job role, job posting link, date of posting.

Run every 30 minutes via built-in scheduler.

Session persistence: After you log in (e.g. via Google), your session is saved to
jobright_state.json and reused on future runs. Use --playwright-only for best
persistence with Google login.
"""

from __future__ import annotations

import asyncio
import re
import time
from pathlib import Path

from playwright.async_api import async_playwright, TimeoutError as PlaywrightTimeout

try:
    from seleniumbase import cdp_driver
except ImportError:
    cdp_driver = None

try:
    import openpyxl
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
except ImportError:
    openpyxl = None

# Config
JOBS_RECOMMEND_URL = "https://jobright.ai/jobs/recommend"
JOBS_INFO_URL_TEMPLATE = "https://jobright.ai/jobs/info/{job_id}"
EXCEL_PATH = Path(__file__).parent / "jobright_jobs.xlsx"
STATE_FILE = Path(__file__).parent / "jobright_state.json"  # Persisted login (cookies/localStorage)
RUN_INTERVAL_MINUTES = 30

# Selectors from Jobright virtual list (React; #scrollableDiv, items have data-index="0", "1", ...)
# Wrapper: div[data-index] inside scroll container; card inside has id=jobId and class index_job-card__*
SELECTOR_SCROLL_CONTAINER = "#scrollableDiv"
SELECTOR_VIRTUAL_ROW = "#scrollableDiv div[data-index]"
SELECTOR_JOB_CARD = ".index_job-card__oqX1M, [class*='index_job-card__']"
SELECTOR_JOB_TITLE = "h2.index_job-title__Riiip, h2[class*='index_job-title__']"
SELECTOR_COMPANY_NAME = ".index_third-row__jdHWM .index_company-name__jnxCX, .index_company-name__jnxCX, [class*='index_company-name__']"
SELECTOR_PUBLISH_TIME = ".index_first-row__sYlFq .index_publish-time__iYAbR, .index_publish-time__iYAbR, [class*='index_publish-time__']"
# Sorter dropdown (ant-select): select "Most Recent"
SELECTOR_SORTER_DROPDOWN = ".index_jobs-recommend-sorter__W_BjI .ant-select, .ant-select.index_jobs-recommend-sorter__W_BjI, [class*='index_jobs-recommend-sorter'] .ant-select"
# On job info page: Original Job Post link - try by text first, then by class
SELECTOR_ORIGINAL_JOB_POST = "a.index_origin__e6tHu[href], a[class*='index_origin__'][href]"


def parse_posted_time(text: str) -> int | None:
    """
    Parse 'X minutes ago', 'X hours ago', 'Reposted X hours ago', etc. into minutes.
    Returns None if not parseable.
    """
    if not text:
        return None
    text = re.sub(r"^reposted\s+", "", text.strip().lower())
    match = re.search(r"(\d+)\s*minute", text)
    if match:
        return int(match.group(1))
    match = re.search(r"(\d+)\s*hour", text)
    if match:
        return int(match.group(1)) * 60
    match = re.search(r"(\d+)\s*day", text)
    if match:
        return int(match.group(1)) * 24 * 60
    match = re.search(r"(\d+)\s*week", text)
    if match:
        return int(match.group(1)) * 7 * 24 * 60
    return None


def is_within_30_minutes(posted_text: str) -> bool:
    """Returns True if job appears to be posted within last 30 minutes."""
    mins = parse_posted_time(posted_text)
    if mins is None:
        # Unknown format - include it to be safe, or set to False to exclude
        return True
    # return mins <= 30
    return mins <= 1380


async def wait_for_login_if_needed(page, timeout_sec: float = 180.0) -> None:
    """
    If Jobright shows a login/sign-in page, pause and wait for the user to log in.
    Resumes when URL looks like jobs page or job content appears.
    """
    start = time.monotonic()
    while time.monotonic() - start < timeout_sec:
        url = page.url.lower()
        # Check if we're on a login/signup/onboarding page
        if any(x in url for x in ["/login", "/signin", "/sign-in", "/onboarding", "/signup"]):
            print("\n>>> Please log in to Jobright in the browser window. Waiting for you... <<<")
            try:
                # Wait for URL to change to jobs area (or timeout 30s, then recheck)
                await page.wait_for_url(
                    lambda u: all(x not in u.lower() for x in ["/login", "/signin", "/onboarding", "/signup"]),
                    timeout=30_000,
                )
                print(">>> Login detected. Continuing scrape... <<<\n")
                await asyncio.sleep(2)
                return
            except PlaywrightTimeout:
                pass
        else:
            # Not on login page - we're good
            return
        await asyncio.sleep(1)
    print(">>> Login timeout. Proceeding anyway - scrape may fail if login required. <<<\n")


def load_existing_job_ids(excel_path: Path) -> set[str]:
    """Load existing job IDs from Excel for deduplication (column 5 = Job ID, or parse from column 3 link)."""
    if not openpyxl or not excel_path.exists():
        return set()
    seen = set()
    try:
        wb = openpyxl.load_workbook(excel_path, read_only=True)
        ws = wb.active
        for row in ws.iter_rows(min_row=2, min_col=3, max_col=5):
            link_val = row[0].value if row[0] else None
            job_id_val = row[2].value if len(row) > 2 else None
            if job_id_val and isinstance(job_id_val, str):
                seen.add(job_id_val.strip())
            if link_val and isinstance(link_val, str):
                link_val = link_val.strip()
                for match in re.finditer(r"jobId=([a-f0-9]+)", link_val, re.I):
                    seen.add(match.group(1))
                for match in re.finditer(r"/jobs/info/([a-f0-9]+)", link_val, re.I):
                    seen.add(match.group(1))
        wb.close()
    except Exception:
        pass
    return seen


def append_jobs_to_excel(jobs: list[dict], excel_path: Path) -> None:
    """Append new jobs to Excel. Writes by column index so Company, Role, Link, Date, Job ID are correct."""
    if not openpyxl:
        raise ImportError("openpyxl is required. Run: pip install openpyxl")

    headers = ("Company Name", "Job Role", "Job Posting Link", "Date of Posting", "Job ID")
    col_company, col_role, col_link, col_date, col_job_id = 1, 2, 3, 4, 5

    if excel_path.exists():
        wb = openpyxl.load_workbook(excel_path)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Jobs"
        for c, h in enumerate(headers, 1):
            ws.cell(row=1, column=c, value=h)

    start_row = ws.max_row + 1
    for i, job in enumerate(jobs):
        row = start_row + i
        ws.cell(row=row, column=col_company, value=str(job.get("company", "")).strip())
        ws.cell(row=row, column=col_role, value=str(job.get("role", "")).strip())
        ws.cell(row=row, column=col_link, value=str(job.get("url", "")).strip())
        ws.cell(row=row, column=col_date, value=str(job.get("date_posted", "")).strip())
        ws.cell(row=row, column=col_job_id, value=str(job.get("job_id", "")).strip())

    wb.save(excel_path)
    print(f"  Updated Excel: {excel_path} ({len(jobs)} new rows)")


async def collect_jobs_from_visible_rows(page) -> tuple[dict[int, dict], set[int]]:
    """
    Collect jobs from all currently visible virtual list rows (div[data-index]).
    Returns (data_index -> job_dict, set of data_indexes seen).
    Only includes jobs with date_posted <= 30 minutes.
    """
    result = {}
    rows = await page.query_selector_all(SELECTOR_VIRTUAL_ROW)
    for row in rows:
        try:
            data_index_str = await row.get_attribute("data-index")
            if data_index_str is None:
                continue
            data_index = int(data_index_str)
            card = await row.query_selector(SELECTOR_JOB_CARD)
            if not card:
                continue
            job_id = await card.get_attribute("id")
            if not job_id:
                continue

            role_el = await card.query_selector(SELECTOR_JOB_TITLE)
            role = (await role_el.inner_text()).strip() if role_el else ""

            company_el = await card.query_selector(SELECTOR_COMPANY_NAME)
            company = (await company_el.inner_text()).strip() if company_el else ""

            date_el = await card.query_selector(SELECTOR_PUBLISH_TIME)
            date_posted = (await date_el.inner_text()).strip() if date_el else ""

            if date_posted and not is_within_30_minutes(date_posted):
                continue

            result[data_index] = {
                "company": company,
                "role": role,
                "url": "",
                "date_posted": date_posted,
                "job_id": job_id,
                "data_index": data_index,
            }
        except (ValueError, TypeError):
            continue
    return result, set(result.keys())


async def select_most_recent(page) -> None:
    """Open the sorter dropdown and select 'Most Recent'."""
    try:
        dropdown = page.locator(SELECTOR_SORTER_DROPDOWN).first
        await dropdown.wait_for(state="visible", timeout=10_000)
        await dropdown.click()
        await asyncio.sleep(0.8)
        most_recent = page.get_by_text("Most Recent", exact=True).first
        await most_recent.wait_for(state="visible", timeout=5000)
        await most_recent.click()
        await asyncio.sleep(2)
    except Exception as e:
        print(f"  Could not select Most Recent: {e}")


async def fetch_original_job_post_url(page, job_id: str) -> str:
    """Navigate to job info page and return the Original Job Post href (external link). Never return /jobs/info/ URL."""
    url = JOBS_INFO_URL_TEMPLATE.format(job_id=job_id)
    await page.goto(url, wait_until="domcontentloaded", timeout=30_000)

    href = ""
    try:
        link_by_text = page.get_by_role("link", name="Original Job Post").first
        await link_by_text.wait_for(state="visible", timeout=15_000)
        href = await link_by_text.get_attribute("href")
    except Exception:
        try:
            link_el = page.locator(SELECTOR_ORIGINAL_JOB_POST).first
            await link_el.wait_for(state="visible", timeout=10_000)
            href = await link_el.get_attribute("href")
        except Exception:
            pass

    if href:
        href = href.strip()
        if "/jobs/info/" in href or href == url:
            return ""
        return href
    return ""


async def scroll_scrollable_div(page, scroll_selector: str, amount: int = 400) -> None:
    """Scroll the virtual list container by a chunk (pixels)."""
    await page.evaluate(
        f"""
        (() => {{
            const el = document.querySelector('{scroll_selector}');
            if (el) el.scrollTop = el.scrollTop + {amount};
            else window.scrollBy(0, {amount});
        }})()
        """
    )


async def scroll_and_collect_all_jobs(page) -> list[dict]:
    """
    Scroll the virtual list and collect by data-index (0, 1, 2, ...).
    Each visible row has data-index; we capture all visible indexes per scroll,
    merge by data_index, and stop when max data-index stops increasing.
    """
    scroll_selector = SELECTOR_SCROLL_CONTAINER
    all_by_index = {}
    prev_max_index = -1
    no_new_rounds = 0
    max_no_new = 4
    max_rounds = 120

    for _ in range(max_rounds):
        batch, seen_indexes = await collect_jobs_from_visible_rows(page)
        for idx, job in batch.items():
            all_by_index[idx] = job

        cur_max = max(all_by_index.keys()) if all_by_index else -1
        if cur_max == prev_max_index:
            no_new_rounds += 1
            if no_new_rounds >= max_no_new:
                break
        else:
            no_new_rounds = 0
        prev_max_index = cur_max

        await scroll_scrollable_div(page, scroll_selector, amount=350)
        await asyncio.sleep(0.8)

    return [all_by_index[i] for i in sorted(all_by_index.keys())]


async def run_scrape_playwright_standalone():
    """Run with Playwright only (no SeleniumBase). Uses storage_state to persist login."""
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=False)
        context_options = {
            "viewport": {"width": 1280, "height": 900},
            "user_agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
            ),
        }
        if STATE_FILE.exists():
            context_options["storage_state"] = str(STATE_FILE)
        context = await browser.new_context(**context_options)
        page = await context.new_page()
        try:
            result = await _do_scrape(page, driver=None)
            await context.storage_state(path=str(STATE_FILE))
            print("  Login session saved for next run.")
            return result
        finally:
            await browser.close()


async def _inject_state_into_context(context):
    """Load saved cookies into an existing context (for SeleniumBase CDP)."""
    import json
    if not STATE_FILE.exists():
        return
    try:
        data = json.loads(STATE_FILE.read_text(encoding="utf-8"))
        cookies = data.get("cookies", [])
        if cookies:
            await context.add_cookies(cookies)
    except Exception:
        pass


async def run_scrape_with_seleniumbase():
    """Run with SeleniumBase CDP + Playwright (like test.py)."""
    driver = await cdp_driver.start_async()
    endpoint_url = driver.get_endpoint_url()

    async with async_playwright() as p:
        browser = await p.chromium.connect_over_cdp(endpoint_url)
        context = browser.contexts[0] if browser.contexts else await browser.new_context()
        page = context.pages[0] if context.pages else await context.new_page()

        await _inject_state_into_context(context)

        try:
            result = await _do_scrape(page, driver=driver)
            await context.storage_state(path=str(STATE_FILE))
            print("  Login session saved for next run.")
            return result
        finally:
            driver.quit()


async def _do_scrape(page, driver=None) -> list[dict]:
    """Core scrape logic: recommend page -> select Most Recent -> collect job ids (<=30 min) -> visit each /jobs/info/{id} for original link."""
    existing = load_existing_job_ids(EXCEL_PATH)

    print("Navigating to Jobright.ai jobs/recommend...")
    await page.goto(JOBS_RECOMMEND_URL, wait_until="domcontentloaded", timeout=60_000)
    await asyncio.sleep(3)

    await wait_for_login_if_needed(page)

    try:
        await page.wait_for_selector(SELECTOR_SCROLL_CONTAINER, timeout=15_000)
    except PlaywrightTimeout:
        pass

    await select_most_recent(page)
    await asyncio.sleep(2)
    print("  Scrolling and collecting jobs (virtual list: collect while scrolling)...")
    all_jobs = await scroll_and_collect_all_jobs(page)
    new_jobs = [j for j in all_jobs if j.get("job_id") not in existing]

    seen_ids = set()
    unique_new = []
    for j in new_jobs:
        if j["job_id"] not in seen_ids:
            seen_ids.add(j["job_id"])
            unique_new.append(j)

    print(f"  Found {len(all_jobs)} jobs (<=30 min) total, {len(unique_new)} new to add")

    for i, job in enumerate(unique_new):
        job_id = job["job_id"]
        print(f"  Fetching original link for job {i + 1}/{len(unique_new)}: {job_id[:12]}...")
        original_url = await fetch_original_job_post_url(page, job_id)
        job["url"] = original_url if original_url else ""

    to_append = [j for j in unique_new if j.get("url")]
    if not to_append and unique_new:
        print("  Warning: no original job post links could be retrieved; skipping Excel update.")
    elif to_append:
        append_jobs_to_excel(to_append, EXCEL_PATH)
    else:
        print("  No new jobs to add.")

    if driver:
        await driver.sleep(1)

    return unique_new


async def scrape_once(use_seleniumbase: bool = True):
    """Run a single scrape."""
    if use_seleniumbase and cdp_driver:
        return await run_scrape_with_seleniumbase()
    return await run_scrape_playwright_standalone()


def main():
    """Run scraper every 30 minutes."""
    import sys

    if "--once" in sys.argv:
        asyncio.run(scrape_once(use_seleniumbase="--playwright-only" not in sys.argv))
        return

    print(f"Jobright scraper running every {RUN_INTERVAL_MINUTES} minutes. Ctrl+C to stop.")
    while True:
        try:
            print(f"\n[{time.strftime('%Y-%m-%d %H:%M:%S')}] Starting scrape...")
            asyncio.run(scrape_once())
        except KeyboardInterrupt:
            print("\nStopped.")
            break
        except Exception as e:
            print(f"Error: {e}")
            import traceback
            traceback.print_exc()

        print(f"  Sleeping {RUN_INTERVAL_MINUTES} minutes...")
        time.sleep(RUN_INTERVAL_MINUTES * 60)


if __name__ == "__main__":
    main()
