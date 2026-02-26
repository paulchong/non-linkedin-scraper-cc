#!/usr/bin/env python3
"""
LinkedIn Profile Scraper using Playwright and Claude for data extraction.
Reads profile URLs from an Excel spreadsheet and writes extracted data back.
Requires manual login to both LinkedIn and Claude.
"""

import json
import re
import sys
import time
from datetime import datetime
from pathlib import Path
from shutil import copy2

import openpyxl
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError


# Configuration
INPUT_SPREADSHEET = "profile-list.xlsx"
URL_COLUMN = "H"  # Column containing LinkedIn URLs
URL_COLUMN_HEADER = "Person LinkedIn URL"

# Fields to extract and their column headers
EXTRACTED_FIELDS = [
    "full_name",
    "current_title",
    "current_employer",
    "current_location",
    "prev_title",
    "prev_employer",
    "current_start_date",
    "followers_connections",
]

EXTRACTION_PROMPT = """Please extract the following fields from this LinkedIn profile screenshot and return the result as a JSON object only, with no additional text:
- full_name
- current_title
- current_employer
- current_location
- prev_title (most recent past role title)
- prev_employer (most recent past employer)
- current_start_date (approximate start date at current company)
- followers_connections (number of followers or connections if visible)
Use null for any fields not visible in the screenshot."""


def get_output_filename(timestamp):
    """Generate output filename with timestamp."""
    return f"profile-list_enriched_{timestamp}.xlsx"


def sanitize_name(name):
    """Convert a person's name to a safe filename stem."""
    name = name.strip().lower()
    name = name.replace(" ", "_")
    name = re.sub(r"[^a-z0-9_]", "", name)
    return name


def load_spreadsheet(filepath):
    """Load the spreadsheet and return workbook and worksheet."""
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active
    return wb, ws


def get_profile_urls(ws):
    """Extract profile URLs from the worksheet. Returns list of (row_number, url) tuples."""
    url_col_idx = openpyxl.utils.column_index_from_string(URL_COLUMN)
    urls = []

    for row in range(2, ws.max_row + 1):  # Skip header row
        url = ws.cell(row=row, column=url_col_idx).value
        if url and url.strip():
            urls.append((row, url.strip()))

    return urls


def add_output_columns(ws):
    """Add new columns for extracted fields. Returns dict mapping field name to column index."""
    # Find the first empty column
    start_col = ws.max_column + 1

    field_columns = {}
    for i, field in enumerate(EXTRACTED_FIELDS):
        col_idx = start_col + i
        ws.cell(row=1, column=col_idx, value=field)
        field_columns[field] = col_idx

    return field_columns


def write_profile_data(ws, row, field_columns, data):
    """Write extracted profile data to the worksheet row."""
    for field, col_idx in field_columns.items():
        value = data.get(field) if data else None
        ws.cell(row=row, column=col_idx, value=value)


def wait_for_linkedin_login(page, timeout_ms=120000):
    """Wait until URL no longer contains /login or /checkpoint."""
    print("Waiting for manual login... (you have 120 seconds)")
    try:
        page.wait_for_function(
            """() => {
                const url = window.location.href;
                return !url.includes('/login') && !url.includes('/checkpoint');
            }""",
            timeout=timeout_ms
        )
        print("Login detected, continuing...")
        return True
    except PlaywrightTimeoutError:
        print("ERROR: Login timeout exceeded")
        return False


def wait_for_claude_login(page, timeout_ms=120000):
    """Wait until user has logged into Claude."""
    print("Waiting for Claude login... (you have 120 seconds)")
    try:
        page.wait_for_function(
            """() => {
                const url = window.location.href;
                // After login, URL should be claude.ai/new or claude.ai/chat or similar
                return url.includes('claude.ai') &&
                       !url.includes('/login') &&
                       !url.includes('/oauth');
            }""",
            timeout=timeout_ms
        )
        print("Claude login detected, continuing...")
        return True
    except PlaywrightTimeoutError:
        print("ERROR: Claude login timeout exceeded")
        return False


def scroll_page_slowly(page, increments=4, pause_seconds=1):
    """Scroll down the page in increments with pauses."""
    total_height = page.evaluate("document.body.scrollHeight")
    scroll_step = total_height // increments

    for i in range(increments):
        scroll_position = scroll_step * (i + 1)
        page.evaluate(f"window.scrollTo(0, {scroll_position})")
        time.sleep(pause_seconds)

    # Scroll back to top for full-page screenshot
    page.evaluate("window.scrollTo(0, 0)")
    time.sleep(0.5)


def upload_screenshot_to_claude(page, screenshot_path):
    """Upload the screenshot file to Claude."""
    # Find the file input element
    file_input = page.locator('input[type="file"]').first
    file_input.set_input_files(screenshot_path)
    time.sleep(3)  # Wait for upload to process


def send_prompt_to_claude(page, prompt):
    """Type and submit the prompt to Claude."""
    # Claude uses a contenteditable div for input
    input_selector = 'div[contenteditable="true"], textarea[placeholder*="message" i], div.ProseMirror'

    input_element = page.locator(input_selector).first
    input_element.wait_for(state="visible", timeout=10000)

    # Click to focus
    input_element.click()
    time.sleep(0.5)

    # Type the prompt (use fill for contenteditable or type for more reliability)
    input_element.fill(prompt)
    time.sleep(0.5)

    # Find and click the send button
    send_button = page.locator('button[aria-label*="Send" i], button:has(svg[viewBox="0 0 24 24"]):not([disabled]), button[type="submit"]').first
    send_button.wait_for(state="visible", timeout=5000)
    send_button.click()


def wait_for_claude_response(page, timeout_seconds=90):
    """Wait for Claude to finish generating the response."""
    start_time = time.time()
    last_content = ""
    stable_count = 0
    required_stable_checks = 3

    while time.time() - start_time < timeout_seconds:
        # Check if stop button exists (still generating)
        stop_button = page.locator('button[aria-label*="Stop" i], button:has-text("Stop")')

        if stop_button.count() > 0:
            try:
                if stop_button.first.is_visible():
                    stable_count = 0
                    time.sleep(1)
                    continue
            except Exception:
                pass

        # Get current response content - Claude uses different selectors
        response_elements = page.locator('[data-is-streaming], .font-claude-message, .prose, [class*="message"][class*="assistant"]')
        if response_elements.count() > 0:
            try:
                current_content = response_elements.last.inner_text()

                if current_content == last_content and current_content:
                    stable_count += 1
                    if stable_count >= required_stable_checks:
                        return True
                else:
                    stable_count = 0
                    last_content = current_content
            except Exception:
                pass

        time.sleep(1)

    return True


def extract_claude_response(page):
    """Extract the last response text from Claude."""
    # Try various selectors for Claude's response container
    selectors = [
        '[data-is-streaming="false"]',
        '.font-claude-message',
        '[class*="message"][class*="assistant"] .prose',
        '.prose:last-of-type',
        '[class*="response"]',
    ]

    for selector in selectors:
        response_elements = page.locator(selector)
        if response_elements.count() > 0:
            try:
                text = response_elements.last.inner_text()
                if text and len(text) > 10:  # Ensure we have meaningful content
                    return text
            except Exception:
                continue

    # Fallback: get all text from the main content area
    try:
        main_content = page.locator('main, [role="main"]').first
        return main_content.inner_text()
    except Exception:
        pass

    return None


def parse_json_from_response(response_text):
    """Parse JSON from the response, handling various formats."""
    if not response_text:
        return None

    # Try to extract JSON from markdown code fences
    json_match = re.search(r'```(?:json)?\s*\n?([\s\S]*?)\n?```', response_text)
    if json_match:
        json_str = json_match.group(1).strip()
    else:
        # Try to handle "JSON" prefix (case-insensitive)
        json_match = re.search(r'^json\s*\n?([\s\S]*)', response_text, re.IGNORECASE)
        if json_match:
            json_str = json_match.group(1).strip()
        else:
            # Try to find JSON object in the text
            json_match = re.search(r'\{[\s\S]*\}', response_text)
            if json_match:
                json_str = json_match.group(0).strip()
            else:
                json_str = response_text.strip()

    try:
        return json.loads(json_str)
    except json.JSONDecodeError:
        return None


def start_new_chat(page):
    """Start a new Claude conversation by navigating to /new."""
    page.goto("https://claude.ai/new", wait_until="load")
    time.sleep(2)
    return True


def process_single_profile(linkedin_page, claude_page, profile_url, screenshot_path):
    """Process a single LinkedIn profile and return extracted data."""
    # Navigate to profile
    linkedin_page.goto(profile_url, wait_until="load")
    linkedin_page.wait_for_load_state("load", timeout=30000)
    time.sleep(3)

    # Scroll to load lazy content
    scroll_page_slowly(linkedin_page)

    # Take screenshot
    linkedin_page.screenshot(path=str(screenshot_path), full_page=True)

    # Start new chat in Claude
    start_new_chat(claude_page)
    time.sleep(2)

    # Upload screenshot
    upload_screenshot_to_claude(claude_page, str(screenshot_path))

    # Send prompt
    send_prompt_to_claude(claude_page, EXTRACTION_PROMPT)

    # Wait for response
    time.sleep(3)
    wait_for_claude_response(claude_page)

    # Extract response
    response_text = extract_claude_response(claude_page)

    # Parse JSON
    return parse_json_from_response(response_text)


def main():
    print("=" * 60)
    print("LinkedIn Profile Scraper with Claude")
    print("=" * 60)

    script_dir = Path(__file__).parent
    input_path = script_dir / INPUT_SPREADSHEET
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_filename = get_output_filename(timestamp)
    output_path = script_dir / output_filename
    screenshots_folder = script_dir / f"screenshots_{timestamp}"
    screenshots_folder.mkdir(exist_ok=True)

    # Load and prepare spreadsheet
    print(f"\n[Setup] Loading spreadsheet: {INPUT_SPREADSHEET}")
    if not input_path.exists():
        print(f"ERROR: Spreadsheet not found: {input_path}")
        return

    # Copy to output file
    copy2(input_path, output_path)
    wb, ws = load_spreadsheet(output_path)

    # Get profile URLs
    profile_urls = get_profile_urls(ws)
    print(f"Found {len(profile_urls)} profile URLs to process")

    if not profile_urls:
        print("No URLs found. Exiting.")
        return

    # Add output columns
    field_columns = add_output_columns(ws)
    print(f"Added columns for: {', '.join(EXTRACTED_FIELDS)}")

    with sync_playwright() as p:
        # Launch browser
        print("\n[Step 1] Launching Chrome browser...")
        browser = p.chromium.launch(headless=False, channel="chrome")
        context = browser.new_context(viewport={"width": 1280, "height": 900})
        linkedin_page = context.new_page()

        # Navigate to LinkedIn login
        print("\n[Step 2] Navigating to LinkedIn login page...")
        linkedin_page.goto("https://www.linkedin.com/login", wait_until="load")
        time.sleep(2)

        # Wait for manual login
        print("\n[Step 3] Please log in to LinkedIn manually...")
        if not wait_for_linkedin_login(linkedin_page):
            browser.close()
            return

        # Open Claude in new tab
        print("\n[Step 4] Opening Claude...")
        claude_page = context.new_page()
        claude_page.goto("https://claude.ai/login", wait_until="load")
        time.sleep(2)

        # Wait for Claude login
        print("\n[Step 5] Please log in to Claude manually...")
        if not wait_for_claude_login(claude_page):
            browser.close()
            return

        time.sleep(2)

        # Process each profile
        print("\n[Step 6] Processing profiles...")
        print("-" * 60)

        for idx, (row, url) in enumerate(profile_urls, 1):
            print(f"\n[{idx}/{len(profile_urls)}] Row {row}: {url}")

            try:
                first_name = ws.cell(row=row, column=1).value or ""
                last_name  = ws.cell(row=row, column=2).value or ""
                safe_name  = sanitize_name(f"{first_name} {last_name}")
                named_shot = screenshots_folder / f"{safe_name}_{row:04d}.png"

                data = process_single_profile(
                    linkedin_page, claude_page, url, named_shot
                )

                if data:
                    print(f"  Extracted: {data.get('full_name', 'Unknown')}")
                    write_profile_data(ws, row, field_columns, data)
                else:
                    print("  WARNING: Could not extract data")
                    write_profile_data(ws, row, field_columns, None)

                # Save after each profile in case of crash
                wb.save(output_path)

            except Exception as e:
                print(f"  ERROR: {e}")
                write_profile_data(ws, row, field_columns, None)
                wb.save(output_path)

            # Brief pause between profiles
            time.sleep(2)

        # Final save
        wb.save(output_path)
        print("\n" + "-" * 60)
        print(f"\nResults saved to: {output_filename}")

        print("\n" + "=" * 60)
        print("Script complete.")

        # Build profile manifest for review app
        profiles = []
        for row, url in profile_urls:
            first = ws.cell(row=row, column=1).value or ""
            last  = ws.cell(row=row, column=2).value or ""
            safe  = sanitize_name(f"{first} {last}")
            profiles.append({"row": row, "screenshot": f"{safe}_{row:04d}.png"})

        state = {
            "spreadsheet": str(output_path),
            "screenshots_folder": str(screenshots_folder),
            "current_index": 0,
            "profiles": profiles,
        }
        with open(script_dir / "review_state.json", "w") as f:
            json.dump(state, f, indent=2)

        browser.close()

        import subprocess
        import webbrowser
        subprocess.Popen([sys.executable, str(script_dir / "review.py")])
        time.sleep(2)          # allow Flask to start
        webbrowser.open("http://localhost:5001")


if __name__ == "__main__":
    main()
