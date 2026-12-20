"""
Weekly social media audience-count extractor.

Reads channel names and social media account URLs from an Excel workbook,
visits each supplied account page with Playwright, extracts visible
follower/subscriber counts, and writes the results to a new Excel workbook.

Note:
This implementation relies on publicly visible page text and may need
maintenance when social platforms change their page layouts or access rules.
"""

import openpyxl
import re
import random
import time
from datetime import datetime
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError


INPUT_FILE = "Socials Accounts.xlsx"
OUTPUT_FILE = "social_channels_followers.xlsx"

# Zero-based worksheet index: 0 selects the first worksheet.
SHEET_INDEX = 0

PLATFORMS = ["Youtube", "Tiktok", "Facebook", "X", "Instagram"]

MIN_DELAY = 3
MAX_DELAY = 7


def clean_url(url):
    """Normalize an account URL and return None for an empty value."""
    if not url:
        return None

    url = str(url).strip()

    if not url:
        return None

    if not url.startswith(("http://", "https://")):
        url = "https://" + url

    return url


def convert_number(value):
    """
    Convert abbreviated audience counts to integers.

    Examples:
        1.2K       -> 1200
        2.4M       -> 2400000
        1.5B       -> 1500000000
        2,450,000  -> 2450000
    """
    if not value:
        return None

    value = str(value).strip().replace(",", "").replace(" ", "")
    match = re.search(r"([\d.]+)([KkMmBb])?", value)

    if not match:
        return None

    number = float(match.group(1))
    suffix = match.group(2)

    multipliers = {
        "K": 1_000,
        "M": 1_000_000,
        "B": 1_000_000_000,
    }

    if suffix:
        number *= multipliers[suffix.upper()]

    return int(number)


def extract_number_from_text(text, platform):
    """Find a follower or subscriber count in the visible page text."""
    if not text:
        return None

    # Normalize whitespace while retaining spaces between words and numbers.
    text = " ".join(text.split())

    if platform == "Youtube":
        patterns = [
            r"([\d,.]+(?:\.\d+)?[KkMmBb]?)\s+subscribers?",
        ]
    else:
        patterns = [
            r"([\d,.]+(?:\.\d+)?[KkMmBb]?)\s+followers?",
        ]

    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            return convert_number(match.group(1))

    return None


def get_audience_count(page, url, platform):
    """Visit one account page and attempt to extract its audience count."""
    try:
        print(f"    Visiting {platform}: {url}")

        page.goto(
            url,
            wait_until="domcontentloaded",
            timeout=30000
        )

        # Allow time for dynamically rendered page content to appear.
        time.sleep(4)

        text = page.locator("body").inner_text(timeout=10000)
        number = extract_number_from_text(text, platform)

        if number is not None:
            print(f"    {platform}: {number:,}")
            return number, None

        return None, "Audience count not found on page"

    except PlaywrightTimeoutError:
        return None, "Page load timed out"

    except Exception as error:
        return None, str(error)[:150]


def main():
    """Process all populated channel rows and save an Excel results workbook."""
    print("Reading Excel file...")

    workbook = openpyxl.load_workbook(INPUT_FILE)
    worksheet = workbook.worksheets[SHEET_INDEX]

    # The source workbook has headers on Excel row 2.
    header_row = 2
    headers = {}

    for cell in worksheet[header_row]:
        if cell.value:
            headers[str(cell.value).strip()] = cell.column

    required_columns = ["Channel"] + PLATFORMS

    for column in required_columns:
        if column not in headers:
            raise ValueError(
                f"Column '{column}' was not found in row {header_row}"
            )

    output_workbook = openpyxl.Workbook()
    output_sheet = output_workbook.active
    output_sheet.title = worksheet.title

    output_headers = [
        "Channel",
        "Youtube",
        "Tiktok",
        "Facebook",
        "X",
        "Instagram",
        "Status",
        "Error Detail",
        "Timestamp"
    ]

    for column_number, header in enumerate(output_headers, start=1):
        output_sheet.cell(row=1, column=column_number, value=header)

    print("Starting browser...")

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=False)
        page = browser.new_page()

        output_row = 2

        # Source data begins on Excel row 3.
        for excel_row in range(header_row + 1, worksheet.max_row + 1):
            channel = worksheet.cell(
                excel_row,
                headers["Channel"]
            ).value

            if not channel:
                continue

            print()
            print("=" * 60)
            print(f"Channel: {channel}")
            print("=" * 60)

            output_sheet.cell(output_row, 1, channel)

            errors = []
            successful = 0
            attempted = 0

            for platform in PLATFORMS:
                url = worksheet.cell(
                    excel_row,
                    headers[platform]
                ).value

                column_number = output_headers.index(platform) + 1

                if not url:
                    output_sheet.cell(output_row, column_number, None)
                    continue

                attempted += 1
                clean = clean_url(url)

                try:
                    number, error = get_audience_count(
                        page,
                        clean,
                        platform
                    )

                    if number is not None:
                        output_sheet.cell(
                            output_row,
                            column_number,
                            number
                        )
                        successful += 1
                    else:
                        output_sheet.cell(output_row, column_number, None)
                        errors.append(f"{platform}: {error}")

                except Exception as error:
                    errors.append(f"{platform}: {str(error)[:150]}")

                # Pause after each account request.
                delay = random.uniform(MIN_DELAY, MAX_DELAY)
                print(f"    Waiting {delay:.1f} seconds...")
                time.sleep(delay)

            if attempted == 0:
                status = "No URLs"
            elif successful == attempted:
                status = "Success"
            elif successful > 0:
                status = "Partial"
            else:
                status = "Failed"

            output_sheet.cell(output_row, 7, status)
            output_sheet.cell(output_row, 8, "; ".join(errors)[:500])
            output_sheet.cell(
                output_row,
                9,
                datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            )

            output_row += 1

        browser.close()

    # The workbook is saved after all channel rows have been processed.
    output_workbook.save(OUTPUT_FILE)

    print()
    print("=" * 60)
    print("DONE")
    print(f"Output file: {OUTPUT_FILE}")
    print("=" * 60)


if __name__ == "__main__":
    main()
