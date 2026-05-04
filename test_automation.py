"""
===========================================================================
  Transliteration Accuracy Testing – Singlish to Sinhala
  -------------------------------------------------------
  This script automates testing of the Singlish-to-Sinhala transliteration
  tool at https://www.pixelssuite.com/chat-translator

  How it works:
    1. Reads test cases from an Excel file (.xlsx)
    2. Opens the transliteration website in a browser
    3. For each test case:
       - Types the Singlish input into the input box
       - Clicks the "Transliterate" button
       - Waits for the Sinhala output to appear
       - Captures the output and writes it back to Excel
       - Compares with expected output → PASS or FAIL
    4. Saves results to the same Excel file

  Usage:
    python test_automation.py --excel "Assignment 1 - Test cases.xlsx"
===========================================================================
"""

# ──────────────────────────────────────────────
#  IMPORTS
# ──────────────────────────────────────────────
from playwright.sync_api import sync_playwright   # Browser automation
import openpyxl                                    # Excel file handling
import argparse                                    # Command-line arguments
import time                                        # For delays
import re                                          # Regular expressions
import sys                                         # System utilities
import os                                          # File path operations


# ──────────────────────────────────────────────
#  DEFAULT SETTINGS
# ──────────────────────────────────────────────
DEFAULT_URL        = "https://www.pixelssuite.com/chat-translator"
DEFAULT_WAIT_MS    = 5000     # Wait 5 seconds after clicking Transliterate
DEFAULT_TYPE_DELAY = 80       # Typing speed: 80ms between each character
DEFAULT_SLOW_MO    = 200      # Slow-motion delay between browser actions
DEFAULT_RETRIES    = 8        # Max retries to read the output
DEFAULT_RETRY_WAIT = 1000     # Wait 1 second between retries


# ──────────────────────────────────────────────
#  HELPER FUNCTIONS
# ──────────────────────────────────────────────

def parse_arguments():
    """
    Parse command-line arguments provided by the user.
    This allows flexible configuration without editing the code.
    """
    parser = argparse.ArgumentParser(
        description="Singlish to Sinhala Transliteration Accuracy Tester"
    )
    parser.add_argument(
        "--excel",
        default="Assignment 1 - Test cases.xlsx",
        help="Path to the Excel file containing test cases"
    )
    parser.add_argument(
        "--url",
        default=DEFAULT_URL,
        help="URL of the transliteration website"
    )
    parser.add_argument(
        "--wait-ms",
        type=int,
        default=DEFAULT_WAIT_MS,
        help="Milliseconds to wait after clicking Transliterate (default: 5000)"
    )
    parser.add_argument(
        "--type-delay-ms",
        type=int,
        default=DEFAULT_TYPE_DELAY,
        help="Milliseconds between each keystroke when typing (default: 80)"
    )
    parser.add_argument(
        "--slow-mo-ms",
        type=int,
        default=DEFAULT_SLOW_MO,
        help="Slow-motion delay between browser actions in ms (default: 200)"
    )
    parser.add_argument(
        "--save-every",
        type=int,
        default=1,
        help="Save Excel after every N test cases (default: 1)"
    )
    parser.add_argument(
        "--keep-open",
        action="store_true",
        default=False,
        help="Keep the browser open after all tests finish"
    )
    return parser.parse_args()


def find_column_index(header_cells, column_name):
    """
    Find the column index (1-based) by matching the header name.
    Returns None if the column is not found.

    Example:
        find_column_index(["TC ID", "Input", "Expected output"], "Input")
        → returns 2
    """
    # Normalize the search name: lowercase, remove extra spaces
    target = column_name.strip().lower()

    for index, cell_value in enumerate(header_cells, start=1):
        if cell_value is not None:
            if str(cell_value).strip().lower() == target:
                return index
    return None


def ensure_column_exists(worksheet, header_row, header_cells, column_name):
    """
    Check if a column exists in the header row.
    If it doesn't exist, create it at the end.
    Returns the column index (1-based).
    """
    # First, try to find the column
    col_index = find_column_index(header_cells, column_name)

    if col_index is not None:
        return col_index

    # Column not found → create it at the end
    new_col = len(header_cells) + 1
    worksheet.cell(row=header_row, column=new_col).value = column_name
    header_cells.append(column_name)
    print(f"  ℹ Created missing column: '{column_name}' at column {new_col}")
    return new_col


def dismiss_cookie_banners(page):
    """
    Try to close any cookie consent or overlay banners.
    These can block interaction with the main page elements.
    """
    # Common button texts for cookie/consent banners
    button_names = ["Accept", "Accept all", "Accept All", "I Agree", "OK", "Got it"]

    for name in button_names:
        try:
            btn = page.get_by_role("button", name=name).first
            if btn.is_visible(timeout=1000):
                btn.click(timeout=2000)
                page.wait_for_timeout(500)
                print("  ℹ Dismissed overlay/cookie banner")
        except Exception:
            pass  # Button not found or not visible — that's fine


def clear_textarea(page, textarea_locator):
    """
    Clear the contents of a textarea element.
    Uses multiple methods to ensure the field is truly empty.
    """
    try:
        textarea_locator.click(timeout=2000)
        # Select all text and delete it
        page.keyboard.press("Control+A")
        page.keyboard.press("Backspace")
    except Exception:
        pass

    try:
        # Alternative: use fill to set empty string
        textarea_locator.fill("")
    except Exception:
        pass


def read_output_text(page, output_locator):
    """
    Read the transliterated Sinhala text from the output textarea.
    Tries multiple methods since different browsers/frameworks
    expose the value differently.
    """
    # Method 1: Try input_value() — works for <textarea> elements
    try:
        value = output_locator.input_value()
        if value and value.strip():
            return value.strip()
    except Exception:
        pass

    # Method 2: Try inner_text() — works for div-based outputs
    try:
        value = output_locator.inner_text()
        if value and value.strip():
            return value.strip()
    except Exception:
        pass

    # Method 3: Try text_content() — last resort
    try:
        value = output_locator.text_content()
        if value and value.strip():
            return value.strip()
    except Exception:
        pass

    return ""  # Nothing found


# ──────────────────────────────────────────────
#  MAIN TEST FUNCTION
# ──────────────────────────────────────────────

def run_tests():
    """
    Main function that orchestrates the entire testing process:
    1. Load Excel → 2. Open Browser → 3. Run Tests → 4. Save Results
    """
    # Configure console to handle Sinhala Unicode characters
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="backslashreplace")
    except Exception:
        pass

    # ── Step 1: Parse command-line arguments ──
    args = parse_arguments()

    # ── Step 2: Check if Excel file exists ──
    if not os.path.exists(args.excel):
        print(f"❌ Error: Excel file not found: '{args.excel}'")
        print("   Make sure the file path is correct and the file exists.")
        return

    # ── Step 3: Load the Excel workbook ──
    print(f"📂 Loading Excel file: {args.excel}")
    try:
        workbook = openpyxl.load_workbook(args.excel)
    except Exception as e:
        print(f"❌ Error reading Excel file: {e}")
        print("   Make sure the Excel file is closed before running the script!")
        return

    # Get the worksheet (handle the leading space in sheet name)
    if " Test cases" in workbook.sheetnames:
        worksheet = workbook[" Test cases"]
    else:
        worksheet = workbook.active
    print(f"📋 Using sheet: '{worksheet.title}'")

    # ── Step 4: Identify columns ──
    # Row 1 is always the header row
    HEADER_ROW = 1
    max_col = worksheet.max_column or 1
    header_cells = [
        worksheet.cell(row=HEADER_ROW, column=c).value
        for c in range(1, max_col + 1)
    ]

    print(f"📊 Found columns: {[str(h) for h in header_cells if h]}")

    # Find required columns
    input_col = find_column_index(header_cells, "Input")
    expected_col = find_column_index(header_cells, "Expected output")

    if input_col is None:
        print("❌ Error: Could not find 'Input' column in the Excel file.")
        print(f"   Available columns: {header_cells}")
        return

    if expected_col is None:
        print("⚠ Warning: 'Expected output' column not found. Status will be 'COLLECTED'.")

    # Ensure 'Actual output' and 'Status' columns exist (create if missing)
    actual_col = ensure_column_exists(worksheet, HEADER_ROW, header_cells, "Actual output")
    status_col = ensure_column_exists(worksheet, HEADER_ROW, header_cells, "Status")

    # Count how many data rows we have
    total_rows = (worksheet.max_row or 1) - HEADER_ROW
    print(f"📝 Found {total_rows} data rows to process")
    print("─" * 50)

    # ── Step 5: Launch the browser using Playwright ──
    with sync_playwright() as playwright:

        print("🌐 Launching browser...")
        browser = playwright.chromium.launch(
            headless=False,                    # Show the browser window
            slow_mo=max(0, args.slow_mo_ms)    # Slow down actions for visibility
        )
        page = browser.new_page()
        page.set_default_timeout(60000)  # 60 second timeout for all actions

        # ── Step 6: Navigate to the transliteration website ──
        print(f"🔗 Opening: {args.url}")
        try:
            page.goto(args.url, wait_until="domcontentloaded")
            # Wait for the page to fully load
            try:
                page.wait_for_load_state("networkidle", timeout=30000)
            except Exception:
                pass  # Network idle timeout is OK — page may have long-polling

            # Wait until at least one textarea is visible
            page.wait_for_selector("textarea", timeout=30000)
            print("✅ Website loaded successfully!")
        except Exception as e:
            print(f"❌ Error loading website: {e}")
            browser.close()
            return

        # ── Step 7: Locate the UI elements ──
        # Dismiss any cookie/consent banners first
        dismiss_cookie_banners(page)

        # Find the input textarea (placeholder contains "English")
        input_textarea = page.locator('textarea[placeholder*="English"]').first

        # Find the output textarea (placeholder contains "Sinhala")
        output_textarea = page.locator('textarea[placeholder*="Sinhala"]').first

        # Find the Transliterate button
        transliterate_btn = page.get_by_role(
            "button", name=re.compile(r"Transliterate", re.IGNORECASE)
        ).first

        # Verify all elements are found
        try:
            input_textarea.wait_for(state="visible", timeout=10000)
            output_textarea.wait_for(state="visible", timeout=10000)
            print("✅ Found input and output textareas")
        except Exception:
            # Fallback: find textareas by position (1st = input, 2nd = output)
            print("⚠ Could not find textareas by placeholder, trying fallback...")
            all_textareas = page.locator("textarea")
            visible_textareas = []
            for i in range(all_textareas.count()):
                ta = all_textareas.nth(i)
                if ta.is_visible():
                    visible_textareas.append(ta)
            if len(visible_textareas) >= 2:
                input_textarea = visible_textareas[0]
                output_textarea = visible_textareas[1]
                print("✅ Found textareas using fallback method")
            else:
                print("❌ Error: Could not find input/output textareas on the page.")
                browser.close()
                return

        # ── Step 8: Process each test case row by row ──
        print("─" * 50)
        print("🚀 Starting test execution...\n")

        processed_count = 0
        pass_count = 0
        fail_count = 0

        for row_num in range(HEADER_ROW + 1, (worksheet.max_row or 1) + 1):

            # Read the Singlish input from the "Input" column
            input_value = worksheet.cell(row=row_num, column=input_col).value

            # Skip empty rows safely
            if input_value is None or str(input_value).strip() == "":
                continue

            singlish_input = str(input_value).strip()

            # Read the expected output (if available)
            expected_value = None
            if expected_col:
                expected_value = worksheet.cell(row=row_num, column=expected_col).value
            expected_output = str(expected_value).strip() if expected_value else ""

            # Get the Test Case ID for logging
            tc_id = worksheet.cell(row=row_num, column=1).value or f"Row {row_num}"

            print(f"🔄 Testing [{tc_id}]: \"{singlish_input}\"")

            try:
                # --- Dismiss any overlays that might have appeared ---
                dismiss_cookie_banners(page)

                # --- Remember previous output to detect change ---
                previous_output = read_output_text(page, output_textarea)

                # --- Clear the input textarea ---
                clear_textarea(page, input_textarea)

                # --- Type the Singlish text character by character ---
                input_textarea.click(timeout=3000)
                input_textarea.type(singlish_input, delay=args.type_delay_ms)

                # --- Click the Transliterate button ---
                transliterate_btn.click()

                # --- Wait for the translation to process ---
                page.wait_for_timeout(args.wait_ms)

                # --- Read the Sinhala output (with retries) ---
                actual_output = ""
                for attempt in range(DEFAULT_RETRIES):
                    current_output = read_output_text(page, output_textarea)

                    # Check if output has appeared and changed from previous
                    if current_output and current_output != previous_output:
                        actual_output = current_output
                        break

                    # If output hasn't changed yet, wait and retry
                    page.wait_for_timeout(DEFAULT_RETRY_WAIT)

                # If still empty after all retries, try reading one more time
                if not actual_output:
                    actual_output = read_output_text(page, output_textarea)

                # --- Write the actual output to Excel ---
                worksheet.cell(row=row_num, column=actual_col).value = actual_output

                # --- Compare actual vs expected and set status ---
                if expected_output:
                    if actual_output == expected_output:
                        status = "PASS"
                        pass_count += 1
                    else:
                        status = "FAIL"
                        fail_count += 1
                else:
                    status = "COLLECTED"  # No expected output to compare with

                worksheet.cell(row=row_num, column=status_col).value = status
                processed_count += 1

                # --- Print result to terminal ---
                status_emoji = "✅" if status == "PASS" else ("❌" if status == "FAIL" else "📥")
                print(f"   → {status_emoji} {status}")
                if status == "FAIL" and expected_output:
                    print(f"     Expected: {expected_output}")
                    print(f"     Actual:   {actual_output}")

                # --- Save Excel after each test case ---
                if args.save_every > 0 and processed_count % args.save_every == 0:
                    workbook.save(args.excel)

            except Exception as e:
                # ── Error handling: don't crash if one row fails ──
                print(f"   → ❌ FAIL (Error: {e})")
                worksheet.cell(row=row_num, column=status_col).value = "FAIL"
                fail_count += 1
                processed_count += 1
                # Save even on error so we don't lose previous results
                try:
                    workbook.save(args.excel)
                except Exception:
                    pass

        # ── Step 9: Final save and summary ──
        print("\n" + "─" * 50)
        print("📊 TEST SUMMARY")
        print("─" * 50)
        print(f"   Total processed : {processed_count}")
        print(f"   ✅ Passed       : {pass_count}")
        print(f"   ❌ Failed       : {fail_count}")
        print(f"   📥 Collected    : {processed_count - pass_count - fail_count}")
        print("─" * 50)

        # Keep browser open if requested
        if args.keep_open:
            try:
                workbook.save(args.excel)
            except Exception:
                pass
            print("\n🔓 Browser kept open. Press CTRL+C to close.")
            try:
                while True:
                    page.wait_for_timeout(1000)
            except KeyboardInterrupt:
                pass

        # Close the browser
        browser.close()

    # Final save
    try:
        workbook.save(args.excel)
        print(f"\n💾 Results saved to: {args.excel}")
    except Exception as e:
        print(f"\n❌ Error saving Excel file: {e}")
        print("   Make sure the Excel file is closed!")
        return

    print("✨ Test execution completed!")


# ──────────────────────────────────────────────
#  ENTRY POINT
# ──────────────────────────────────────────────
if __name__ == "__main__":
    run_tests()
