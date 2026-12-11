from datetime import datetime
from pathlib import Path

from playwright.sync_api import sync_playwright


HOME_URL = "https://www.cricbuzz.com/"
MATCH_ID = "151217"  # Australia vs New Zealand, 1st Test
OUTPUT_FOLDER = Path(__file__).resolve().parent
TIMEOUT_MS = 15_000


with sync_playwright() as p:
    # Step 1: Open Cricbuzz in a visible Chromium browser.
    browser = p.chromium.launch(headless=False)

    try:
        page = browser.new_page(viewport={"width": 1440, "height": 1000})
        page.goto(HOME_URL, wait_until="domcontentloaded")

        # Step 2: Click Live Scores and wait for the match listing.
        live_scores_link = page.get_by_role(
            "link", name="Live Scores", exact=True
        ).first
        live_scores_link.click(timeout=TIMEOUT_MS)
        page.wait_for_url("**/cricket-match/live-scores*", timeout=TIMEOUT_MS)

        # Step 3: Click the Australia vs New Zealand match.
        match_link = page.locator(
            f'a[href^="/live-cricket-scores/{MATCH_ID}/"]:visible'
        ).first
        match_link.click(timeout=TIMEOUT_MS)
        page.wait_for_url(
            f"**/live-cricket-scores/{MATCH_ID}/**",
            timeout=TIMEOUT_MS,
        )

        # Step 4: Read both scores and the status line below them.
        score_panel = page.locator("#miniscore-branding-container")
        australia = score_panel.locator("div.text-base > div.flex")
        new_zealand = score_panel.locator("div.font-bold.text-xl > div.flex")
        match_status = score_panel.locator("div.text-cbTxtLive")

        australia_score = " ".join(
            australia.inner_text(timeout=TIMEOUT_MS).split()
        )
        new_zealand_score = " ".join(
            new_zealand.inner_text(timeout=TIMEOUT_MS).split()
        )
        status = " ".join(match_status.inner_text(timeout=TIMEOUT_MS).split())

        # Step 5: Record the local date and time just after reading the scores.
        captured_at = datetime.now().astimezone()
        timestamp = captured_at.strftime("%d-%m-%Y %I:%M:%S %p (UTC%z)")

        # Step 6: Save the timestamp, scores, and match status to score.txt.
        report = (
            f"Captured on: {timestamp}\n"
            f"Australia: {australia_score}\n"
            f"New Zealand: {new_zealand_score}\n"
            f"{status}\n"
        )

        text_path = OUTPUT_FOLDER / "score.txt"
        text_path.write_text(report, encoding="utf-8")
        print(report)
        print(f"Text saved to: {text_path}")

        # Step 7: Bring the score panel into view and save the screenshot.
        screenshot_path = OUTPUT_FOLDER / "score.png"
        score_panel.scroll_into_view_if_needed(timeout=TIMEOUT_MS)
        page.screenshot(path=str(screenshot_path))
        print(f"Screenshot saved to: {screenshot_path}")

    finally:
        # Step 8: Close the browser even if an earlier step fails.
        browser.close()