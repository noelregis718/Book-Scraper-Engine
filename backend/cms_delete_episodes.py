"""Automate deleting 'To Be Recorded' episodes for a show in PocketFM CMS."""

from __future__ import annotations

import argparse
import os
from pathlib import Path
import re
import time
from typing import Optional

from dotenv import load_dotenv
from playwright.sync_api import BrowserContext, Locator, Page, sync_playwright

CMS_BASE_URL = "https://cms.pocketfm.com"
CMS_AUDIOBOOKS_URL = f"{CMS_BASE_URL}/shows/audiobooks"
DEFAULT_AUTH_FILE = Path(r"E:\Internship\PocketFM\scratch\auth.json")
DEBUG_HTML_DIR = Path(r"E:\Internship\PocketFM\scratch\cms_debug")


def is_login_required(page: Page) -> bool:
    """Return True when the current page shows a login or JumpCloud SSO gate."""
    current_url = page.url.lower()
    if "jumpcloud.com" in current_url or "logout" in current_url or "/login" in current_url:
        return True
    try:
        body_text = page.inner_text("body").lower()
    except Exception:
        return False
    if (
        "sign in with jumpcloud" in body_text
        or "login with jumpcloud" in body_text
        or "use your pocket fm work account" in body_text
        or "please login using your pocket fm" in body_text
    ):
        return True
    return page.locator('button:has-text("JumpCloud"), a:has-text("JumpCloud")').count() > 0


def perform_jumpcloud_login(page: Page, context: BrowserContext, auth_file: Path) -> None:
    """Open PocketFM CMS, autofill JumpCloud credentials from .env, and wait for 2FA."""
    email = os.getenv("CMS_EMAIL", "")
    password = os.getenv("CMS_PASSWORD", "")

    print("\nOpening PocketFM CMS for JumpCloud SSO Login...")
    page.goto(CMS_BASE_URL, wait_until="domcontentloaded", timeout=30000)

    try:
        login_btn = page.locator(
            'button:has-text("JumpCloud"), a:has-text("JumpCloud"), '
            'button:has-text("Login"), a:has-text("Login"), button:has-text("SSO")'
        )
        if login_btn.first.is_visible(timeout=5000):
            login_btn.first.click()

        page.wait_for_url("**/*jumpcloud.com/**", timeout=15000)

        email_input = page.locator(
            'input[type="email"], input[name="email"], input[name="username"], input[placeholder*="email" i]'
        )
        email_input.first.wait_for(state="visible", timeout=10000)
        if email:
            email_input.first.fill(email)

        next_btn = page.locator('button:has-text("Next"), button:has-text("Continue")')
        if next_btn.first.is_visible(timeout=3000):
            next_btn.first.click()
            page.wait_for_timeout(1000)

        pwd_input = page.locator('input[type="password"], input[name="password"]')
        pwd_input.first.wait_for(state="visible", timeout=10000)
        if password:
            pwd_input.first.fill(password)
            page.wait_for_timeout(400)

        # JumpCloud renders a "Change" button[type="submit"] above "SSO Login"; target the real submit button explicitly.
        submit_btn = page.locator(
            'button:has-text("SSO Login"), button.LoginActionButton__button, '
            'button:has-text("Log In"), button:has-text("Sign In"), a:has-text("Log In")'
        )
        submit_btn.first.wait_for(state="visible", timeout=5000)
        submit_btn.first.click()
    except Exception as exc:
        print(f"\nCould not auto-fill all JumpCloud SSO fields: {exc}")

    print("\n" + "=" * 60)
    print(" ACTION REQUIRED: COMPLETE JUMPCLOUD 2FA IN BROWSER")
    print("=" * 60)
    input(
        "Complete login/2FA in the open browser window until the CMS dashboard loads.\n"
        "Then press ENTER here to continue: "
    )
    time.sleep(2)
    auth_file.parent.mkdir(parents=True, exist_ok=True)
    context.storage_state(path=str(auth_file))
    print(f"Saved authenticated session to {auth_file}")


def ensure_authenticated(page: Page, context: BrowserContext, auth_file: Path) -> None:
    """Verify the active browser session or trigger JumpCloud login when expired."""
    page.goto(CMS_AUDIOBOOKS_URL, wait_until="domcontentloaded", timeout=30000)
    page.wait_for_timeout(2500)
    if is_login_required(page):
        perform_jumpcloud_login(page, context, auth_file)
        page.goto(CMS_AUDIOBOOKS_URL, wait_until="domcontentloaded", timeout=30000)
        page.wait_for_timeout(2500)


def open_show_by_id(page: Page, show_id: str) -> None:
    """Search for show_id via the /shows/audiobooks Search drawer and open its page."""
    clean_id = show_id.strip()
    page.goto(CMS_AUDIOBOOKS_URL, wait_until="domcontentloaded", timeout=30000)
    page.wait_for_timeout(2500)

    # Strategy 1: Open the header Search button drawer -> fill "Search for Audiobooks"
    search_trigger = page.locator('button:has-text("Search")').first
    try:
        if search_trigger.is_visible(timeout=3000):
            search_trigger.click()
            page.wait_for_timeout(600)
    except Exception:
        pass

    search_selectors = [
        'input[placeholder="Search for Audiobooks"]',
        'input[placeholder*="Search for Audiobooks" i]',
        'input[placeholder*="Show ID" i]',
        'input[placeholder*="Search" i]',
        'input[type="search"]',
    ]
    searched = False
    for sel in search_selectors:
        loc = page.locator(sel).first
        try:
            if loc.is_visible(timeout=2500):
                loc.click()
                loc.fill("")
                loc.fill(clean_id)
                searched = True
                print(f"Searched Show ID '{clean_id}' via selector: {sel}")
                page.wait_for_timeout(2500)
                break
        except Exception:
            continue

    if searched:
        drawer = page.locator(".right-drawer-search").first
        try:
            if drawer.is_visible(timeout=2500):
                drawer_txt = drawer.inner_text(timeout=2000).lower()
                if "no result" not in drawer_txt:
                    result_selectors = [
                        ".right-drawer-search div.sc-iZzKWI",
                        f'.right-drawer-search a[href*="{clean_id}"]',
                        ".right-drawer-search li",
                        ".right-drawer-search [role='button']",
                    ]
                    for rsel in result_selectors:
                        res = page.locator(rsel).first
                        try:
                            if res.is_visible(timeout=2500):
                                res.click()
                                page.wait_for_timeout(3000)
                                if clean_id.lower() in page.url.lower() or "id=" in page.url.lower():
                                    print(f"Opened show page via search result: {page.url}")
                                    return
                        except Exception:
                            continue
        except Exception:
            pass

    # Strategy 2: Direct URL fallback across live CMS /shows/audiobooks tabs
    for tab in ("published", "unpublished", "recording-and-production", "auditions", "concepts"):
        direct_url = f"{CMS_AUDIOBOOKS_URL}?tab={tab}&id={clean_id}"
        page.goto(direct_url, wait_until="domcontentloaded", timeout=30000)
        page.wait_for_timeout(2500)
        if not is_login_required(page):
            if (
                page.locator('button[role="tab"]:has-text("To Be Recorded")').count() > 0
                or page.locator('button[role="tab"]:has-text("All")').count() > 0
            ):
                print(f"Opened show page directly: {direct_url}")
                return

    raise RuntimeError(
        f"Could not open Show ID '{clean_id}'. Verify the ID and make sure you are on the CMS Audiobooks page."
    )


def get_tbr_tab_count(page: Page) -> Optional[int]:
    """Read the integer count inside the 'To Be Recorded (N)' tab label if present."""
    tab = page.locator('button[role="tab"]:has-text("To Be Recorded"), [id$="-trigger-To Be Recorded"]').first
    try:
        if tab.is_visible(timeout=1500):
            m = re.search(r"To\s+Be\s+Recorded\s*\((\d+)\)", tab.inner_text(), re.I)
            if m:
                return int(m.group(1))
    except Exception:
        pass
    return None


def open_to_be_recorded_section(page: Page) -> None:
    """Switch to the 'To Be Recorded' Radix tab on the show detail page."""
    direct_selectors = [
        'button[role="tab"]:has-text("To Be Recorded")',
        '[id$="-trigger-To Be Recorded"]',
        '[role="tab"]:has-text("To Be Recorded")',
        'button:has-text("To Be Recorded")',
    ]

    for sel in direct_selectors:
        loc = page.locator(sel).first
        try:
            if loc.is_visible(timeout=3000):
                loc.scroll_into_view_if_needed()
                loc.click()
                page.wait_for_timeout(2500)
                tab_label = loc.inner_text(timeout=1500).strip()
                print(f"Opened '{tab_label}' section via: {sel}")
                return
        except Exception:
            continue

    # Last resort: let the operator click "To Be Recorded" once so the run can still proceed safely.
    dump_debug_html(page, "missing_to_be_recorded")
    print("\n[!] Could not auto-locate the 'To Be Recorded' section/tab.")
    print(f"    Saved current DOM snapshot to {DEBUG_HTML_DIR} for inspection.")
    input(
        "Please click 'To Be Recorded' manually in the browser window so its episodes are visible,\n"
        "then press ENTER here to continue: "
    )


def dump_debug_html(page: Page, label: str) -> Path:
    """Write the current page HTML to scratch/cms_debug for selector troubleshooting."""
    DEBUG_HTML_DIR.mkdir(parents=True, exist_ok=True)
    out = DEBUG_HTML_DIR / f"{label}_{int(time.time())}.html"
    out.write_text(page.content(), encoding="utf-8")
    return out


def find_episode_locators(page: Page) -> list[Locator]:
    """Return visible episode row locators inside the current 'To Be Recorded' view."""
    candidate_selectors = [
        'main ul li[data-rfd-draggable-id]',
        'ul[class*="eFKyHc"] > li[role="button"]',
        'main ul li[role="button"]',
        '[data-testid*="episode" i]',
        'div[class*="elbMhi"]',
    ]
    for sel in candidate_selectors:
        loc = page.locator(sel)
        count = loc.count()
        if count > 0:
            visible_items = []
            for idx in range(min(count, 250)):
                item = loc.nth(idx)
                try:
                    if item.is_visible():
                        visible_items.append(item)
                except Exception:
                    continue
            if visible_items:
                return visible_items
    return []


def extract_episode_id(item: Locator) -> str:
    """Return the unique CMS chapter/draggable ID for an episode row when present."""
    try:
        chapter_id = item.get_attribute("data-rfd-draggable-id")
        if chapter_id:
            return chapter_id.strip()
    except Exception:
        pass
    return extract_episode_label(item)


def extract_episode_label(item: Locator) -> str:
    """Read a concise one-line episode title/label for logging."""
    try:
        raw = item.inner_text(timeout=2000)
        lines = [ln.strip() for ln in raw.splitlines() if ln.strip()]
        for ln in lines:
            if re.search(r'\b(ch|ep)\b|chapter|episode', ln, re.I):
                return ln[:90]
        return " | ".join(lines[:3])[:90] if lines else "<episode>"
    except Exception:
        return "<episode>"


def find_delete_button(page: Page) -> Optional[Locator]:
    """Locate the Delete button inside the opened episode drawer."""
    delete_selectors = [
        '.right-drawer-episode-form div[aria-label="Form actions"] button[data-variant="destructive"]:has-text("Delete")',
        '.right-drawer-episode-form button[data-variant="destructive"]:has-text("Delete")',
        '.right-drawer-episode-form button:has-text("Delete")',
        'button[data-variant="destructive"]:has-text("Delete")',
        'button:has-text("Delete Episode")',
        'button:has-text("Delete")',
        'button[aria-label*="delete" i]',
    ]
    for sel in delete_selectors:
        loc = page.locator(sel)
        for idx in range(loc.count()):
            btn = loc.nth(idx)
            try:
                if btn.is_visible():
                    return btn
            except Exception:
                continue
    return None


def close_episode_drawer(page: Page) -> None:
    """Close the open episode edit drawer via its Cancel button or Escape key."""
    cancel_btn = page.locator(
        '.right-drawer-episode-form div[aria-label="Form actions"] button:has-text("Cancel"), '
        '.right-drawer-episode-form button:has-text("Cancel")'
    ).first
    try:
        if cancel_btn.is_visible(timeout=1500):
            cancel_btn.click()
            page.wait_for_timeout(600)
            return
    except Exception:
        pass
    try:
        page.keyboard.press("Escape")
        page.wait_for_timeout(500)
    except Exception:
        pass


def confirm_deletion_modal(page: Page) -> bool:
    """Confirm any separate confirmation modal/alertdialog opened after clicking Delete."""
    # Exclude .right-drawer-episode-form (which sits inside div.modal-backdrop[role="dialog"])
    # so we never re-match the episode drawer's own Delete button.
    confirm_selectors = [
        '[role="alertdialog"] button:has-text("Delete")',
        '[role="alertdialog"] button:has-text("Confirm")',
        '[role="alertdialog"] button:has-text("Yes")',
        '[role="dialog"]:not(:has(.right-drawer-episode-form)) button:has-text("Delete")',
        '[role="dialog"]:not(:has(.right-drawer-episode-form)) button:has-text("Confirm")',
        '[role="dialog"]:not(:has(.right-drawer-episode-form)) button:has-text("Yes")',
        '.ant-modal-confirm button:has-text("OK"), .ant-modal-confirm button:has-text("Yes"), .ant-modal-confirm button:has-text("Delete")',
        'button:has-text("Yes, Delete")',
        'button:has-text("Confirm Delete")',
        'button:has-text("Confirm")',
    ]
    page.wait_for_timeout(700)
    for sel in confirm_selectors:
        loc = page.locator(sel)
        for idx in range(loc.count()):
            btn = loc.nth(idx)
            try:
                if btn.is_visible():
                    btn.click()
                    return True
            except Exception:
                continue
    return False


def scroll_to_load_more(page: Page) -> None:
    """Scroll CMS scrollable containers/window to trigger lazy-loading of the next 10 episodes."""
    try:
        page.evaluate("""() => {
            const uls = Array.from(document.querySelectorAll('main ul'));
            for (const el of [document.querySelector('main'), ...uls, document.scrollingElement]) {
                if (el && el.scrollHeight > el.clientHeight) {
                    el.scrollTop = el.scrollHeight;
                }
            }
            window.scrollTo(0, document.body.scrollHeight);
        }""")
        page.wait_for_timeout(1800)
        page.evaluate("window.scrollTo(0, 0)")
        page.wait_for_timeout(400)
    except Exception:
        pass


def delete_single_episode(page: Page, target_item: Locator, dry_run: bool) -> bool:
    """Click an episode, verify/click Delete, confirm if prompted, and wait for removal."""
    chapter_id = extract_episode_id(target_item)
    label = extract_episode_label(target_item)
    target_item.scroll_into_view_if_needed()
    target_item.click()

    drawer = page.locator(".right-drawer-episode-form").first
    try:
        drawer.wait_for(state="visible", timeout=5000)
    except Exception:
        page.wait_for_timeout(1200)

    delete_btn = find_delete_button(page)
    if not delete_btn:
        dump_debug_html(page, "missing_delete_button")
        print(f"  [!] Could not find Delete button after opening '{label}'. Saved DOM snapshot.")
        close_episode_drawer(page)
        return False

    if dry_run:
        print(f"  [DRY-RUN] Located Delete button for '{label}' (not clicked).")
        close_episode_drawer(page)
        return True

    delete_btn.scroll_into_view_if_needed()
    delete_btn.click()
    confirmed = confirm_deletion_modal(page)
    if confirmed:
        print(f"  -> Clicked Delete & confirmed modal for: {label}")
    else:
        print(f"  -> Clicked Delete for: {label}")

    # Wait for either the row to detach or the drawer to close before moving to the next item
    try:
        if chapter_id and chapter_id != label:
            page.locator(f'li[data-rfd-draggable-id="{chapter_id}"]').wait_for(
                state="detached", timeout=8000
            )
        else:
            drawer.wait_for(state="hidden", timeout=8000)
    except Exception:
        page.wait_for_timeout(1500)

    return True


def parse_delete_limit(raw_count: str) -> Optional[int]:
    """Parse --count into a positive int or None (meaning delete all episodes)."""
    cleaned = raw_count.strip().lower()
    if cleaned in ("all", "a", "*"):
        return None
    val = int(cleaned)
    if val <= 0:
        raise ValueError("Delete count must be a positive integer or 'all'.")
    return val


def run_deletion(
    show_id: str,
    delete_limit: Optional[int],
    dry_run: bool = False,
    auto_confirm: bool = False,
    auth_file: Path = DEFAULT_AUTH_FILE,
) -> None:
    """Authenticate to PocketFM CMS, open Show ID -> To Be Recorded, and delete episodes."""
    load_dotenv()

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        if auth_file.exists():
            context = browser.new_context(storage_state=str(auth_file))
            print(f"Loaded saved session from {auth_file}")
        else:
            context = browser.new_context()

        page = context.new_page()
        # Accept native JS confirm() dialogs automatically if the CMS triggers window.confirm
        page.on("dialog", lambda dialog: dialog.accept())

        try:
            ensure_authenticated(page, context, auth_file)
            open_show_by_id(page, show_id)
            open_to_be_recorded_section(page)

            total_tbr = get_tbr_tab_count(page)
            initial_items = find_episode_locators(page)
            print(
                f"\nVisible episodes loaded under 'To Be Recorded': {len(initial_items)}"
                + (f" (total reported on tab: {total_tbr})" if total_tbr is not None else "")
            )
            if not initial_items:
                dump_debug_html(page, "no_episodes_found")
                print("No episodes found under 'To Be Recorded'. Exiting safely.")
                return

            target_desc = "ALL" if delete_limit is None else str(delete_limit)
            if not dry_run and not auto_confirm:
                reply = input(
                    f"\nConfirm deleting {target_desc} episode(s) under 'To Be Recorded' "
                    f"for Show '{show_id}'? Type YES to continue: "
                ).strip()
                if reply != "YES":
                    print("Aborted by user. Zero episodes deleted.")
                    return

            deleted_count = 0
            failed_keys: set[str] = set()
            consecutive_failures = 0
            max_consecutive_failures = 3

            while delete_limit is None or deleted_count < delete_limit:
                if is_login_required(page):
                    print("\n[!] CMS session expired during run. Re-authenticating...")
                    perform_jumpcloud_login(page, context, auth_file)
                    open_show_by_id(page, show_id)
                    open_to_be_recorded_section(page)

                items = find_episode_locators(page)
                if not items:
                    scroll_to_load_more(page)
                    items = find_episode_locators(page)
                    if not items:
                        print("\nNo more episodes remaining in 'To Be Recorded'.")
                        break

                # Pick the top-most item not previously marked failed, loading more pages if needed.
                next_item: Optional[Locator] = None
                next_label = ""
                next_key = ""
                for candidate in items:
                    key = extract_episode_id(candidate)
                    if key not in failed_keys:
                        next_item = candidate
                        next_key = key
                        next_label = extract_episode_label(candidate)
                        break

                if next_item is None:
                    prev_count = len(items)
                    scroll_to_load_more(page)
                    items_after = find_episode_locators(page)
                    if len(items_after) > prev_count:
                        continue
                    print("\nOnly previously failed episode items remain visible. Stopping safely.")
                    break

                goal_str = "ALL" if delete_limit is None else str(delete_limit)
                print(f"\n[{deleted_count + 1}/{goal_str}] Processing: {next_label}")

                ok = delete_single_episode(page, next_item, dry_run=dry_run)
                if ok:
                    deleted_count += 1
                    consecutive_failures = 0
                    if dry_run:
                        print("Dry-run check complete. Stopping after inspecting 1 episode.")
                        break
                else:
                    failed_keys.add(next_key)
                    consecutive_failures += 1
                    if consecutive_failures >= max_consecutive_failures:
                        print(
                            f"\nStopping after {max_consecutive_failures} consecutive failures "
                            f"to avoid unintended clicks."
                        )
                        break

            print("\n" + "=" * 60)
            print(f"DONE | Show ID: {show_id} | Deleted: {deleted_count} | Failed/Skipped: {len(failed_keys)}")
            print("=" * 60)
        finally:
            browser.close()


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Delete 'To Be Recorded' episodes for a PocketFM CMS show."
    )
    parser.add_argument("--show-id", help="PocketFM Show ID to search in CMS")
    parser.add_argument(
        "--count",
        help="Number of episodes to delete (e.g. 200) or 'all' to delete every episode in To Be Recorded",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Open the first episode and verify the Delete button without clicking Delete",
    )
    parser.add_argument(
        "--yes",
        action="store_true",
        help="Skip interactive YES confirmation before starting deletions",
    )
    args = parser.parse_args()

    show_id = (args.show_id or input("Enter Show ID: ")).strip()
    if not show_id:
        raise SystemExit("Show ID is required.")

    raw_count = args.count or input("Enter number of episodes to delete (or 'all'): ")
    delete_limit = parse_delete_limit(raw_count)

    run_deletion(
        show_id=show_id,
        delete_limit=delete_limit,
        dry_run=args.dry_run,
        auto_confirm=args.yes,
    )


if __name__ == "__main__":
    main()
