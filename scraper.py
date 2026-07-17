"""
Slot Game Screenshot Scraper
=============================
Reads (Game Name, URL) pairs from an Excel file, automates the
play -> (start/grid-click) -> [optional autoplay] -> spin loop for each
game, and saves "before spin" / "after spin" screenshots of the game
canvas into a folder named after the game.

Handles games whose canvas/buttons live inside an <iframe> (common on
demo-aggregator sites) by searching every frame on the page, not just
the top-level document.

Install:
    pip install playwright openpyxl
    playwright install chromium

Run:
    python scraper.py --excel relax_found_11_games.xlsx --out screenshots
    python scraper.py --excel relax_found_11_games.xlsx --out screenshots --headless
    python scraper.py --excel relax_found_11_games.xlsx --out screenshots --only "Cod of Thunder Dream Drop"

Calibrate autoplay button position for a game whose controls are baked
into the canvas (no real DOM node to click):
    python scraper.py --calibrate <url> --out screenshots
"""

import argparse
import random
import re
import time
from pathlib import Path

import openpyxl
from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout


# ---------------------------------------------------------------------------
# Tunable settings - adjust these if a particular game behaves differently
# ---------------------------------------------------------------------------
PLAY_BUTTON_SELECTOR = ".play-btn__triangle"
START_BUTTON_SELECTOR = ".start-button"  # loosened from ".start-button[role='button']" - the
                                          # exact role attribute match was too brittle
SPIN_BUTTON_SELECTOR = ".spin-button"

# Autoplay button - try these DOM selectors first (comma-separated CSS,
# first match wins). Inspect the actual page (right-click the icon ->
# Inspect) and add the real class/id/aria-label here if none of these
# generic guesses match your game's markup.
AUTOPLAY_BUTTON_SELECTOR = (
    ".autoplay-button, .autoplay-btn, [aria-label='Autoplay'], "
    "[aria-label='Auto play'], [data-testid='autoplay'], .auto-play"
)

# If a game renders its autoplay icon INSIDE the canvas (WebGL/Pixi),
# there is no real DOM node to click - only pixel coordinates, given as
# a fraction (0-1) of the CANVAS's own bounding box (not the full page
# screenshot). Use --calibrate to measure this for a specific game.
AUTOPLAY_X_FRAC = 0.87
AUTOPLAY_Y_FRAC = 0.55

# If clicking autoplay opens a spin-count picker (e.g. 10/25/50/100),
# try to click a button matching one of these selectors/text values
# after the initial autoplay click. Set to None to skip this step.
AUTOPLAY_COUNT_SELECTOR = None   # e.g. "button:has-text('25')"

WAIT_AFTER_PLAY = 30            # seconds - time for the game to load after clicking Play
WAIT_AFTER_START_OR_GRID = 10   # seconds - time for the spin button to appear
WAIT_AFTER_SPIN_CLICK = 2       # seconds - time to wait before the "after spin" screenshot
WAIT_AFTER_AUTOPLAY_CLICK = 2   # seconds - time to wait after triggering autoplay
SPIN_CYCLES = 70                # number of before/after screenshot pairs per game

GRID_CLICK_MIN = 3              # click the canvas this many times...
GRID_CLICK_MAX = 4              # ...to this many times, if no START button is found
START_BUTTON_CHECK_TIMEOUT = 5000   # ms - how long to wait/check for a START button
PLAY_BUTTON_TIMEOUT = 15000         # ms
SPIN_BUTTON_APPEAR_TIMEOUT = 15000  # ms
AUTOPLAY_BUTTON_CHECK_TIMEOUT = 5000  # ms - how long to wait/check for the autoplay button

# Some games (e.g. the "Dream Drop" intro carousel) render their START
# button INSIDE the canvas itself (Pixi/WebGL), so there's no real DOM
# element to click - only pixel coordinates. These are fractions (0-1)
# of the canvas's own width/height, NOT the full page screenshot
# (which may include browser chrome/borders that throw the math off).
# Use --calibrate to find the right values for your games, see README.
CANVAS_START_X_FRAC = 0.49
CANVAS_START_Y_FRAC = 0.93

VIEWPORT = {"width": 1366, "height": 850}


# ---------------------------------------------------------------------------
# Frame-aware helpers
# (the real game often lives inside an <iframe>, so we search every frame)
# ---------------------------------------------------------------------------

def find_locator_in_frames(page, selector, require_visible=False):
    """Search the main frame and every iframe for `selector`.
    Returns a Locator pointing at the first match, or None."""
    for frame in page.frames:
        try:
            loc = frame.locator(selector)
            if loc.count() > 0:
                if require_visible:
                    try:
                        if not loc.first.is_visible():
                            continue
                    except Exception:
                        continue
                return loc.first
        except Exception:
            continue
    return None


def find_game_canvas(page):
    """Return the Locator for the main game canvas: the <canvas> with the
    largest width*height (canvas attributes, not CSS pixels), searched
    across all frames on the page."""
    best_loc = None
    best_area = -1
    for frame in page.frames:
        try:
            canvases = frame.locator("canvas")
            count = canvases.count()
        except Exception:
            continue
        for i in range(count):
            el = canvases.nth(i)
            try:
                w = int(el.get_attribute("width") or 0)
                h = int(el.get_attribute("height") or 0)
            except (TypeError, ValueError):
                continue
            area = w * h
            if area > best_area:
                best_area = area
                best_loc = el
    return best_loc


def safe_folder_name(name: str) -> str:
    """Turn a game name into a filesystem-safe folder name."""
    name = name.strip()
    name = re.sub(r"[^\w\- ]+", "", name)
    return re.sub(r"\s+", "_", name)


def click_canvas_grid(page, canvas, n_clicks):
    """Click at randomized points inside the canvas bounding box
    (kept away from the very edges)."""
    box = canvas.bounding_box()
    if not box:
        return False
    margin_x = box["width"] * 0.15
    margin_y = box["height"] * 0.15
    for _ in range(n_clicks):
        x = box["x"] + margin_x + random.random() * (box["width"] - 2 * margin_x)
        y = box["y"] + margin_y + random.random() * (box["height"] - 2 * margin_y)
        page.mouse.click(x, y)
        time.sleep(0.5)
    return True


def click_canvas_relative(page, canvas, x_frac, y_frac, jitter=0.02, n_clicks=1):
    """Click at a fixed fraction (0-1) of the canvas's own bounding box.
    Used for canvas-rendered (Pixi/WebGL) buttons that have no real DOM
    node - e.g. a START button baked into the game's intro screen, or an
    autoplay icon baked into the control bar.
    A small jitter is added so repeated clicks aren't pixel-identical."""
    box = canvas.bounding_box()
    if not box:
        return False
    base_x = box["x"] + x_frac * box["width"]
    base_y = box["y"] + y_frac * box["height"]
    for _ in range(n_clicks):
        x = base_x + (random.random() - 0.5) * 2 * jitter * box["width"]
        y = base_y + (random.random() - 0.5) * 2 * jitter * box["height"]
        page.mouse.click(x, y)
        time.sleep(0.5)
    return True


# ---------------------------------------------------------------------------
# Autoplay helper
# ---------------------------------------------------------------------------

def click_autoplay(page, canvas):
    """Try to trigger autoplay. First looks for a real DOM element
    (AUTOPLAY_BUTTON_SELECTOR); if none is found/visible, falls back to
    clicking a fixed fraction of the canvas (AUTOPLAY_X_FRAC/Y_FRAC),
    the same pattern used for the canvas-rendered START button.

    Returns True if a click was attempted, False if neither approach
    found anything to click.
    """
    btn = find_locator_in_frames(page, AUTOPLAY_BUTTON_SELECTOR, require_visible=True)
    if btn:
        try:
            btn.click(timeout=AUTOPLAY_BUTTON_CHECK_TIMEOUT)
            print("Clicked autoplay button (DOM)")
        except PWTimeout:
            print("Autoplay button found but click timed out, retrying with force=True")
            try:
                btn.click(timeout=AUTOPLAY_BUTTON_CHECK_TIMEOUT, force=True)
                print("Clicked autoplay button (DOM, forced)")
            except PWTimeout:
                print("Forced autoplay click also failed")
                return False
    elif canvas is not None:
        clicked = click_canvas_relative(page, canvas, AUTOPLAY_X_FRAC, AUTOPLAY_Y_FRAC, n_clicks=1)
        if clicked:
            print(
                f"No DOM autoplay button found - clicked canvas at "
                f"({AUTOPLAY_X_FRAC:.2f}, {AUTOPLAY_Y_FRAC:.2f}) relative position"
            )
        else:
            print("WARNING: autoplay canvas click failed (no bounding box)")
            return False
    else:
        print("WARNING: no autoplay button and no canvas to fall back on")
        return False

    time.sleep(WAIT_AFTER_AUTOPLAY_CLICK)

    # Some games show a spin-count picker (10/25/50/100) after the first
    # autoplay click. If configured, try to pick one.
    if AUTOPLAY_COUNT_SELECTOR:
        count_btn = find_locator_in_frames(page, AUTOPLAY_COUNT_SELECTOR, require_visible=True)
        if count_btn:
            try:
                count_btn.click(timeout=AUTOPLAY_BUTTON_CHECK_TIMEOUT)
                print(f"Selected autoplay count via '{AUTOPLAY_COUNT_SELECTOR}'")
            except PWTimeout:
                print("Autoplay count button found but click timed out")
        else:
            print("No autoplay count picker found (may not be required for this game)")

    return True


# ---------------------------------------------------------------------------
# Main per-game flow
# ---------------------------------------------------------------------------

def play_game(page, url, game_name, out_root: Path, use_autoplay: bool = False):
    game_folder = out_root / safe_folder_name(game_name)
    game_folder.mkdir(parents=True, exist_ok=True)

    print(f"\n=== {game_name} ===")
    print(f"Opening {url}")
    page.goto(url, wait_until="domcontentloaded", timeout=60000)

    # 1) Click Play
    play_btn = find_locator_in_frames(page, PLAY_BUTTON_SELECTOR)
    if play_btn:
        try:
            play_btn.click(timeout=PLAY_BUTTON_TIMEOUT)
            print("Clicked play button")
        except PWTimeout:
            print("WARNING: play button found but click timed out, continuing anyway")
    else:
        print("WARNING: play button not found, continuing anyway")

    # 2) Wait for game to load
    time.sleep(WAIT_AFTER_PLAY)

    # 3) Either click START, or click the canvas grid 3-4 times
    start_btn = find_locator_in_frames(page, START_BUTTON_SELECTOR)
    if start_btn:
        clicked_start = False
        try:
            start_btn.click(timeout=START_BUTTON_CHECK_TIMEOUT)
            clicked_start = True
            print("Clicked START button")
        except PWTimeout:
            print("START button found but normal click timed out, retrying with force=True")
            try:
                start_btn.click(timeout=START_BUTTON_CHECK_TIMEOUT, force=True)
                clicked_start = True
                print("Clicked START button (forced)")
            except PWTimeout:
                print("Forced click also failed, falling back to canvas clicks")

        if not clicked_start:
            canvas = find_game_canvas(page)
            if canvas:
                n = random.randint(GRID_CLICK_MIN, GRID_CLICK_MAX)
                click_canvas_grid(page, canvas, n)
                print(f"Clicked canvas grid {n} times")
    else:
        canvas = find_game_canvas(page)
        if canvas:
            # Most "Dream Drop" intro screens render their START button
            # INSIDE the canvas (no real DOM node), at a roughly fixed
            # position. Try that targeted spot first...
            click_canvas_relative(
                page, canvas, CANVAS_START_X_FRAC, CANVAS_START_Y_FRAC, n_clicks=1
            )
            print(
                f"No DOM START button found - clicked canvas at "
                f"({CANVAS_START_X_FRAC:.2f}, {CANVAS_START_Y_FRAC:.2f}) relative position"
            )
            time.sleep(1.5)
            # ...then also do a few random clicks as a safety net, in case
            # the calibrated position is slightly off or there's a second
            # confirmation tap needed.
            n = random.randint(GRID_CLICK_MIN, GRID_CLICK_MAX)
            click_canvas_grid(page, canvas, n)
            print(f"Also clicked canvas grid {n} times as a fallback")
        else:
            print("WARNING: no canvas found to click")

    # 4) Wait for spin button to load
    time.sleep(WAIT_AFTER_START_OR_GRID)

    # Re-locate canvas (it may have been re-created once the game finished loading)
    canvas = find_game_canvas(page)
    if canvas is None:
        print("ERROR: could not find game canvas, skipping spin loop")
        return

    spin_btn = find_locator_in_frames(page, SPIN_BUTTON_SELECTOR)
    if spin_btn is None:
        print("ERROR: spin button not found, skipping spin loop")
        return
    try:
        spin_btn.wait_for(state="visible", timeout=SPIN_BUTTON_APPEAR_TIMEOUT)
    except PWTimeout:
        print("ERROR: spin button never became visible, skipping spin loop")
        return

    # 4b) Optionally trigger autoplay instead of manually clicking spin
    # each cycle. When this succeeds, the spin loop below still takes
    # before/after screenshots each cycle, but skips clicking the spin
    # button itself (the game is already auto-spinning).
    autoplay_active = False
    if use_autoplay:
        autoplay_active = click_autoplay(page, canvas)
        if not autoplay_active:
            print("Autoplay could not be triggered, falling back to manual spin clicks")

    # 5) Spin loop: before/after screenshots
    for i in range(1, SPIN_CYCLES + 1):
        idx = f"{i:03d}"

        try:
            canvas.screenshot(path=str(game_folder / f"{idx}_before.png"))
        except Exception as e:
            print(f"  [{idx}] before-screenshot failed: {e}")

        if not autoplay_active:
            try:
                spin_btn.click(timeout=10000)
            except PWTimeout:
                print(f"  [{idx}] spin click failed/timed out, stopping loop for this game")
                break

        time.sleep(WAIT_AFTER_SPIN_CLICK)

        try:
            canvas.screenshot(path=str(game_folder / f"{idx}_after.png"))
        except Exception as e:
            print(f"  [{idx}] after-screenshot failed: {e}")

        print(f"  [{idx}/{SPIN_CYCLES}] done" + (" (autoplay)" if autoplay_active else ""))

    print(f"Finished {game_name}: screenshots saved in {game_folder}")


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def load_games_from_excel(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(min_row=2, values_only=True))  # skip header row
    return [(name, url) for name, url in rows if name and url]


def calibrate(url, out_root: Path, headless: bool):
    """Open one game, click Play, wait 30s, then save a screenshot of
    ONLY the canvas (no page borders/scrollbars) so you can measure the
    real pixel position of the START button and/or autoplay button and
    convert it to a fraction (0-1) of the canvas's own width/height."""
    out_root.mkdir(parents=True, exist_ok=True)
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=headless)
        page = browser.new_page(viewport=VIEWPORT)
        page.goto(url, wait_until="domcontentloaded", timeout=60000)

        play_btn = find_locator_in_frames(page, PLAY_BUTTON_SELECTOR)
        if play_btn:
            try:
                play_btn.click(timeout=PLAY_BUTTON_TIMEOUT)
                print("Clicked play button")
            except PWTimeout:
                print("WARNING: play button found but click timed out")
        else:
            print("WARNING: play button not found")

        print(f"Waiting {WAIT_AFTER_PLAY}s for game to load...")
        time.sleep(WAIT_AFTER_PLAY)

        canvas = find_game_canvas(page)
        if canvas is None:
            print("ERROR: no canvas found")
            browser.close()
            return

        box = canvas.bounding_box()
        out_path = out_root / "calibrate_canvas.png"
        canvas.screenshot(path=str(out_path))
        print(f"\nSaved canvas-only screenshot to: {out_path}")
        print(f"Canvas bounding box (CSS pixels): width={box['width']:.0f} height={box['height']:.0f}")
        print(
            "\nOpen calibrate_canvas.png, find the button's pixel x,y "
            "position within THIS image (e.g. the autoplay circular-arrow "
            "icon, or the START button), then compute:\n"
            "  X_FRAC = x_pixel / image_width\n"
            "  Y_FRAC = y_pixel / image_height\n"
            "and put those values at the top of scraper.py "
            "(CANVAS_START_X/Y_FRAC or AUTOPLAY_X/Y_FRAC as appropriate)."
        )
        browser.close()


def main():
    parser = argparse.ArgumentParser(description="Slot game screenshot scraper")
    parser.add_argument("--excel", help="Path to the Excel file with Game Name / URL columns")
    parser.add_argument("--out", default="screenshots", help="Output root folder")
    parser.add_argument("--headless", action="store_true", help="Run browser headless")
    parser.add_argument("--only", default=None, help="Only run the game whose name contains this text")
    parser.add_argument(
        "--autoplay",
        action="store_true",
        help="Trigger the game's autoplay button instead of manually clicking spin each cycle",
    )
    parser.add_argument(
        "--calibrate",
        metavar="URL",
        help="Calibration mode: open this URL, click Play, wait, and save a "
             "canvas-only screenshot so you can measure button positions "
             "(START, autoplay, etc.)",
    )
    args = parser.parse_args()

    if args.calibrate:
        calibrate(args.calibrate, Path(args.out), args.headless)
        return

    if not args.excel:
        parser.error("--excel is required (unless using --calibrate)")

    games = load_games_from_excel(args.excel)
    if args.only:
        games = [g for g in games if args.only.lower() in g[0].lower()]
        if not games:
            print(f"No game matched --only '{args.only}'")
            return

    out_root = Path(args.out)
    out_root.mkdir(parents=True, exist_ok=True)

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=args.headless)
        page = browser.new_page(viewport=VIEWPORT)

        for game_name, url in games:
            try:
                play_game(page, url, game_name, out_root, use_autoplay=args.autoplay)
            except Exception as e:
                print(f"ERROR processing {game_name}: {e}")
            finally:
                # reset for the next game
                try:
                    page.goto("about:blank")
                except Exception:
                    pass

        browser.close()

    print("\nAll done.")


if __name__ == "__main__":
    main()