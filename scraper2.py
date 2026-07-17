import os
import re
import csv
import time
import queue
import threading
from datetime import datetime

import pandas as pd
from PIL import Image, ImageChops, ImageStat

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

from webdriver_manager.chrome import ChromeDriverManager


# ==========================================================
# CONFIG
# ==========================================================

EXCEL_FILE  = "relax_games_filtered_v2.xlsx"   # must have a "Game" column and a "URL" column
ROOT_FOLDER = "game_screenshots"

NUM_WORKERS = 3

RESTART_FROM_SCRATCH = False

WINDOW_WIDTH  = 1440
WINDOW_HEIGHT = 900

OUTPUT_WIDTH  = 828
OUTPUT_HEIGHT = 527

NAVBAR_HEIGHT = 57

LOAD_WAIT         = 15
START_BUTTON_WAIT = 15

# How often (seconds) to press spacebar WHILE waiting for the game to
# load (LOAD_WAIT / START_BUTTON_WAIT). Some games need an input "poke"
# during loading to progress past a splash/loading screen. Set to None
# or 0 to disable and just do a plain sleep like before.
LOAD_WAIT_SPACEBAR_INTERVAL = 5

# ----------------------------------------------------------
# SIMPLE CAPTURE LOOP
# ----------------------------------------------------------
# Each cycle: press spacebar (spin) -> wait SCREENSHOT_WAIT_SECONDS ->
# take one screenshot. Repeats until TOTAL_SCREENSHOTS screenshots
# exist for the game. If autoplay is active, the spacebar press is
# skipped (the game keeps spinning on its own) and it's just a plain
# wait-then-screenshot loop.
SCREENSHOT_WAIT_SECONDS = 5     # seconds to wait before each screenshot
TOTAL_SCREENSHOTS       = 130   # total screenshots to capture per game

AFTER_RETRY_LIMIT = 3
IDENTICAL_DIFF_THRESHOLD = 3.0
EXPECTED_SHOTS_PER_GAME = TOTAL_SCREENSHOTS

COMPLETED_CSV = "completed_games.csv"
FAILED_CSV    = "failed_games.csv"

DISMISS_SELECTORS = [
    ".collect-button",
    ".btn-collect",
    ".bonus-collect-btn",
    ".end-free-game-btn",
    ".free-game-end-btn",
    ".result-collect-btn",
    ".win-collect-btn",
    "[class*='collect']",
    "[class*='continue']",
    "[class*='ok-btn']",
    "[class*='close-btn']",
    ".popup-close",
    ".modal-close",
    ".fullscreen-overlay",
    ".overlay-click",
    "[class*='overlay'][style*='display: block']",
    "[class*='overlay'][style*='display:block']",
]

# ----------------------------------------------------------
# AUTOPLAY
# ----------------------------------------------------------
# Set to True to click the game's autoplay control once (after the
# start button is confirmed) instead of pressing spacebar for every
# individual spin in the main loop.
USE_AUTOPLAY = True

# Try these DOM selectors first (comma-separated CSS, first match
# wins), searched in the main document AND inside the game iframe.
# Inspect the real page (right-click the icon -> Inspect) and update
# this with the actual class/id/aria-label for the game(s) you're
# scraping if none of these generic guesses match.
AUTOPLAY_BUTTON_SELECTOR = (
    ".auto-play, .autoplay-button, .autoplay-btn, [aria-label='Autoplay'], "
    "[aria-label='Auto play'], [data-testid='autoplay'], "
    "[class*='autoplay']"
)

# If no DOM element is found, fall back to clicking a fixed fraction
# (0-1) of the game canvas's own bounding box. Measure this per-game by
# taking a canvas screenshot and computing pixel_x / canvas_width and
# pixel_y / canvas_height for the autoplay icon.
AUTOPLAY_X_FRAC = 0.87
AUTOPLAY_Y_FRAC = 0.55

# If clicking autoplay opens a spin-count picker, this is the "+"
# button used to increase the count, how many times to click it, and
# the confirm/spin button used to actually start the autoplay run.
# Selectors use :has() to precisely target the wrapper div that
# contains a specific inner icon id, since the generic wrapper classes
# (svg-container / is-idle) are reused across several different
# buttons in this game's UI.
AUTOPLAY_PLUS_SELECTOR    = ".svg-container:has(#plus-idle)"
AUTOPLAY_PLUS_CLICKS      = 5
AUTOPLAY_CONFIRM_SELECTOR = ".svg-container:has(#spin-idle)"
AUTOPLAY_PLUS_CLICK_DELAY = 0.4   # seconds between each "+" click

csv_lock      = threading.Lock()
progress_lock = threading.Lock()
progress_done = 0

# Barrier so every worker starts its 130-screenshot capture loop at the
# same moment, instead of drifting apart due to per-game setup time
# (play/start button retries, autoplay trigger, etc). Since the loop
# itself always takes the same fixed duration, syncing the start also
# keeps the finish times aligned. If workers finish unequal numbers of
# games (queue doesn't divide evenly across workers), a worker with no
# games left obviously can't show up to the barrier - the timeout below
# handles that so remaining workers aren't stuck waiting forever.
CAPTURE_SYNC_TIMEOUT = 300  # seconds to wait for other workers before giving up on syncing
capture_sync_barrier = threading.Barrier(NUM_WORKERS)
capture_sync_lock    = threading.Lock()


def sync_before_capture(game_name):
    """
    Blocks until every worker currently processing a game has also
    reached this point, then releases them all together. If another
    worker doesn't show up within CAPTURE_SYNC_TIMEOUT (e.g. it just
    ran out of games), the wait is abandoned and the barrier is reset
    so it's usable again for the next round.
    """
    try:
        log(f"Reached sync point before capture loop for '{game_name}' — waiting for other worker(s)")
        capture_sync_barrier.wait(timeout=CAPTURE_SYNC_TIMEOUT)
        log("All workers synced — starting capture loop together")
    except threading.BrokenBarrierError:
        log("Sync wait timed out (other worker likely finished its queue) — proceeding without full sync")
        with capture_sync_lock:
            capture_sync_barrier.reset()


# ==========================================================
# LOGGER
# ==========================================================

def log(message):
    tag = threading.current_thread().name
    print(
        f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}][{tag}] {message}",
        flush=True
    )


# ==========================================================
# HELPERS
# ==========================================================

def safe_folder_name(name):
    return re.sub(r'[<>:"/\\|?*]', '_', str(name).strip())


def slugify(text):
    text = str(text).strip().lower()
    text = re.sub(r"[^a-z0-9]+", "-", text)
    return text.strip("-")


def clean_game_name(raw):
    name = str(raw).replace("\r", " ").replace("\n", " ")
    name = re.sub(r"\s+", " ", name).strip()
    return name


def slug_from_url(url):
    return str(url).strip().rstrip("/").split("/")[-1]


def autocrop_black_borders(img, threshold=18):
    rgb = img.convert("RGB")
    bg = Image.new("RGB", rgb.size, (0, 0, 0))
    diff = ImageChops.difference(rgb, bg)
    diff = diff.convert("L").point(lambda p: 255 if p > threshold else 0)
    bbox = diff.getbbox()
    if bbox:
        return img.crop(bbox)
    return img


def save_resized(img, path):
    target_w, target_h = OUTPUT_WIDTH, OUTPUT_HEIGHT
    src_w, src_h = img.size

    scale = min(target_w / src_w, target_h / src_h)
    new_w = max(1, round(src_w * scale))
    new_h = max(1, round(src_h * scale))

    resized = img.convert("RGB").resize((new_w, new_h), Image.LANCZOS)

    canvas = Image.new("RGB", (target_w, target_h), (0, 0, 0))
    offset_x = (target_w - new_w) // 2
    offset_y = (target_h - new_h) // 2
    canvas.paste(resized, (offset_x, offset_y))

    canvas.save(path)
    resized.close()
    canvas.close()


def images_look_identical(path_a, path_b, threshold=IDENTICAL_DIFF_THRESHOLD):
    try:
        if not os.path.exists(path_a) or not os.path.exists(path_b):
            return False
        img_a = Image.open(path_a).convert("L").resize((64, 64))
        img_b = Image.open(path_b).convert("L").resize((64, 64))
        diff = ImageChops.difference(img_a, img_b)
        mean_diff = ImageStat.Stat(diff).mean[0]
        img_a.close()
        img_b.close()
        return mean_diff < threshold
    except Exception as e:
        log(f"images_look_identical comparison failed : {e}")
        return False


# ==========================================================
# RESUME / STATUS TRACKING
# ==========================================================

def init_csv_files():
    if not os.path.exists(COMPLETED_CSV):
        with open(COMPLETED_CSV, "w", newline="", encoding="utf-8") as f:
            csv.writer(f).writerow(["timestamp", "game_name", "slug", "url", "status"])
    if not os.path.exists(FAILED_CSV):
        with open(FAILED_CSV, "w", newline="", encoding="utf-8") as f:
            csv.writer(f).writerow(["timestamp", "game_name", "slug", "url", "error"])


def archive_old_logs():
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    for path in (COMPLETED_CSV, FAILED_CSV):
        if os.path.exists(path):
            backup = path.replace(".csv", f"_backup_{stamp}.csv")
            os.rename(path, backup)
            log(f"Archived previous log : {path} -> {backup}")
    init_csv_files()


def load_completed_games():
    completed = set()
    if os.path.exists(COMPLETED_CSV):
        with open(COMPLETED_CSV, "r", newline="", encoding="utf-8") as f:
            for row in csv.DictReader(f):
                name = (row.get("game_name") or "").strip().lower()
                if name:
                    completed.add(name)
    return completed


def record_success(game_name, slug, url):
    with csv_lock:
        with open(COMPLETED_CSV, "a", newline="", encoding="utf-8") as f:
            csv.writer(f).writerow([datetime.now(), game_name, slug, url, "SUCCESS"])


def record_failure(game_name, slug, url, error):
    with csv_lock:
        with open(FAILED_CSV, "a", newline="", encoding="utf-8") as f:
            csv.writer(f).writerow([datetime.now(), game_name, slug, url, str(error)])


def count_existing_screenshots(folder):
    if not os.path.isdir(folder):
        return 0
    count = 0
    for fn in os.listdir(folder):
        if re.search(r"_screenshot_\d{3}\.png$", fn):
            count += 1
    return count


def get_resume_shot_count(folder, game_name):
    """
    Returns how many sequential screenshots already exist on disk for
    this game, so the capture loop can resume right after the last one
    instead of starting over from screenshot 1.
    """
    if not os.path.isdir(folder):
        return 0

    safe_name = safe_folder_name(game_name)
    count = 0
    while count < TOTAL_SCREENSHOTS:
        n = count + 1
        shot_path = os.path.join(folder, f"{safe_name}_screenshot_{n:03d}.png")
        if os.path.exists(shot_path):
            count = n
        else:
            break
    return count


def is_game_already_done(game_name, completed_set):
    if game_name.strip().lower() in completed_set:
        return True
    folder = os.path.join(ROOT_FOLDER, safe_folder_name(game_name))
    if count_existing_screenshots(folder) >= EXPECTED_SHOTS_PER_GAME:
        return True
    return False


def mark_progress(total_to_process):
    global progress_done
    with progress_lock:
        progress_done += 1
        done = progress_done
    log(f"OVERALL PROGRESS : {done}/{total_to_process} games processed this run")


# ==========================================================
# DISMISS WIN / BONUS OVERLAYS
# ==========================================================

def dismiss_overlays(driver, game_frame, timeout=6):
    clicked_any = False
    deadline    = time.time() + timeout

    while time.time() < deadline:
        found_this_round = False
        contexts = [None]
        if game_frame is not None:
            contexts.append(game_frame)

        for ctx in contexts:
            try:
                driver.switch_to.default_content()
                if ctx is not None:
                    driver.switch_to.frame(ctx)

                for sel in DISMISS_SELECTORS:
                    els = driver.find_elements(By.CSS_SELECTOR, sel)
                    for el in els:
                        try:
                            if el.is_displayed():
                                driver.execute_script(
                                    "arguments[0].scrollIntoView(true);", el
                                )
                                driver.execute_script(
                                    "arguments[0].click();", el
                                )
                                log(f"Dismissed overlay : {sel}")
                                clicked_any      = True
                                found_this_round = True
                                time.sleep(0.4)
                        except Exception:
                            pass

            except Exception as e:
                log(f"dismiss_overlays context switch error : {e}")

            finally:
                driver.switch_to.default_content()

        if not found_this_round:
            break

        time.sleep(0.5)

    driver.switch_to.default_content()
    return clicked_any


# ==========================================================
# CLICK START BUTTON
# ==========================================================

def click_start_button(driver, selector=".start-button-inner", timeout=20, poll=1):
    end_time = time.time() + timeout

    while time.time() < end_time:
        driver.switch_to.default_content()

        elements = driver.find_elements(By.CSS_SELECTOR, selector)
        if elements:
            try:
                el = elements[0]
                driver.execute_script("arguments[0].scrollIntoView(true);", el)
                driver.execute_script("arguments[0].click();", el)
                log("Start button found in main document")
                return True
            except Exception as e:
                log(f"Click attempt in main document failed : {e}")

        iframes = driver.find_elements(By.TAG_NAME, "iframe")
        for frame in iframes:
            try:
                driver.switch_to.frame(frame)
                elements = driver.find_elements(By.CSS_SELECTOR, selector)
                if elements:
                    el = elements[0]
                    driver.execute_script("arguments[0].scrollIntoView(true);", el)
                    driver.execute_script("arguments[0].click();", el)
                    log("Start button found inside an iframe")
                    driver.switch_to.default_content()
                    return True
            except Exception as e:
                log(f"Click attempt inside iframe failed : {e}")
            finally:
                driver.switch_to.default_content()

        time.sleep(poll)

    return False


# ==========================================================
# LOCATE GAME IFRAME  (largest by area)
# ==========================================================

def get_main_iframe(driver):
    driver.switch_to.default_content()
    iframes = driver.find_elements(By.TAG_NAME, "iframe")
    if not iframes:
        return None
    best, best_area = None, 0
    for frame in iframes:
        try:
            area = frame.size["width"] * frame.size["height"]
            if area > best_area:
                best_area = area
                best      = frame
        except Exception:
            continue
    return best


# ==========================================================
# LOCATE GAME CANVAS  (largest by area, inside iframe)
# ==========================================================

def get_game_canvas(driver, game_frame):
    if game_frame is None:
        return None
    driver.switch_to.default_content()
    driver.switch_to.frame(game_frame)
    canvases = driver.find_elements(By.TAG_NAME, "canvas")
    if not canvases:
        return None
    best, best_area = None, 0
    for c in canvases:
        try:
            area = c.size["width"] * c.size["height"]
            if area > best_area:
                best_area = area
                best      = c
        except Exception:
            continue
    return best


# ==========================================================
# LOCATE STYLED "CARD" CONTAINER
# ==========================================================

def get_game_card_container(driver, game_frame):
    if game_frame is None:
        return None

    try:
        driver.switch_to.default_content()
        driver.execute_script(
            "arguments[0].scrollIntoView({block:'center', inline:'center'});",
            game_frame
        )
        time.sleep(0.2)
    except Exception as e:
        log(f"scrollIntoView before card-container search failed : {e}")

    script = """
    function fitsInViewport(rect) {
        return (
            rect.left >= 0 &&
            rect.top >= 0 &&
            rect.right <= window.innerWidth &&
            rect.bottom <= window.innerHeight
        );
    }

    function findFramedContainer(iframeEl, targetAspect) {
        let el = iframeEl;
        const iframeRect = iframeEl.getBoundingClientRect();

        const candidates = [];

        while (el && el.parentElement) {
            el = el.parentElement;
            const style = window.getComputedStyle(el);
            const rect = el.getBoundingClientRect();
            if (rect.width <= 0 || rect.height <= 0) continue;
            if (!fitsInViewport(rect)) continue;

            const hasRadius   = parseFloat(style.borderRadius) > 0;
            const isWider     = rect.width > iframeRect.width + 20;
            const notAbsurd   = rect.width < iframeRect.width * 8;
            const hasOverflow = style.overflow === 'hidden' ||
                                 style.overflowX === 'hidden' ||
                                 style.overflowY === 'hidden';
            const hasBgImage  = style.backgroundImage && style.backgroundImage !== 'none';

            const isPrimaryMatch   = hasRadius && isWider && notAbsurd;
            const isSecondaryMatch = hasOverflow && hasBgImage && isWider && notAbsurd;

            if (isPrimaryMatch || isSecondaryMatch) {
                const aspect = rect.width / rect.height;
                const score  = Math.abs(aspect - targetAspect);
                candidates.push({ el: el, score: score });
            }
        }

        if (candidates.length === 0) return null;

        candidates.sort((a, b) => a.score - b.score);
        return candidates[0].el;
    }
    return findFramedContainer(arguments[0], arguments[1]);
    """
    target_aspect = OUTPUT_WIDTH / OUTPUT_HEIGHT

    try:
        driver.switch_to.default_content()
        container = driver.execute_script(script, game_frame, target_aspect)
        if container is not None:
            try:
                rect = driver.execute_script(
                    "const r = arguments[0].getBoundingClientRect();"
                    "return {w: Math.round(r.width), h: Math.round(r.height)};",
                    container
                )
                iframe_rect = game_frame.rect
                log(
                    f"Card container chosen: {rect['w']}x{rect['h']}  "
                    f"(aspect {round(rect['w']/max(rect['h'],1), 2)}, target {round(target_aspect, 2)}; "
                    f"iframe was {iframe_rect['width']}x{iframe_rect['height']})"
                )
            except Exception:
                pass
        return container
    except Exception as e:
        log(f"get_game_card_container failed : {e}")
        return None


# ==========================================================
# SCREENSHOT HELPER
# ==========================================================

def take_screenshot(driver, game_frame, path):

    try:
        container = get_game_card_container(driver, game_frame)
        if container is not None:
            tmp = path.replace(".png", "_card.png")
            container.screenshot(tmp)

            img = Image.open(tmp)
            w, h = img.size
            log(f"Card container screenshot size: {w}x{h}")

            save_resized(img, path)
            img.close()

            try:
                os.remove(tmp)
            except Exception:
                pass

            log(f"Screenshot saved via styled card container -> resized to {OUTPUT_WIDTH}x{OUTPUT_HEIGHT}")
            return
        else:
            log("No in-viewport card container found — falling back to iframe screenshot")
    except Exception as e:
        log(f"Card container screenshot failed : {e}")
        driver.switch_to.default_content()

    if game_frame is not None:
        try:
            driver.switch_to.default_content()

            driver.execute_script(
                "arguments[0].scrollIntoView({block:'center', inline:'center'});",
                game_frame
            )
            time.sleep(0.2)

            tmp = path.replace(".png", "_iframe.png")
            game_frame.screenshot(tmp)

            img = Image.open(tmp)
            w, h = img.size
            log(f"Iframe screenshot size: {w}x{h}")

            cropped = img.crop((0, 0, w, h))
            img.close()

            tight = autocrop_black_borders(cropped)
            cropped.close()

            save_resized(tight, path)
            tight.close()

            try:
                os.remove(tmp)
            except Exception:
                pass

            log(f"Screenshot saved via iframe element -> resized to {OUTPUT_WIDTH}x{OUTPUT_HEIGHT}")
            return

        except Exception as e:
            log(f"Iframe element screenshot failed : {e}")
            driver.switch_to.default_content()

    try:
        canvas = get_game_canvas(driver, game_frame)
        if canvas is not None:
            tmp = path.replace(".png", "_canvas.png")
            canvas.screenshot(tmp)
            driver.switch_to.default_content()

            img = Image.open(tmp)
            log(f"Canvas screenshot size: {img.size}")
            save_resized(img, path)
            img.close()

            try:
                os.remove(tmp)
            except Exception:
                pass

            log(f"Screenshot saved via canvas element -> resized to {OUTPUT_WIDTH}x{OUTPUT_HEIGHT}")
            return

        driver.switch_to.default_content()

    except Exception as e:
        log(f"Canvas screenshot failed : {e}")
        driver.switch_to.default_content()

    try:
        driver.switch_to.default_content()
        hide_scrollbars(driver)
        tmp = path.replace(".png", "_win.png")
        driver.save_screenshot(tmp)

        img = Image.open(tmp)
        full_w, full_h = img.size
        log(f"Window screenshot size: {full_w}x{full_h}")

        top    = NAVBAR_HEIGHT
        bottom = full_h
        left   = 0
        right  = min(full_w, OUTPUT_WIDTH)
        cropped = img.crop((left, top, right, bottom))
        img.close()

        tight = autocrop_black_borders(cropped)
        cropped.close()

        save_resized(tight, path)
        tight.close()

        try:
            os.remove(tmp)
        except Exception:
            pass

        log(f"Screenshot saved via window crop -> resized to {OUTPUT_WIDTH}x{OUTPUT_HEIGHT}")

    except Exception as e:
        log(f"All screenshot strategies failed : {e}")


# ==========================================================
# PREVENT SPACEBAR FROM SCROLLING THE PAGE
# ==========================================================

def prevent_space_scroll(driver, game_frame=None):
    script = """
    if (!window.__spacebarScrollBlocked) {
        window.__spacebarScrollBlocked = true;
        window.addEventListener('keydown', function(e) {
            if (e.code === 'Space' || e.keyCode === 32) {
                e.preventDefault();
            }
        }, true);
    }
    """
    try:
        driver.switch_to.default_content()
        driver.execute_script(script)
    except Exception as e:
        log(f"Could not install top-level spacebar guard : {e}")

    if game_frame is not None:
        try:
            driver.switch_to.frame(game_frame)
            driver.execute_script(script)
        except Exception as e:
            log(f"Could not install iframe spacebar guard : {e}")
        finally:
            driver.switch_to.default_content()


# ==========================================================
# HIDE SCROLLBARS (so they never bleed into a screenshot)
# ==========================================================

def hide_scrollbars(driver, game_frame=None):
    """
    Injects a <style> tag that hides scrollbars and disables overflow
    on the page, so that when take_screenshot() falls back to a raw
    window screenshot (no clean card-container or iframe element
    match), a visible browser scrollbar doesn't end up baked into the
    saved image. Safe to call repeatedly - it checks for an existing
    tag before adding another.
    """
    style_script = """
    if (!document.getElementById('__no_scrollbar_style__')) {
        var style = document.createElement('style');
        style.id = '__no_scrollbar_style__';
        style.innerHTML = `
            html, body { overflow: hidden !important; }
            *::-webkit-scrollbar { display: none !important; width: 0 !important; height: 0 !important; }
            * { scrollbar-width: none !important; -ms-overflow-style: none !important; }
        `;
        document.head.appendChild(style);
    }
    """
    try:
        driver.switch_to.default_content()
        driver.execute_script(style_script)
    except Exception as e:
        log(f"Could not inject top-level scrollbar-hide style : {e}")

    if game_frame is not None:
        try:
            driver.switch_to.frame(game_frame)
            driver.execute_script(style_script)
        except Exception as e:
            log(f"Could not inject iframe scrollbar-hide style : {e}")
        finally:
            driver.switch_to.default_content()


# ==========================================================
# PRESS SPACEBAR INSIDE THE GAME
# ==========================================================

def press_spacebar_in_game(driver, game_frame):
    try:
        driver.switch_to.default_content()
        if game_frame is not None:
            driver.switch_to.frame(game_frame)
            canvases = driver.find_elements(By.TAG_NAME, "canvas")
            target   = canvases[0] if canvases else driver.find_element(By.TAG_NAME, "body")
            target.click()
            target.send_keys(Keys.SPACE)
        else:
            body = driver.find_element(By.TAG_NAME, "body")
            body.send_keys(Keys.SPACE)
    except Exception as e:
        log(f"Spacebar press failed, falling back to top-level body : {e}")
        try:
            driver.switch_to.default_content()
            driver.find_element(By.TAG_NAME, "body").send_keys(Keys.SPACE)
        except Exception as e2:
            log(f"Fallback spacebar press also failed : {e2}")
    finally:
        driver.switch_to.default_content()


# ==========================================================
# WAIT WHILE PERIODICALLY PRESSING SPACEBAR
# (used during LOAD_WAIT / START_BUTTON_WAIT so a splash/loading
# screen that needs an input "poke" doesn't just sit there for the
# full wait duration with no interaction)
# ==========================================================

def wait_with_periodic_spacebar(driver, total_wait, interval=LOAD_WAIT_SPACEBAR_INTERVAL, label="loading"):
    """
    Sleeps for `total_wait` seconds total, but every `interval` seconds
    re-locates the game iframe (it may not exist yet early in loading)
    and presses spacebar once, instead of doing one long uninterrupted
    sleep. If interval is falsy, this just does a plain sleep (old
    behavior).
    """
    if not interval or interval <= 0:
        time.sleep(total_wait)
        return

    elapsed = 0
    while elapsed < total_wait:
        step = min(interval, total_wait - elapsed)
        time.sleep(step)
        elapsed += step
        try:
            frame = get_main_iframe(driver)
            press_spacebar_in_game(driver, frame)
            log(f"[{label}] periodic spacebar press ({elapsed}/{total_wait}s)")
        except Exception as e:
            log(f"[{label}] periodic spacebar press failed at {elapsed}s : {e}")
        finally:
            driver.switch_to.default_content()


# ==========================================================
# AUTOPLAY BUTTON
# ==========================================================

def dispatch_pointer_click(driver, el):
    """
    Dispatch a full pointerdown -> mousedown -> pointerup -> mouseup ->
    click event sequence at the element's own center coordinates.
    Many canvas/SVG game UIs listen for real pointer/mouse events
    rather than a plain synthetic .click(), which can "succeed" with
    no error while the game itself never registers the input.
    """
    dispatch_script = """
    const el = arguments[0];
    const rect = el.getBoundingClientRect();
    const x = rect.left + rect.width / 2;
    const y = rect.top + rect.height / 2;
    const opts = {
        bubbles: true, cancelable: true, view: window,
        clientX: x, clientY: y, button: 0
    };
    ['pointerdown', 'mousedown', 'pointerup', 'mouseup', 'click'].forEach(type => {
        const EventCtor = type.startsWith('pointer') ? PointerEvent : MouseEvent;
        el.dispatchEvent(new EventCtor(type, opts));
    });
    """
    driver.execute_script(dispatch_script, el)


def find_autoplay_element(driver, game_frame, selector=AUTOPLAY_BUTTON_SELECTOR):
    """Search the main document AND the game iframe for a visible
    autoplay element. Returns (element, context) where context is
    either None (main doc) or the game_frame iframe element - you need
    that context to know which frame to switch back into to click it."""
    contexts = [None]
    if game_frame is not None:
        contexts.append(game_frame)

    for ctx in contexts:
        try:
            driver.switch_to.default_content()
            if ctx is not None:
                driver.switch_to.frame(ctx)
            els = driver.find_elements(By.CSS_SELECTOR, selector)
            for el in els:
                try:
                    if el.is_displayed():
                        driver.switch_to.default_content()
                        return el, ctx
                except Exception:
                    continue
        except Exception as e:
            log(f"find_autoplay_element context search failed : {e}")
        finally:
            driver.switch_to.default_content()

    return None, None


def click_autoplay_button(driver, game_frame):
    """
    Try to trigger autoplay. First looks for a real DOM element
    (AUTOPLAY_BUTTON_SELECTOR) in the main document or the game iframe.
    If none is found/visible, falls back to a coordinate click at a
    fixed fraction (AUTOPLAY_X_FRAC/Y_FRAC) of the game canvas's own
    bounding box - for games that render their controls inside the
    canvas itself (WebGL/Pixi) with no real DOM node to click.

    Returns True if a click was attempted, False otherwise.
    """
    el, ctx = find_autoplay_element(driver, game_frame)
    if el is not None:
        log("Autoplay DOM element found via selector — attempting click")
        try:
            driver.switch_to.default_content()
            if ctx is not None:
                driver.switch_to.frame(ctx)
            driver.execute_script("arguments[0].scrollIntoView(true);", el)
            dispatch_pointer_click(driver, el)
            log("Clicked autoplay button (DOM, dispatched pointer/mouse event sequence)")
            driver.switch_to.default_content()
            time.sleep(1.5)
            _handle_autoplay_picker_panel(driver, game_frame)
            return True
        except Exception as e:
            log(f"Autoplay DOM click failed : {e}")
            driver.switch_to.default_content()
    else:
        log("Autoplay: no DOM element matched AUTOPLAY_BUTTON_SELECTOR — trying canvas coordinate fallback")

    try:
        canvas = get_game_canvas(driver, game_frame)
        if canvas is None:
            log("Autoplay: no DOM button and no canvas found - giving up")
            driver.switch_to.default_content()
            return False

        driver.switch_to.default_content()
        driver.switch_to.frame(game_frame)

        size = canvas.size  # {'width': ..., 'height': ...}
        target_x = size["width"] * AUTOPLAY_X_FRAC
        target_y = size["height"] * AUTOPLAY_Y_FRAC
        offset_x = int(target_x - size["width"] / 2)
        offset_y = int(target_y - size["height"] / 2)

        ActionChains(driver).move_to_element(canvas).move_by_offset(
            offset_x, offset_y
        ).click().perform()

        log(
            f"Clicked autoplay via canvas coordinate fallback "
            f"({AUTOPLAY_X_FRAC:.2f}, {AUTOPLAY_Y_FRAC:.2f} of canvas "
            f"{size['width']}x{size['height']})"
        )
        driver.switch_to.default_content()
        time.sleep(1.5)
        _handle_autoplay_picker_panel(driver, game_frame)
        return True

    except Exception as e:
        log(f"Autoplay coordinate click failed : {e}")
        driver.switch_to.default_content()
        return False


def _handle_autoplay_picker_panel(driver, game_frame):
    """
    After the initial autoplay click, this game opens a picker panel
    with a "+" button to increase the spin count and a confirm/spin
    button to actually start the autoplay run. Click "+" AUTOPLAY_PLUS_CLICKS
    times, then click confirm. No-op (just logs) if either element
    isn't found - some games may not need this step at all.
    """
    # ---- Click "+" AUTOPLAY_PLUS_CLICKS times ----
    plus_el, plus_ctx = find_autoplay_element(driver, game_frame, selector=AUTOPLAY_PLUS_SELECTOR)
    if plus_el is not None:
        try:
            driver.switch_to.default_content()
            if plus_ctx is not None:
                driver.switch_to.frame(plus_ctx)
            for i in range(1, AUTOPLAY_PLUS_CLICKS + 1):
                # Re-find each time in case the DOM node gets replaced
                # between clicks (some SVG UIs swap nodes on state change).
                els = driver.find_elements(By.CSS_SELECTOR, AUTOPLAY_PLUS_SELECTOR)
                if not els:
                    log(f"Autoplay '+' button disappeared after {i - 1} click(s) — stopping early")
                    break
                dispatch_pointer_click(driver, els[0])
                log(f"Clicked autoplay '+' button ({i}/{AUTOPLAY_PLUS_CLICKS})")
                time.sleep(AUTOPLAY_PLUS_CLICK_DELAY)
        except Exception as e:
            log(f"Autoplay '+' button click sequence failed : {e}")
        finally:
            driver.switch_to.default_content()
    else:
        log("No autoplay '+' button found — skipping spin-count increase (may not be required)")

    # ---- Click confirm/spin button to start the autoplay run ----
    confirm_el, confirm_ctx = find_autoplay_element(driver, game_frame, selector=AUTOPLAY_CONFIRM_SELECTOR)
    if confirm_el is not None:
        try:
            driver.switch_to.default_content()
            if confirm_ctx is not None:
                driver.switch_to.frame(confirm_ctx)
            dispatch_pointer_click(driver, confirm_el)
            log("Clicked autoplay confirm/spin button — autoplay should now be running")
        except Exception as e:
            log(f"Autoplay confirm button click failed : {e}")
        finally:
            driver.switch_to.default_content()
    else:
        log("No autoplay confirm button found — autoplay picker may not have opened, "
            "or autoplay already started directly")


# ==========================================================
# BUILD A CHROME DRIVER FOR ONE WORKER
# ==========================================================

def build_driver(worker_index):
    options = webdriver.ChromeOptions()
    options.add_argument("--start-maximized")
    options.add_argument("--disable-blink-features=AutomationControlled")

    profile_dir = os.path.abspath(f"chrome_profile_worker_{worker_index}")
    options.add_argument(f"--user-data-dir={profile_dir}")

    options.add_argument(f"--window-position={worker_index * (WINDOW_WIDTH + 40)},0")

    driver = webdriver.Chrome(
        service=Service(ChromeDriverManager().install()),
        options=options
    )
    return driver


# ==========================================================
# SIMPLE CAPTURE LOOP
# ==========================================================

def run_simple_capture_loop(
    driver,
    game_frame,
    folder,
    game_name,
    resume_count,
    autoplay_active,
    total_screenshots=TOTAL_SCREENSHOTS,
    wait_seconds=SCREENSHOT_WAIT_SECONDS,
):
    """
    Repeats: press spacebar (spin) -> wait `wait_seconds` -> take one
    screenshot, until `total_screenshots` screenshots exist for this
    game. If autoplay_active, the spacebar press is skipped each cycle
    (the game keeps spinning on its own).
    """
    safe_name = safe_folder_name(game_name)
    shots_taken = resume_count

    log(
        f"Starting simple capture loop: shot {shots_taken + 1}/{total_screenshots} "
        f"(wait {wait_seconds}s before each screenshot"
        f"{', autoplay active — no manual spacebar presses' if autoplay_active else ''})"
    )

    while shots_taken < total_screenshots:

        if not autoplay_active:
            press_spacebar_in_game(driver, game_frame)
            log("Spacebar pressed — spin started")

        time.sleep(wait_seconds)

        dismiss_overlays(driver, game_frame, timeout=2)

        shots_taken += 1
        shot_path = os.path.join(folder, f"{safe_name}_screenshot_{shots_taken:03d}.png")
        take_screenshot(driver, game_frame, shot_path)
        log(f"[{shots_taken}/{total_screenshots}] Screenshot saved")

    log("Simple capture loop complete")


# ==========================================================
# PROCESS A SINGLE GAME  (one full timed-capture cycle)
# ==========================================================

def process_one_game(driver, wait, game_name, url):
    slug   = slug_from_url(url)
    folder = os.path.join(ROOT_FOLDER, safe_folder_name(game_name))
    os.makedirs(folder, exist_ok=True)

    resume_count = 0 if RESTART_FROM_SCRATCH else get_resume_shot_count(folder, game_name)

    log("=" * 100)
    log(f"GAME NAME : {game_name}")
    log(f"SLUG      : {slug}")
    log(f"URL       : {url}")
    if resume_count > 0:
        log(f"RESUMING  : {resume_count} screenshot(s) already captured — continuing at shot {resume_count + 1}")
    log("=" * 100)

    if resume_count >= TOTAL_SCREENSHOTS:
        log("All screenshots already captured for this game — nothing left to do")
        return slug, url

    driver.get(url)
    log("Page opened")
    time.sleep(5)
    hide_scrollbars(driver)

    # ----------------------------------------------------------
    # STEP 1 — Play button, with retries + verification.
    # ----------------------------------------------------------
    play_button_clicked = False
    for attempt in range(1, 4):
        try:
            play_button = wait.until(
                EC.element_to_be_clickable(
                    (By.CSS_SELECTOR, ".play-btn__triangle")
                )
            )
            play_button.click()
            time.sleep(1.5)

            still_present = driver.find_elements(By.CSS_SELECTOR, ".play-btn__triangle")
            if not still_present or not still_present[0].is_displayed():
                log(f"Play button clicked and confirmed gone (attempt {attempt})")
                play_button_clicked = True
                break
            else:
                log(f"Play button still visible after click — retrying (attempt {attempt})")
        except Exception as e:
            log(f"Play button attempt {attempt} failed : {e}")
            time.sleep(1)

    if not play_button_clicked:
        log("Play button never confirmed clicked after 3 attempts — continuing anyway")

    log(f"Waiting {LOAD_WAIT} seconds for game loading (pressing spacebar every "
        f"{LOAD_WAIT_SPACEBAR_INTERVAL}s)")
    wait_with_periodic_spacebar(
        driver, LOAD_WAIT, interval=LOAD_WAIT_SPACEBAR_INTERVAL, label="load-wait"
    )

    # ----------------------------------------------------------
    # STEP 2 — Start button (inside the game iframe), with retries.
    # ----------------------------------------------------------
    clicked = False
    for attempt in range(1, 3):
        clicked = click_start_button(
            driver,
            selector=".start-button-inner",
            timeout=20,
            poll=1
        )
        driver.switch_to.default_content()
        if clicked:
            break
        log(f"Start button not found on attempt {attempt} — retrying")
        time.sleep(2)

    if clicked:
        log("Start button clicked and confirmed")
        log(f"Waiting {START_BUTTON_WAIT} seconds for game to be ready (pressing "
            f"spacebar every {LOAD_WAIT_SPACEBAR_INTERVAL}s)")
        wait_with_periodic_spacebar(
            driver, START_BUTTON_WAIT, interval=LOAD_WAIT_SPACEBAR_INTERVAL,
            label="start-button-wait"
        )
    else:
        log("Start button not found after retries — saving debug screenshot")
        debug_path = os.path.join(
            folder,
            f"{safe_folder_name(game_name)}_debug_start_button_missing.png"
        )
        driver.save_screenshot(debug_path)
        log(f"Saved debug screenshot : {debug_path}")

    driver.set_window_rect(
        width=WINDOW_WIDTH,
        height=WINDOW_HEIGHT
    )
    log(f"Window set to {WINDOW_WIDTH}x{WINDOW_HEIGHT}")
    time.sleep(2)

    game_frame = get_main_iframe(driver)
    if game_frame is not None:
        log(f"Game iframe located — size: {game_frame.size}")
    else:
        log("No iframe found — using top-level page")

    prevent_space_scroll(driver, game_frame)
    hide_scrollbars(driver, game_frame)

    # ----------------------------------------------------------
    # STEP 3 — Initial spacebar press, with a couple of retries.
    # ----------------------------------------------------------
    for attempt in range(1, 3):
        press_spacebar_in_game(driver, game_frame)
        log(f"Initial spacebar pressed (attempt {attempt})")
        time.sleep(5)
        if dismiss_overlays(driver, game_frame, timeout=4):
            log("Overlay detected and dismissed after initial spacebar — game is responsive")
            break

    # ----------------------------------------------------------
    # STEP 4 — Optionally trigger autoplay. When this succeeds, the
    # capture loop below still takes a screenshot every cycle, but
    # skips pressing spacebar (the game is auto-spinning on its own).
    # ----------------------------------------------------------
    autoplay_active = False
    if USE_AUTOPLAY:
        autoplay_active = click_autoplay_button(driver, game_frame)
        if autoplay_active:
            log("Autoplay triggered — capture loop will skip manual spacebar presses")
        else:
            log("Autoplay could not be triggered — falling back to manual spacebar presses")

    # ----------------------------------------------------------
    # STEP 5 — Sync with other workers, then run the capture loop:
    # spin -> wait SCREENSHOT_WAIT_SECONDS -> screenshot, repeated
    # until TOTAL_SCREENSHOTS shots exist.
    # ----------------------------------------------------------
    sync_before_capture(game_name)

    run_simple_capture_loop(
        driver,
        game_frame,
        folder,
        game_name,
        resume_count=resume_count,
        autoplay_active=autoplay_active,
    )

    return slug, url


# ==========================================================
# WORKER
# ==========================================================

def worker_loop(worker_index, work_queue, total_to_process):
    driver = build_driver(worker_index)
    wait   = WebDriverWait(driver, 20)

    try:
        while True:
            try:
                game_name, url = work_queue.get_nowait()
            except queue.Empty:
                break

            slug = slug_from_url(url)

            try:
                process_one_game(driver, wait, game_name, url)
                log(f"SUCCESS : {game_name}")
                record_success(game_name, slug, url)
            except Exception as e:
                log(f"FAILED : {game_name}")
                log(str(e))
                record_failure(game_name, slug, url, e)
            finally:
                mark_progress(total_to_process)
                work_queue.task_done()
    finally:
        try:
            driver.quit()
        except Exception:
            pass
        log("Driver closed — worker finished")


# ==========================================================
# MAIN
# ==========================================================

if __name__ == "__main__":

    if RESTART_FROM_SCRATCH:
        archive_old_logs()
    else:
        init_csv_files()

    df = pd.read_excel(EXCEL_FILE)

    col_lookup = {str(c).strip().lower(): c for c in df.columns}
    game_col   = col_lookup.get("game", df.columns[0])
    url_col    = col_lookup.get("url", df.columns[1])

    games = []
    for raw_name, raw_url in df[[game_col, url_col]].dropna(how="any").values.tolist():
        name = clean_game_name(raw_name)
        url  = str(raw_url).strip()
        if name and url:
            games.append((name, url))

    completed_set = set() if RESTART_FROM_SCRATCH else load_completed_games()

    work_queue = queue.Queue()
    skipped    = []

    for name, url in games:
        if (not RESTART_FROM_SCRATCH) and is_game_already_done(name, completed_set):
            skipped.append(name)
        else:
            work_queue.put((name, url))

    total_to_process = work_queue.qsize()

    log("=" * 100)
    log(f"MODE                    : {'FRESH RESTART (all games re-scraped)' if RESTART_FROM_SCRATCH else 'RESUME (skip already-done games)'}")
    log(f"TOTAL GAMES IN EXCEL    : {len(games)}")
    log(f"ALREADY DONE (SKIPPED)  : {len(skipped)}")
    log(f"REMAINING TO SCRAPE NOW : {total_to_process}")
    log(f"PARALLEL WORKERS        : {NUM_WORKERS}")
    log(f"AUTOPLAY                : {'ENABLED' if USE_AUTOPLAY else 'disabled'}")
    log(f"SCREENSHOT WAIT         : {SCREENSHOT_WAIT_SECONDS}s before each screenshot")
    log(f"TOTAL SCREENSHOTS/GAME  : {TOTAL_SCREENSHOTS}")
    log("=" * 100)

    if total_to_process == 0:
        log("Nothing to do — every game already has a full set of screenshots.")
    else:
        threads = []
        for i in range(NUM_WORKERS):
            t = threading.Thread(
                target=worker_loop,
                args=(i, work_queue, total_to_process),
                name=f"Worker-{i}"
            )
            t.start()
            threads.append(t)

        try:
            for t in threads:
                t.join()
        except KeyboardInterrupt:
            log("=" * 100)
            log("STOPPED BY USER (Ctrl+C).")
            log("Progress so far is already saved to disk. Just re-run the script:")
            log("  - fully finished games will be skipped")
            log("  - a game that was mid-way through will resume at its next")
            log("    incomplete screenshot instead of starting over from shot 1")
            log("=" * 100)
            raise

    log("=" * 100)
    log("ALL GAMES COMPLETED FOR THIS RUN")
    log(f"See {COMPLETED_CSV} for successes and {FAILED_CSV} for failures.")
    log("=" * 100)