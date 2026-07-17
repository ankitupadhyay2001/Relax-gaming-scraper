# Relax Gaming Scraper

A web scraper for automating the capture of slot game screenshots from Relax gaming demo sites. Includes both Playwright and Selenium-based implementations with support for multi-threaded concurrent scraping.

## Overview

This project automates the process of:
- Loading slot game demos from URLs
- Navigating through play buttons, start buttons, and spin mechanics
- Capturing before/after spin screenshots
- Handling games with content inside iframes
- Managing multiple concurrent scraping workers

## Project Structure

```
├── scraper.py              # Playwright-based scraper (single-threaded, headless mode)
├── scraper2.py             # Selenium-based scraper (multi-threaded, more robust)
├── completed_games.csv     # Log of successfully scraped games
├── failed_games.csv        # Log of failed scraping attempts
├── game_screenshots/       # Output directory for captured screenshots
├── chrome_profile_worker_*/ # Chrome profiles for concurrent workers (scraper2.py)
└── README.md               # This file
```

## Installation

### Prerequisites
- Python 3.7+
- Chrome/Chromium browser installed

### Setup

1. **For scraper.py (Playwright):**
   ```bash
   pip install playwright openpyxl
   playwright install chromium
   ```

2. **For scraper2.py (Selenium):**
   ```bash
   pip install pandas openpyxl pillow selenium webdriver-manager
   ```

## Usage

### Configuration

Both scrapers require configuration before running. Edit the config section at the top of each script:

**scraper.py:**
- `PLAY_BUTTON_SELECTOR` - CSS selector for play button
- `START_BUTTON_SELECTOR` - CSS selector for start button
- `SPIN_BUTTON_SELECTOR` - CSS selector for spin button
- `AUTOPLAY_BUTTON_SELECTOR` - CSS selector for autoplay button
- `SPIN_CYCLES` - Number of before/after screenshot pairs per game
- `VIEWPORT` - Browser window size

**scraper2.py:**
- `EXCEL_FILE` - Path to input Excel file with game URLs
- `NUM_WORKERS` - Number of concurrent scraping threads
- `TOTAL_SCREENSHOTS` - Total screenshots to capture per game
- `SCREENSHOT_WAIT_SECONDS` - Wait time between screenshots
- `USE_AUTOPLAY` - Enable autoplay mode for spinning

### Running the Scrapers

**Using Playwright (scraper.py):**

```bash
# Basic usage
python scraper.py --excel relax_found_11_games.xlsx --out screenshots

# Headless mode (no browser window)
python scraper.py --excel relax_found_11_games.xlsx --out screenshots --headless

# Scrape only specific game
python scraper.py --excel relax_found_11_games.xlsx --out screenshots --only "Cod of Thunder Dream Drop"

# Calibrate canvas-based controls (for games with custom WebGL/Pixi buttons)
python scraper.py --calibrate <url> --out screenshots
```

**Using Selenium (scraper2.py):**

```bash
# Multi-threaded scraping with 3 workers
python scraper2.py
```

The Selenium scraper will:
- Read games from the configured Excel file
- Distribute work across multiple workers
- Save screenshots to `game_screenshots/` organized by game name
- Log results to `completed_games.csv` and `failed_games.csv`
- Support resuming from partially completed runs (unless `RESTART_FROM_SCRATCH = True`)

## Key Features

### scraper.py (Playwright)
- Single-threaded, easier debugging
- Headless browser support
- Frame-aware element detection (searches iframes)
- Supports canvas-based controls (WebGL/Pixi games)
- Screenshot calibration utility
- Configurable wait times and button selectors

### scraper2.py (Selenium)
- Multi-threaded concurrent scraping (faster)
- Persistent Chrome profiles for each worker
- Autoplay automation support
- Screenshot post-processing
- Detailed logging (completed/failed games)
- Resume capability
- Popup/overlay dismissal
- Dynamic wait strategies

## Advanced Usage

### Canvas-Based Controls (WebGL/Pixi)

For games where autoplay or start buttons are rendered inside the game canvas (no DOM elements):

1. **Calibrate the position:**
   ```bash
   python scraper.py --calibrate <game-url> --out screenshots
   ```

2. **Update configuration:**
   ```python
   CANVAS_START_X_FRAC = 0.49   # Horizontal position (0-1)
   CANVAS_START_Y_FRAC = 0.93   # Vertical position (0-1)
   AUTOPLAY_X_FRAC = 0.87       # Autoplay X position
   AUTOPLAY_Y_FRAC = 0.55       # Autoplay Y position
   ```

### Handling Game-Specific Issues

If a game requires special handling:

1. Inspect the page (right-click → Inspect)
2. Find the exact CSS selectors or XPath for buttons
3. Update the `*_SELECTOR` configuration
4. Add selector to the respective lists in the config

### Excel Input Format

The input Excel file should have columns:
- `Game` - Game name
- `URL` - Direct URL to the game demo

Example:
| Game | URL |
|------|-----|
| Cod of Thunder Dream Drop | https://demo.relaxgaming.com/... |
| Wild Blood | https://demo.relaxgaming.com/... |

## Output

Screenshots are organized in the following structure:
```
game_screenshots/
├── Game Name 1/
│   ├── before_spin_0.png
│   ├── after_spin_0.png
│   ├── before_spin_1.png
│   ├── after_spin_1.png
│   └── ...
├── Game Name 2/
│   └── ...
└── ...
```

Completion status is tracked in CSV files:
- `completed_games.csv` - Successfully scraped games
- `failed_games.csv` - Games that failed with error details

## Troubleshooting

### Playwright Scraper

- **"Cannot find element"** - The game uses different button selectors. Inspect and update `*_SELECTOR` values.
- **Timeout errors** - Increase `WAIT_AFTER_PLAY`, `WAIT_AFTER_SPIN_CLICK` values.
- **Canvas controls not clicking** - Use `--calibrate` to find correct pixel coordinates.

### Selenium Scraper

- **Chrome driver issues** - `webdriver-manager` should auto-download, but check Chrome version compatibility.
- **Workers hanging** - Check `chrome_profile_worker_*/` directories are writable.
- **Screenshot quality** - Adjust `WINDOW_WIDTH`, `WINDOW_HEIGHT`, `OUTPUT_WIDTH`, `OUTPUT_HEIGHT`.
- **Autoplay not working** - Verify `AUTOPLAY_BUTTON_SELECTOR` matches the actual game's button.

## Notes

- Some games may have anti-scraping measures; use appropriate delays
- Chrome profiles are maintained separately for each worker to avoid conflicts
- Screenshots are automatically cropped to remove browser chrome
- Some games may require manual CAPTCHA interaction (not automated)

## Requirements

- Python 3.7+
- Chrome/Chromium browser
- Stable internet connection
- Excel file with game URLs and names
