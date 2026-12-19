# RSMS Activity Points Tracker

A small automation tool for students at Rajagiri (RSET) to pull together
every Activity Point submission scattered across the RSMS portal's
Class Code x Category dropdown grid, and get one Excel file with a real
summary: total approved points, a breakdown by category, and lists of
what's still pending or was rejected.

## Why this exists

The RSMS "Activity Point Form" only shows submissions for one Class Code and Category combination at a time, with no overview page. Checking your
total points means clicking through every combination by hand. This
script does that for you and builds a formatted report.

## What it does

1. Opens a browser window (your default browser if it's Chrome, Firefox
   or Edge, see [Choosing a browser](#choosing-a-browser)) and takes you
   to the RSMS login page.
2. Waits for you to log in with Google yourself (this can't and shouldn't
   be automated — no credentials are stored or entered by the script).
3. Once you land on the student home page, it reads your name off it
   (used for the output filename, see below), closes the visible browser
   window, and seamlessly transitions to headless background mode to open
   the Activity Point Form and read every Class Code and Category option.
4. For each combination, it clicks **"Add Activity"** — which only
   *reveals* the entry form and any existing submissions table, it does
   **not** submit anything — and scrapes the results table if one appears.
5. If a combination's dropdowns come back empty repeatedly — a known RSMS
   session glitch — the script closes the browser, walks you through
   logging in again, and resumes from that exact combination instead of
   skipping it. This is retried a few times before finally giving up and
   marking the combination as skipped, so a truly broken combination
   can't stall the whole run. Other, ordinary errors (e.g. a page timing
   out) get one more try in the same session before the combination is
   skipped.
6. Writes everything to an Excel file named after you — read straight off
   the portal as `<Your Name>.xlsx` (e.g. `NOEL_ANTONY_ALEX.xlsx`), falling
   back to `activity_points.xlsx` if your name can't be found on the page:
   - **Summary** sheet — total approved points, points broken down into
     Professional / Extracurricular / Leadership (auto-bucketed from each
     entry's own category label) with approved / pending / rejected counts
     per category, a listing of approved submissions with their point
     value, a listing of pending submissions, and a listing of rejected
     submissions (with reason, when the portal provides one).
   - **ActivityPoints** sheet — every scraped row, colour-coded by status
     (green = approved, yellow = pending, red = rejected). Fields that mean
     the same thing but are labeled differently per category (e.g. "Name of
     the organizing instituition", "Name of the offering agency", "Organized
     By...") are merged into one shared column instead of each spawning
     its own.
   - **Skipped** sheet — only appears if a combination failed after
     retries, so you can see what to re-check.

Progress is saved to disk after *every* combination, so an interruption
never loses what's already been scraped. If a file with that name already
exists, it's simply replaced — unless it's currently open in Excel, in
which case a new file with a numbered suffix (e.g. `NOEL_ANTONY_ALEX_1.xlsx`)
is created instead so the script never crashes over it.

## Important: read before running

- **This only reads data.** The script only ever clicks "Add Activity",
  which just displays your existing submissions — it never touches the
  actual `SUBMIT` button that would create a new activity point entry.
- **Google login is manual, on purpose.** A visible browser window opens
  and waits for you to sign in yourself. Nothing about your credentials
  is captured or stored.
- **Self-healing on session glitches.** If the site's dropdowns stop
  populating for a stretch, the script will close and reopen the browser
  automatically, prompt you to log in again, and pick up exactly where
  it left off.
- **This automates your own account for your own use.** Be mindful of
  your institution's terms of use before running bulk automation against
  any college system, and keep the request pace reasonable (the default
  delay between requests is deliberately conservative).
- Column names and page structure are based on the current RSMS layout
  as of writing. If the site changes, see the Troubleshooting section.

## Setup

Requires Python 3.8+.

```
python -m pip install playwright openpyxl
python -m playwright install chromium
```

If you use **Firefox**, also run this once:

```
python -m playwright install firefox
```

Playwright can drive the Chrome or Edge already installed on your
computer, but not your own Firefox: for Firefox it always uses its own
copy, which this command downloads. Your own Firefox, its profile and
its saved logins aren't touched. The Chromium download is a fallback for
computers without Chrome, Edge or Firefox.

## Usage

```
python activity_points_tracker.py
```

- The console says which browser it picked, and a window of it opens to
  the RSMS login page — log in with Google.
- The script waits (no timeout) until you reach the student home page,
  closes the browser window, and takes over in the background automatically.
- Progress prints to the console as it works through each combination.
- When it finishes (or if you stop it early), open the generated
  `<Your Name>.xlsx` — the Summary tab is first.

### Choosing a browser

By default the script picks a browser for you:

1. Your computer's **default browser**, if it's Chrome, Firefox or Edge
   (detected on Windows and Linux; macOS skips this step).
2. Otherwise the first of **Chrome → Firefox → Edge** that starts.
   Firefox is only considered if it's installed on your computer.
3. Otherwise Playwright's bundled **Chromium**.

If Firefox is installed but Playwright's Firefox copy isn't, the script
says so and moves on to the next browser.

To pick one yourself, pass `--browser`:

```
python activity_points_tracker.py --browser firefox
```

Options: `chrome`, `firefox`, `edge`, `chromium`.

## Files

| File                         | Purpose                                   |
| ----------------------------- | ------------------------------------------ |
| `activity_points_tracker.py`  | Main script — login, scrape, format, save |
| `README.md`                   | This file                                 |

## License

For personal / educational use. Not affiliated with or endorsed by
Rajagiri School of Engineering & Technology.