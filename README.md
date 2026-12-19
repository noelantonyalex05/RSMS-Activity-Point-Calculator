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

1. Opens a browser window (normally the Chrome or Edge already on your
   computer, see [Choosing a browser](#choosing-a-browser)) and takes you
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

New to Python? Follow these steps once. They're written for Windows;
notes for Mac and Linux are at the end.

### 1. Install Python (3.10 or newer)

1. Go to [python.org/downloads](https://www.python.org/downloads/) and
   click the big **Download Python** button.
2. Run the installer. On the first screen, **tick "Add python.exe to
   PATH"** at the bottom — this is easy to miss and is needed for the
   commands below — then click **Install Now**.

### 2. Download this tool

1. At the top of this GitHub page, click the green **Code** button →
   **Download ZIP**.
2. Find the ZIP in your Downloads folder, right-click it → **Extract
   All…** → **Extract**. You get a folder named
   `RSMS-Activity-Point-Calculator-main`. You can move it anywhere, e.g.
   into Documents.

### 3. Open a terminal in that folder

Open the extracted folder in File Explorer (the one that contains
`activity_points_tracker.py`), click the address bar at the top, type
`cmd` and press **Enter**. A black Command Prompt window opens, already
in the right folder.

To check Python is ready, type this and press Enter:

```
python --version
```

It should show `Python 3.10` or higher. If it says *"'python' is not
recognized"* or opens the Microsoft Store, see
[Troubleshooting](#troubleshooting).

### 4. Install what the tool needs (one time)

```
python -m pip install -r requirements.txt
```

This installs Playwright (which controls the browser) and openpyxl
(which writes the Excel file). No separate browser download is needed:
the tool uses the Google Chrome or Microsoft Edge already on your
computer (Edge comes with every Windows PC). If neither works, it
downloads a browser for you automatically the first time.

You're set up. From now on, to use the tool you only need step 3 (open a
terminal in the folder) and the command under [Usage](#usage).

**Mac / Linux:** install Python 3.10+ from python.org or your package
manager, download and unzip the tool the same way, open a Terminal in
the folder, and use `python3` instead of `python` in every command.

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

By default the script picks a browser for you, and the console says
which one it used:

1. Your computer's **default browser**, if it's Chrome, Edge or (see
   below) Firefox. This is detected on Windows and Linux; macOS skips
   this step.
2. Otherwise the first of **Chrome → Firefox → Edge** that starts.
3. If none of those works, Playwright's own **Chromium**, downloaded
   automatically the first time.

To pick one yourself, pass `--browser`:

```
python activity_points_tracker.py --browser firefox
```

Options: `chrome`, `edge`, `firefox`, `chromium`.

**About Firefox:** Playwright can use the Chrome or Edge on your computer,
but not your own Firefox; for Firefox it always runs its own copy (about
100 MB). So Firefox is only picked automatically if you've already
downloaded that copy. Run with `--browser firefox` once and the script
downloads it for you; after that, if Firefox is your default browser,
it's used automatically. Either way your own browser's profile, bookmarks
and saved logins aren't used or changed: every run starts with a fresh,
empty browser profile.

## Troubleshooting

- **"'python' is not recognized…", or typing `python` opens the
  Microsoft Store.** Python isn't installed, or "Add python.exe to PATH"
  wasn't ticked. Run the Python installer again, tick that box (choose
  **Modify** if it offers, or uninstall and reinstall), then open a *new*
  Command Prompt. Meanwhile, `py` usually works in place of `python`
  (e.g. `py activity_points_tracker.py`).
- **"No matching distribution found for playwright".** Your Python is
  older than 3.10. Install the latest Python from python.org and try
  step 4 again.

- **Google says "This browser or app may not be secure".** Google is
  stricter with browsers controlled by automation. This has been seen
  after a mistyped email address; going back and entering the right
  address cleared it. If it keeps appearing, close the window, run the
  script again, and try another browser, e.g. `--browser edge`.
- **"Couldn't start any supported browser".** Install Google Chrome or
  Microsoft Edge, or run with `--browser chromium` to let the script
  download its own browser.
- **The output file has a `_1` at the end.** The usual file was open
  (e.g. in Excel) while the script ran, so it saved alongside it instead.
  Close the old file before running to keep a single file.
- **A combination appears on the Skipped sheet.** It kept failing even
  after logging in again. Run the script again later; if it's always the
  same combination, check it by hand on the portal.
- **Columns or values look wrong / the script can't find things.** RSMS
  may have changed its page layout. The page assumptions are listed at
  the top of `activity_points_tracker.py`; please open an issue.

## Files

| File                         | Purpose                                   |
| ----------------------------- | ------------------------------------------ |
| `activity_points_tracker.py`  | Main script — login, scrape, format, save |
| `requirements.txt`            | Python packages the script needs          |
| `README.md`                   | This file                                 |

## License

For personal / educational use. Not affiliated with or endorsed by
Rajagiri School of Engineering & Technology.