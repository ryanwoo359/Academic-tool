# UCSF Tool

Desktop app for macOS and Windows with two tools:

- **Summatives** – color-codes `Q# Pts` scores (2 FP green, 1 BP yellow, 0 NP red),
  adds 2/1/0 counts, their percentages (always adding up to 100%) and a point biserial under
  each score column, and totals each
  student's FPs, BPs and NPs into a final score (FP + 0.5 × BP; passing is 70% of the
  number of questions). In **Bonus / omit** a question can be made a **bonus** (its points count, but
  it isn't counted toward the pass mark) or **omitted** (left out of the final score and the pass mark). An **ID** column numbers the students
  1, 2, 3… just before the first question. The sheet works like a live spreadsheet: click a score or move
  with the arrow keys and type 2, 1 or 0, and every count, total and color updates at
  once. Click an essay answer (or press Enter on it) to open the **essay reader**: the whole
  answer and the grader feedback beside the grid, with 2 / 1 / 0 buttons to score it and
  Previous / Next (↑ / ↓) to go through the students; Esc closes it. The search box finds
  students by name, StudentID, email or ID: a number puts the student with that ID first, and
  "ID 3" or "#3" shows only that student. While student info is hidden it searches IDs only. Questions can be sorted by number or type, students by final score, and
  student-info or essay columns hidden. Every change is logged and can be undone
  (⌘Z / Ctrl+Z).
- **Formatives** – converts CSV to Excel, removes ID / SectionIDs / SectionNames /
  Submitted / ElapsedTime / Attempt / ItemID / ItemType columns, strips HTML tags and
  garbled characters, combines columns that were split in two under the exact same
  header (each row keeps whichever cell is filled in), and wraps / top-aligns / fits
  the text.

## Download

Get the latest version from the **[Releases page](../../releases/latest)**:

| | Download |
|---|---|
| **macOS** 11 or later (Apple Silicon and Intel) | [UCSF-Tool-mac.zip](../../releases/latest/download/UCSF-Tool-mac.zip): unzip it and drag **UCSF Tool** into Applications |
| **Windows** 10 / 11 | [UCSF-Tool-setup.exe](../../releases/latest/download/UCSF-Tool-setup.exe): run it to install |

The first launch shows a security prompt; see [Opening the app the first time](#opening-the-app-the-first-time).

## Using it

Files can be dropped anywhere on the window. **Settings** (gear icon in the sidebar)
switches the appearance between System, Light and Dark, and sets an **export
location**: a folder downloads are saved to without asking. With none set (or if the
folder can't be found) the app shows the Save dialog for each download. A file is never
replaced; a same-named one gets a number, like `quiz_cleaned (2).xlsx`.

## How it's built

| Piece | Used for |
|---|---|
| TypeScript + ExcelJS | All the Excel work: reading, scoring, cleaning, writing (`frontend/src/engine/`) |
| React + Vite | The screens (`frontend/src/`), built into `frontend/dist/` |
| Tauri (Rust) | Native window, Save dialog and export folder: WebKit on macOS, Edge WebView2 on Windows (`src-tauri/`) |

Everything runs inside the app window: files are read, scored, cleaned and written
there, and nothing is sent anywhere. The Rust side only saves the finished file
(`save_file`) and remembers the export folder.

The engine works on the sheet's values, so a score change re-scores the whole sheet
in a few milliseconds and the grid updates straight away. Downloads are made from the
file as uploaded (other sheets, fonts, formats, formulas and notes are kept), with the
scores colored, changed scores noted, totals and count rows added, and the chosen
sorting and hidden columns. ExcelJS is pinned to one exact version (4.4.0) in
`package.json`, and the tests run real files through it on every build.

## Run from source

Needs Node.js and Rust from <https://rustup.rs>.

```bash
npm install
npm run test:ui                 # engine + grid tests
npx tauri dev                   # desktop window (serves the screens with live reload)
npm run dev                     # or: just the screens, in a browser at http://localhost:5173
(cd src-tauri && cargo test)    # Rust tests
```

In a plain browser everything works except the export folder; downloads go wherever
the browser saves files. The grid's tests run against a sample of the engine's real
output; if what it contains changes, refresh it with `UPDATE_FIXTURES=1 npm run test:ui`.

## Build the apps

Tauri builds for the system it runs on, so the Mac app is built on a Mac and the
Windows app on Windows. Each build script installs what it needs, runs the tests,
builds, then launches the built app with `--self-test` to confirm it works.

| | Command | Result |
|---|---|---|
| macOS | `scripts/build_mac.sh` | `dist/UCSF Tool.app` and `dist/UCSF-Tool-mac.zip` |
| Windows | `scripts\build_windows.bat` | `dist\UCSF-Tool-setup.exe` (installer) |

## Publishing a new version on GitHub

GitHub builds both apps (`.github/workflows/build-desktop.yml`); no Mac or Windows PC is needed.
Every push to `main` runs the tests. To publish a version, tag it and push the tag:

```bash
git tag v1.0.1
git push origin v1.0.1
```

GitHub then tests, builds and self-tests the Mac app (one app for Apple Silicon and Intel) and
the Windows installer, and publishes them as a release on the Releases page. The links under
[Download](#download) always point to the newest release. The tag (without the "v") becomes the
app's version number. Follow the build in the repo's **Actions** tab; it takes about 15–20 minutes.

To try a build without publishing it, open **Actions → Build desktop app → Run workflow**:
the two apps are attached to that run instead (downloading them needs a GitHub login).

## Opening the app the first time

The builds aren't code-signed, so the first launch shows a security prompt:

- **macOS:** right-click the app → **Open** → **Open** (only needed once). If macOS
  says the app "is damaged", run `xattr -cr "/Applications/UCSF Tool.app"`.
- **Windows:** on the blue SmartScreen box click **More info** → **Run anyway**.

Windows 10/11 already include the Edge WebView2 runtime the app uses; on older
systems the installer downloads it. Removing these prompts requires an Apple
Developer ID (macOS) and a code-signing certificate (Windows).

## Project layout

```
frontend/index.html          the app's page
frontend/src/engine/         the Excel work: summatives, formatives, history, CSV, text cleaning (+ tests)
frontend/src/summatives/     the Summatives screens: live grid, change-scores bar, history
frontend/src/formatives/     the Formatives screen
frontend/src/settings/       the Settings screen
frontend/src/components/     sidebar, upload area, messages, icons
frontend/src/desktop.ts      talking to the desktop app (saving files, export folder, title bar)
frontend/public/             logos (logo-light-mode.png is navy, for light mode; logo-dark-mode.png is white)
src-tauri/                   Tauri desktop shell: window, saving files, export folder setting
scripts/                     build scripts
assets/icon.png              app icon (src-tauri/icons/ is generated from it: npx tauri icon assets/icon.png -o src-tauri/icons)
assets/icon.svg              the icon's drawing (navy tile, graduation cap, graded sheet); render it to icon.png at 1024px
assets/logo-*.png            logo originals: logo-dark.png (navy) is copied to frontend/public/logo-light-mode.png,
                             logo-light.png (white) to frontend/public/logo-dark-mode.png
```
