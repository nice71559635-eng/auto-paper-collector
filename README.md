# Auto Paper Collector

**English** | [한국어](README.ko.md)

A Windows desktop tool that turns a research topic into an organized literature set.
Enter a topic and a few keywords; the app searches scholarly databases, ranks the
papers, downloads the PDFs that are legally available as **open access**, and produces
a single Excel sheet with summaries and translations — all from a local web dashboard.

> Built for personal research. Only open-access papers are collected; pages that
> require login or payment are skipped, and CAPTCHAs are always solved by a person.

## Screenshots

<p align="center">
  <img src="docs/screenshots/overview-en.png" alt="Dashboard: Claude connection, settings and keyword check" width="760">
</p>
<p align="center">
  <img src="docs/screenshots/pipeline-en.png" alt="Nine-stage pipeline progress list" width="560">
</p>

The UI switches between Korean and English with one click ([Korean screenshots](README.ko.md#화면)).

---

## Features

- **Balanced keyword search** — every keyword contributes the same number of candidates,
  so one popular keyword cannot crowd out the others.
- **Explainable ranking** — each paper gets a relevance score
  (keyword matches, exact-phrase hits, title overlap, citations, recency) stored in the sheet,
  so you can see *why* it was selected. Final order: citations → relevance → first-author h-index → year.
- **Multi-source metadata** — OpenAlex, Crossref, Semantic Scholar and Unpaywall.
- **Layered PDF retrieval** — direct download → headless browser → landing-page parsing →
  real Chrome window with a human in the loop for bot checks.
- **Excel as the single source of truth** — every stage reads and updates the same sheet
  (`PDF 확보 여부` = acquired / missing), and missing rows are highlighted.
- **Automatic summaries + AI translation** — structured summaries from each PDF, translated
  with Claude (optional).
- **Local web dashboard** — live logs, resume from a failed stage, run history,
  Korean / English UI switch.
- **Windows installer** — sets up Python, libraries, Playwright and Chrome automatically.

## Pipeline

| Stage | Script | What it does |
|---|---|---|
| 1 | `collect_papers_generic.py` | Collect and rank metadata → `논문 list/{TOPIC}_논문_list.xlsx` |
| 2 | `collect_pdfs_generic.py` | Download open-access PDFs (Unpaywall / OpenAlex links) |
| 3 | `collect_pdfs_landing_generic.py` | Retry missing ones via landing pages (site APIs, HTML parsing, headless browser) |
| 4 | `merge_and_update_generic.py` | Merge PDF folders, sync the sheet, verify, highlight missing rows |
| 5 | `download_oa_pdf_generic.py` | Open remaining open-access PDFs in a real Chrome window; a person handles CAPTCHAs |
| 6 | `summarize_pdfs_generic.py` | Extract text and write structured summaries; export text for translation |
| 7 | *(Claude CLI)* | Translate the exported text with Claude |
| 8 | `merge_translation_generic.py` | Merge translations back into the sheet |
| 9 | `format_summary_excel.py` | Final Excel formatting + tidy-up (work files go to the Recycle Bin) |

Stages can also be run one by one from PowerShell, or all together with `run_pipeline.py` (stages 1–5).

## Installation

### Option A — Installer (recommended)

1. Download `AutoPaperCollectorSetup.exe` from the [latest release](../../releases/latest).
2. Run it. If Windows shows **"Windows protected your PC"**, click **More info → Run anyway**
   (the installer is not code-signed — see [About the "Windows protected your PC" warning](#about-the-windows-protected-your-pc-warning)).
3. The installer installs Python (via winget) if it is missing, then the required libraries,
   Playwright's Chromium and Google Chrome.
4. Start **Auto Paper Collector** from the desktop or Start menu. The dashboard opens in your browser.

> On older PCs without winget, install Python first (see Option B, step 1).

#### About the "Windows protected your PC" warning

When you run the installer, Microsoft Defender SmartScreen may block it with a blue window
(shown below on Korean Windows). This is expected:

- The installer is **not code-signed**. Code-signing certificates are paid, and this is a
  free personal project. Windows also shows this warning for new files that few people have
  downloaded yet, whatever their content.
- It does **not** mean a virus was found. If antivirus actually detected something, you would
  see a different, red "threat found" message.

| ① Click **More info** | ② Click **Run anyway** |
| :---: | :---: |
| <img src="docs/screenshots/smartscreen-1.png" alt="Windows protected your PC — More info" width="360"> | <img src="docs/screenshots/smartscreen-2.png" alt="Windows protected your PC — Run anyway (Publisher: Unknown publisher)" width="360"> |

"Publisher: Unknown publisher" also appears because the file is not signed.

**To make sure the file is genuine**

1. Download it only from this repository's [Releases](../../releases/latest) page.
2. Optionally compare its SHA-256 hash with the `sha256:` value shown next to the file on the
   release page. In PowerShell:
   ```powershell
   Get-FileHash "$env:USERPROFILE\Downloads\AutoPaperCollectorSetup.exe" -Algorithm SHA256
   ```
3. All source code that goes into the installer is in this repository, and you can build the
   installer yourself (see [Building the installer](#building-the-installer)).

### Option B — From source

1. **Install Python 3.10 or newer** from [python.org](https://www.python.org/downloads/).
   On the first installer screen, **check "Add python.exe to PATH"** — without it, nothing else works.
   Verify in PowerShell:
   ```powershell
   python --version
   ```
2. Get the code:
   ```powershell
   git clone <this repository URL>
   cd auto-paper-collector
   ```
3. Install everything else automatically (libraries, Playwright Chromium, Chrome check):
   ```powershell
   python Download_program_for_thesis.py --yes
   ```
   Or manually:
   ```powershell
   pip install -r requirements.txt
   python -m playwright install chromium
   ```
4. Start the dashboard by double-clicking `실행.bat`, or:
   ```powershell
   python webapp/app.py
   ```
   It opens at `http://127.0.0.1:5175` (local only, not exposed to the network).

### Optional

- **Claude Code** — needed only for Stage 7 (translation). Install the Claude desktop app from
  [claude.ai/download](https://claude.ai/download), then click **Connect Claude** in the dashboard.
- **Poppler** (`pdftotext`) — better PDF text extraction for summaries:
  `winget install oschwartz10612.Poppler`. Without it, `pypdf` is used.
- **Diagnostics** — `진단_실행.bat` checks Python, libraries, Chrome and Playwright.

## Usage

1. Enter a **topic** (short label used in file names) and **keywords** (one per line).
2. Click **Check keyword counts** to see how many papers each keyword really finds,
   and replace keywords with 0 or very few hits.
3. Enter the **target number of papers** and your **email** (sent to the APIs for polite use).
4. Click **Run**. In Stage 5 a Chrome window may ask for a CAPTCHA — solve it, then click
   **Continue (Enter)** in the dashboard (send `s` to skip a paper).

The dashboard also has a built-in tutorial (`/tutorial`).

### Output

| File / folder | Contents |
|---|---|
| `논문 list/{TOPIC}_논문_list.xlsx` | Paper list, search evidence (keywords, relevance score), summaries |
| `{TOPIC}_total_pdf/` | Downloaded PDFs |

When Stage 9 finishes, only these two are left. Work files made along the way (checkpoint and
backup workbooks, translation files, the work log `{TOPIC}_작업이력.md`, temporary folders) are
moved to the **Recycle Bin**, so you can restore them if needed. Other files in the output folder
are never touched.

## Principles

| | |
|---|---|
| **Open access only** | Login walls and paywalls are detected and skipped, never bypassed. |
| **Human verification** | CAPTCHAs are never solved automatically — a person solves them. |
| **Polite traffic** | Requests are spaced out; APIs receive a contact email. |
| **No identity hiding** | No proxies or IP spoofing — only normal page loads in a real browser. |

Respect each publisher's terms and your institution's policies. For personal research use.

## Tech stack

Python · Flask (Server-Sent Events) · pandas / openpyxl · requests · BeautifulSoup ·
Playwright · Selenium / undetected-chromedriver · pypdf · Claude Code CLI · Inno Setup

## Project structure

```
auto-paper-collector/
├─ pipeline_config.py          # topic, keywords, target count, email, output folder
├─ collect_*.py / merge_*.py / download_oa_pdf_generic.py / summarize_*.py / format_*.py
├─ run_pipeline.py             # run stages 1–5 from the console
├─ Download_program_for_thesis.py  # environment setup & check
├─ 진단.py / 진단_실행.bat       # diagnostics
├─ 실행.bat                     # launcher
├─ webapp/                     # Flask dashboard (app.py, pipeline_runner.py, i18n)
├─ build_tools/                # installer build (Inno Setup)
├─ docs/screenshots/           # images used in this README
└─ MD/                         # design notes and run book for Claude Code (Korean)
```

## Building the installer

```powershell
winget install JRSoftware.InnoSetup
powershell -ExecutionPolicy Bypass -File build_tools\build.ps1
```

The installer is written to `webapp\static\downloads\AutoPaperCollectorSetup.exe`.
Attach it to a GitHub release tagged with the version in `webapp/app_version.py`.

## Contact

Questions and feature requests: **2002donghyun@naver.com**
(or use the *Questions · Feature requests* box in the dashboard).

## License

[MIT](LICENSE) © 2026 DONGHYUN HAN
