# Ramzineh Ban — Excel Link Checker

Ramzineh Ban (رمزینه‌بان) is a local Python application for checking whether web links in an Excel workbook lead to accessible content. It includes a Persian desktop interface and a command-line utility.

## Workbook format

Use an unencrypted .xlsx workbook. Row 1 is reserved for column headings. On each worksheet, column **G** contains URLs and column **H** is reserved for the result. Plain URLs, Excel hyperlinks and HYPERLINK formulas with literal destinations are supported. Blank link cells are skipped, regardless of website. No specific domain is excluded.

| Column G: URL | Column H: Status |
| --- | --- |
| https://example.com/content.pdf | تایید شده (Confirmed) |
| https://example.com/missing | رد شده (Rejected) |
| https://example.com/restricted | نامشخص (Uncertain) |

The rows above illustrate the format, not actual network test results.

The application creates a separate output workbook, updates column H, and leaves original workbook bytes unchanged. Existing formulas in H are protected against replacement. Its XML writer targets regular Excel/Open XML worksheets; unusual or protected workbook structures may be unsupported. Use a copy and keep a backup.

## Features

- Local desktop GUI, searchable status table, progress and stop/save.
- Bounded content reads, HTTP responses, file-signature detection, HTML inspection and optional browser-assisted checks.
- Sequential requests and deduplication of identical URLs, with up to three additional attempts for temporary failures.
- Periodic checkpoints and manual confirmation or rejection in the GUI.
- Three possible statuses: تایید شده, رد شده and نامشخص.
- Previously confirmed or rejected rows are skipped unless rechecking is enabled.

A successful HTTP response alone is not normally sufficient. File signatures or visible meaningful HTML text can count as evidence; missing resources and clear missing-content messages are rejected. Login walls, blocked requests, temporary errors and inconclusive content remain uncertain. Automated inspection cannot guarantee complete file integrity, playability, safety, accuracy or relevance. Review uncertain items and important decisions manually.

## Installation

Python 3.10+ is recommended. In a terminal inside the extracted folder:

```sh
python -m venv .venv
```

Activate on Windows (PowerShell):

```powershell
.\.venv\Scripts\Activate.ps1
```

On macOS or Linux:

```sh
source .venv/bin/activate
```

Install application dependencies:

```sh
python -m pip install -r requirements.txt
python -m playwright install chromium
```

### Desktop application

```sh
python dashboard.py
```

Select or drop an Excel workbook, choose an output path and start the check. Browser-first mode uses an isolated headless browser, not your personal profile. Fast mode does not require the browser.

### Command line

```sh
python cli.py links.xlsx -o results.xlsx
python cli.py links.xlsx -o results.xlsx --browser --recheck --overwrite
```

The standard-library HTTP transport works without optional dependencies. The CLI can check with Python alone, but browser-assisted checks require Playwright and its browser installation.

### Testing

```sh
python -m pip install openpyxl
python -m unittest discover -s tests -v
```

Tests use synthetic workbook cells and mock HTTP responses rather than real user data or external websites.

## Privacy and security

The workbook stays on the local machine; the requested URL is contacted over the network. Only process link lists you trust: links can contain private tokens or point to services on your network. Browser previews may execute ordinary website JavaScript in an isolated profile. No downloaded executable is run. Read website terms and respect rate limits. Never commit actual workbooks, confidential URLs, credentials or generated reports to a public repository.

## License

MIT for this project source. External dependencies retain their respective licenses.
