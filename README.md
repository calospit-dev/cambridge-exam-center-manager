[Leggi in Italiano](README.it.md)

# Cambridge Exam Center Manager

![Preview](docs/images/preview.jpg)

An open-source Python desktop application for exam centers to automate portal data synchronization, fee calculation, business planning, and Excel reporting.

> **Disclaimer:** This is an independent, community open-source tool and is **not** affiliated with, endorsed by, or officially connected to Cambridge University Press & Assessment.

## Features

- **Read-Only Portal Sync (`cecp_sync.py`):** Safely extracts session and candidate data using Playwright in strict read-only mode.
- **Business & Fee Engine (`business_engine.py`):** Calculates standard and ISP campaign fees, margins, and internal vs. external candidate segmentation.
- **Excel Reporter (`excel_reporter.py`):** Generates multi-sheet executive Excel reports.
- **Desktop GUI (`gui_cecp_app.py`):** Tkinter-based interface for managing credentials, running syncs, and editing fee tables.

## Requirements

- Python 3.10+
- `playwright`, `openpyxl`

## Setup

1. Copy `config_tariffe.example.json` to `config_tariffe.json` and customize your fee structure.
2. Copy `.env.example` to `.env` (or set `CECP_USER` and `CECP_PASSWORD` environment variables).
3. Run the application:
   ```bash
   python gui_cecp_app.py
   ```
   On Windows, you can also run `Avvia_Report_CECP.bat`.

## License

MIT

## Evolution & Changelog

- **Phase 1 — Portal Sync & Fee Engine:** Read-only Playwright synchronization and standard/ISP fee calculation logic.
- **Phase 2 — Excel Reporter & Desktop GUI (`v1.0.0`):** Added multi-sheet `.xlsx` executive reporting and Tkinter desktop interface.
