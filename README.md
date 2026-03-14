# UNLE Runbook

Automated data collection pipeline for **UN Male Life Expectancy at Exact Age 60** from the [UN World Population Prospects](https://population.un.org/wpp/).

## What It Does

1. **Downloads** the Life Expectancy by Age (Male) Excel file from the UN WPP website using Selenium with stealth
2. **Parses** the large xlsx (~33 MB, 22,000+ rows) dynamically — no hardcoded row/column numbers
3. **Generates** output files (DATA .xls, META .xls, ZIP archive) for 44 countries across 74 years (1950–2023)

## Architecture

```
orchestrator.py    ─── Pipeline controller (download → parse → generate)
├── scraper.py     ─── Selenium stealth web scraper with retry logic
├── parser.py      ─── Dynamic xlsx parser (openpyxl)
├── file_generator.py ─── DATA/META/ZIP file generator (xlwt)
├── config.py      ─── Central configuration
└── logger_setup.py ─── Dual logging (console + timestamped file)
```

## Setup

### Prerequisites

- Python 3.8+
- Google Chrome installed
- ChromeDriver (auto-managed by Selenium 4.6+)

### Install Dependencies

```bash
pip install -r requirements.txt
```

## Usage

### Full Pipeline

```bash
python orchestrator.py
```

### Individual Components

```bash
# Test scraper only
python scraper.py

# Test parser only (requires a downloaded xlsx in downloads/)
python parser.py

# Test file generator only
python file_generator.py
```

## Output

Each run creates timestamped folders:

```
output/
├── 20260314_101651/
│   ├── UNLE_DATA_20260314.xls    ── 44 country columns, 74 year rows
│   ├── UNLE_META_20260314.xls    ── 20 metadata columns per country
│   └── UNLE_20260314.zip         ── Both files archived
└── latest/
    ├── UNLE_DATA_latest.xls
    ├── UNLE_META_latest.xls
    └── UNLE_latest.zip
```

## Configuration

All settings are in `config.py`:

| Setting | Description |
|---|---|
| `HEADLESS_MODE` | Run Chrome without UI (default: `True`) |
| `TARGET_AGE` | Age column to extract (default: `60`) |
| `TARGET_SHEET_KEYWORD` | Sheet name to match (default: `Estimates`) |
| `COUNTRIES` | 44 target countries with ISO3 codes |
| `MAX_DOWNLOAD_RETRIES` | Retry attempts on failure (default: `3`) |

## Countries (44)

ARG, AUS, BEL, BGR, BRA, CAN, CHE, CHL, CHN, COL, CZE, DEU, ECU, ESP, FRA, GBR, GRC, HKG, HUN, IDN, IND, IRL, ITA, JPN, KOR, MEX, MYS, NLD, NOR, NZL, PER, PHL, POL, PRT, RUS, SAU, SGP, SWE, THA, TUR, USA, VEN, ZAF, PRK

## Key Design Principles

- **Dynamic parsing** — header rows, column positions, and sheet names are detected automatically, not hardcoded
- **Version-agnostic** — works across UN WPP data releases (WPP2024, WPP2025, etc.) without URL or format changes
- **Stealth scraping** — selenium-stealth with human-like delays to avoid bot detection
- **Cross-platform** — Chrome detection via Windows registry, Linux/Mac path scanning
- **Production-hardened** — retry logic, partial download cleanup, output verification, validation thresholds
