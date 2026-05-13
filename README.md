# Yallakora Match Scraper

A Python-based football match scraper that extracts match details from Yallakora and generates a professionally formatted Excel report.

## Project Overview

Yallakora Match Scraper collects football fixtures from Yallakora for a user-provided date and saves the first three tournaments into a clean Excel workbook. The script is designed for quick data extraction, formatted reporting, and immediate review.

## Features

- Scrapes the first 3 tournaments from Yallakora
- Prompts the user for a custom match date
- Extracts tournament name, team names, match time, and result
- Generates a formatted Excel report
- Automatically opens the generated report after creation
- Supports Arabic table headers for local presentation

## Technologies Used

- Python
- requests
- BeautifulSoup4
- openpyxl

## Installation

1. Install Python 3.10 or later.
2. Open a terminal in the project folder.
3. Install required dependencies:

```bash
pip install requests beautifulsoup4 openpyxl
```

## Run

Execute the scraper with the following command:

```bash
python yallakora_scraper.py
```

## Example Usage

When you run the scraper, enter a date in the format `YYYY-MM-DD` when prompted. For example:

```text
Enter date (YYYY-MM-DD): 2026-05-13
```

The script will download match data for that date and produce an Excel file named `yallakora_matches.xlsx`.

## Output Description

The generated report includes:

- Tournament name
- Team A name
- Team B name
- Match time
- Match result

The output workbook is formatted with a title row, bold headers, and column width adjustments for readability.

## Screenshot

![Project Screenshot](screenshots/Yallakora-output.png)

## Future Improvements

- Add multi-day scraping support
- Add player statistics extraction
- Add Telegram bot integration for real-time updates
- Export reports as PDF
- Store match history in a database
