# Excel Calendar

A Flask app that reads an Excel-based leave calendar, renders an interactive browser view, exports an ICS feed, and supports writing leave codes back to the workbook.

## Features

- Calendar month view with filters (sheet, person, position, leave type)
- Outlook-friendly ICS endpoint at `/calendar.ics`
- "Schedule time off" form with paint mode and range selection
- Write-back endpoint that updates leave code cells in Excel
- Dockerized runtime with bind-mounted data folder

## Project Layout

- `app.py`: server, Excel parsing, UI HTML/CSS/JS, and write API
- `Dockerfile`: container image
- `docker-compose.yml`: local container orchestration
- `requirements.txt`: Python dependencies
- `data/`: workbook files used at runtime (not committed)

## Data Folder Requirements

The `data/` folder must contain at least one workbook that matches the scheduling layout this app expects:

- Worksheet row 8 headers include:
  - Column C: `Position` or `Function`
  - Column D: `Name`
- Row 7 contains day values for schedule columns
- Month blocks are represented by merged headers above the day row
- Leave codes in day cells use: `P`, `S`, `T`, `E`, `V`

By default, the app uses `data/calendar.xlsx`.
You can override with `EXCEL_PATH`, for example:

- local run: `EXCEL_PATH=./data/test-calendar.xlsx`
- docker run: `EXCEL_PATH=/app/data/test-calendar.xlsx`

## Run Locally

1. Create/activate a virtual environment.
2. Install dependencies:
   - `pip install -r requirements.txt`
3. Start the app:
   - `python app.py`
4. Open:
   - `http://localhost:8765`

## Run With Docker Compose

1. Ensure required workbook files are present under `data/`.
2. Start:
   - `docker compose up -d --build`
3. Open:
   - `http://localhost:8765`

## Notes

- Keep the workbook closed in spreadsheet software while writing updates from the app.
- If writes fail, verify file permissions and container bind mount settings.
