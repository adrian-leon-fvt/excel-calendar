import os
import re
import json
import hashlib
from datetime import timezone
from pathlib import Path

from flask import Flask, Response, request, jsonify
import openpyxl
from datetime import datetime, timedelta
from openpyxl.utils.datetime import from_excel

app = Flask(__name__)

BASE_DIR = Path(__file__).resolve().parent
DEFAULT_EXCEL_PATH = BASE_DIR / "data" / "calendar.xlsx"

DATE_ROW = 7
HEADER_ROW = 8
START_ROW = 9
POSITION_COL = 3
NAME_COL = 4
FIRST_DATE_COL = 8

CODE_MAP = {
    "V": "Vacation",
    "S": "Sick Leave",
    "T": "Travel",
    "E": "Elsewhere",
    "P": "Parental Leave",
}


def normalize_excel_datetime(value):
    if isinstance(value, datetime):
        return value.replace(hour=0, minute=0, second=0, microsecond=0)

    if isinstance(value, (int, float)):
        try:
            converted = from_excel(value)
            return converted.replace(hour=0, minute=0, second=0, microsecond=0)
        except ValueError:
            return None

    return None


def get_excel_path():
    configured_path = os.environ.get("EXCEL_PATH")
    if configured_path:
        return Path(configured_path).expanduser()
    return DEFAULT_EXCEL_PATH


def describe_excel_path(path):
    if path.exists():
        return None

    if path.is_symlink():
        try:
            target = path.readlink()
        except OSError:
            target = "<unreadable>"
        return (
            f"Workbook not available: {path} is a symlink to {target}, "
            "but that target does not exist in this runtime."
        )

    return f"Workbook not found at {path}."


def check_workbook_writable(path):
    error = describe_excel_path(path)
    if error:
        return False, error

    # Best-effort preflight: if this fails with PermissionError on mounted files,
    # the workbook is commonly open/locked by another process on the host.
    try:
        with open(path, "r+b"):
            pass
    except PermissionError:
        return (
            False,
            "Workbook appears locked or read-only. Close it in other applications and try again.",
        )
    except OSError as error:
        return False, f"Workbook is not writable: {error}"

    return True, None


def load_workbook():
    workbook_path = get_excel_path()
    error = describe_excel_path(workbook_path)
    if error:
        raise FileNotFoundError(error)

    wb = openpyxl.load_workbook(workbook_path, data_only=True)
    if not wb.worksheets:
        raise ValueError("Workbook does not contain any worksheets")

    return workbook_path, wb


def load_workbook_sheet():
    workbook_path, wb = load_workbook()
    ws = wb.active
    if ws is None:
        raise ValueError("Workbook does not have an active worksheet")

    return workbook_path, ws


def validate_calendar_layout(ws):
    position_header = (
        str(ws.cell(row=HEADER_ROW, column=POSITION_COL).value or "").strip().lower()
    )
    name_header = (
        str(ws.cell(row=HEADER_ROW, column=NAME_COL).value or "").strip().lower()
    )

    if position_header not in {"position", "function"}:
        raise ValueError(f"Expected 'Position' or 'Function' in C{HEADER_ROW}")

    if name_header != "name":
        raise ValueError(f"Expected 'Name' in D{HEADER_ROW}")

    first_date = normalize_excel_datetime(
        ws.cell(row=DATE_ROW, column=FIRST_DATE_COL).value
    )
    if first_date is None:
        raise ValueError(f"Expected a date value in H{DATE_ROW}")


def parse_month_header(value):
    if not value:
        return None, None

    text = str(value).strip()
    match = re.fullmatch(r"([A-Za-z]+)(?:\s+(\d{4}))?", text)
    if not match:
        return None, None

    month_name, year_text = match.groups()
    month_number = datetime.strptime(month_name, "%B").month
    year = int(year_text) if year_text else None
    return month_number, year


def build_month_lookup(ws):
    month_lookup = {}
    current_year = None

    for merged_range in sorted(ws.merged_cells.ranges, key=lambda item: item.min_col):
        if (
            merged_range.max_row < 2
            or merged_range.min_row > 6
            or merged_range.max_col < FIRST_DATE_COL
        ):
            continue

        value = ws.cell(row=merged_range.min_row, column=merged_range.min_col).value
        month_number, explicit_year = parse_month_header(value)
        if month_number is None:
            continue

        if explicit_year is not None:
            current_year = explicit_year
        elif current_year is None:
            header_date = normalize_excel_datetime(
                ws.cell(row=DATE_ROW, column=merged_range.min_col).value
            )
            current_year = header_date.year if header_date else None

        for col in range(
            max(merged_range.min_col, FIRST_DATE_COL), merged_range.max_col + 1
        ):
            month_lookup[col] = (month_number, current_year)

    return month_lookup


def parse_dates(ws):
    dates = []
    month_lookup = build_month_lookup(ws)

    for col in range(FIRST_DATE_COL, ws.max_column + 1):
        header_value = ws.cell(row=DATE_ROW, column=col).value
        month_number, year = month_lookup.get(col, (None, None))

        if month_number is None or year is None:
            dates.append(None)
            continue

        if isinstance(header_value, datetime):
            day = header_value.day
        elif isinstance(header_value, (int, float)):
            normalized = normalize_excel_datetime(header_value)
            day = normalized.day if normalized else None
        else:
            try:
                day = int(str(header_value).strip())
            except (TypeError, ValueError):
                day = None

        if day is None:
            dates.append(None)
            continue

        try:
            dates.append(datetime(year, month_number, day))
        except ValueError:
            dates.append(None)

    return dates


def extract_events(ws, dates, city):
    events = []

    for row in range(START_ROW, ws.max_row + 1):
        position = ws.cell(row=row, column=POSITION_COL).value
        name = ws.cell(row=row, column=NAME_COL).value
        if not name:
            continue

        position = str(position).strip() if position else ""
        name = str(name).strip()
        if not name:
            continue

        current_type = None
        start_date = None
        current_end_date = None
        previous_header_date = None

        for idx, col in enumerate(range(FIRST_DATE_COL, ws.max_column + 1)):
            cell = ws.cell(row=row, column=col)
            value = str(cell.value).strip() if cell.value else ""
            current_date = dates[idx]

            if current_date is None:
                continue

            if previous_header_date and current_date < previous_header_date:
                if current_type and start_date and current_end_date:
                    events.append(
                        (
                            city,
                            position,
                            name,
                            current_type,
                            start_date,
                            current_end_date + timedelta(days=1),
                        )
                    )
                current_type = None
                start_date = None
                current_end_date = None

            event_code = value if value in CODE_MAP else None

            if event_code == current_type:
                if event_code:
                    current_end_date = current_date
                previous_header_date = current_date
                continue

            if current_type and start_date and current_end_date:
                events.append(
                    (
                        city,
                        position,
                        name,
                        current_type,
                        start_date,
                        current_end_date + timedelta(days=1),
                    )
                )

            if event_code:
                current_type = event_code
                start_date = current_date
                current_end_date = current_date
            else:
                current_type = None
                start_date = None
                current_end_date = None

            previous_header_date = current_date

        if current_type and start_date and current_end_date:
            events.append(
                (
                    city,
                    position,
                    name,
                    current_type,
                    start_date,
                    current_end_date + timedelta(days=1),
                )
            )

    return events


def build_ics(events):
    def escape_ics_text(value):
        text = str(value)
        text = text.replace("\\", "\\\\")
        text = text.replace(";", "\\;")
        text = text.replace(",", "\\,")
        text = text.replace("\r\n", "\\n").replace("\n", "\\n")
        return text

    dtstamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    lines = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "PRODID:-//Excel Calendar//EN",
        "CALSCALE:GREGORIAN",
        "METHOD:PUBLISH",
        "X-WR-CALNAME:Excel Calendar",
    ]

    for city, position, name, code, start, end in events:
        summary = escape_ics_text(f"{CODE_MAP.get(code, code)} - {name}")
        description_parts = [part for part in [city, position] if part]
        description = (
            escape_ics_text(" - ".join(description_parts)) if description_parts else ""
        )
        uid_source = f"{city}|{name}|{position}|{code}|{start:%Y-%m-%d}|{end:%Y-%m-%d}"
        uid_hash = hashlib.sha1(uid_source.encode("utf-8")).hexdigest()[:24]
        uid = f"{uid_hash}@excel-calendar.local"

        lines.extend(
            [
                "BEGIN:VEVENT",
                f"UID:{uid}",
                f"DTSTAMP:{dtstamp}",
                f"SUMMARY:{summary}",
                f"DTSTART;VALUE=DATE:{start:%Y%m%d}",
                f"DTEND;VALUE=DATE:{end:%Y%m%d}",
            ]
        )

        if description:
            lines.append(f"DESCRIPTION:{description}")

        lines.append("END:VEVENT")

    lines.append("END:VCALENDAR")
    return "\r\n".join(lines) + "\r\n"


def filter_events_collection(
    events, sheet=None, person=None, position=None, query=None, types=None
):
    normalized_query = query.strip().lower() if query else ""
    enabled_types = set(types or [])

    filtered = []
    for city, role, name, code, start, end in events:
        if sheet and city != sheet:
            continue
        if person and name != person:
            continue
        if position and role != position:
            continue
        if normalized_query and normalized_query not in name.lower():
            continue
        if enabled_types and code not in enabled_types:
            continue
        filtered.append((city, role, name, code, start, end))

    return filtered


def load_calendar_data():
    workbook_path, wb = load_workbook()
    valid_sheets = []
    all_events = []
    total_date_count = 0
    write_meta = {}
    people_catalog = []

    for ws in wb.worksheets:
        try:
            validate_calendar_layout(ws)
        except ValueError:
            continue

        dates = parse_dates(ws)
        valid_sheets.append(ws.title)
        total_date_count += sum(1 for date in dates if date)
        all_events.extend(extract_events(ws, dates, ws.title))

        role_header_raw = str(
            ws.cell(row=HEADER_ROW, column=POSITION_COL).value or ""
        ).strip()
        role_label = "Function" if role_header_raw.lower() == "function" else "Position"

        date_columns = {}
        for idx, col in enumerate(range(FIRST_DATE_COL, ws.max_column + 1)):
            current_date = dates[idx]
            if current_date:
                date_columns[current_date.strftime("%Y-%m-%d")] = col

        sheet_people = []
        seen_names = set()
        for row in range(START_ROW, ws.max_row + 1):
            name_value = ws.cell(row=row, column=NAME_COL).value
            if not name_value:
                continue

            name = str(name_value).strip()
            if not name or name in seen_names:
                continue

            role_value = ws.cell(row=row, column=POSITION_COL).value
            role = str(role_value).strip() if role_value else ""

            sheet_people.append(
                {
                    "name": name,
                    "role": role,
                }
            )
            people_catalog.append(
                {
                    "sheet": ws.title,
                    "name": name,
                    "role": role,
                    "roleLabel": role_label,
                }
            )
            seen_names.add(name)

        write_meta[ws.title] = {
            "roleLabel": role_label,
            "dateColumns": date_columns,
            "people": sheet_people,
        }

    if not valid_sheets:
        raise ValueError("No worksheets matched the expected calendar layout")

    return {
        "workbook_path": str(workbook_path),
        "sheet_names": valid_sheets,
        "date_count": total_date_count,
        "event_count": len(all_events),
        "events": all_events,
        "write_meta": write_meta,
        "people_catalog": people_catalog,
    }


def write_time_off_entries(sheet, name, code, set_dates, clear_dates=None):
    workbook_path = get_excel_path()
    error = describe_excel_path(workbook_path)
    if error:
        raise FileNotFoundError(error)

    # Keep external links disabled on write to avoid producing broken
    # externalLink cached-value parts that trigger Excel recovery repair logs.
    wb = openpyxl.load_workbook(workbook_path, keep_links=False)
    if sheet not in wb.sheetnames:
        raise ValueError(f"Worksheet '{sheet}' was not found")

    ws = wb[sheet]
    validate_calendar_layout(ws)
    parsed_dates = parse_dates(ws)

    date_to_col = {}
    for idx, col in enumerate(range(FIRST_DATE_COL, ws.max_column + 1)):
        current_date = parsed_dates[idx]
        if current_date:
            date_to_col[current_date.strftime("%Y-%m-%d")] = col

    name_rows = []
    for row in range(START_ROW, ws.max_row + 1):
        name_value = ws.cell(row=row, column=NAME_COL).value
        if not name_value:
            continue
        if str(name_value).strip() == name:
            name_rows.append(row)

    if not name_rows:
        raise ValueError(f"Name '{name}' was not found in sheet '{sheet}'")
    if len(name_rows) > 1:
        raise ValueError(
            f"Name '{name}' appears multiple times in sheet '{sheet}'. Please resolve duplicates first."
        )

    target_row = name_rows[0]
    clear_dates = clear_dates or []
    all_dates = list(set_dates) + list(clear_dates)
    missing_dates = [
        date_text for date_text in all_dates if date_text not in date_to_col
    ]
    if missing_dates:
        missing_preview = ", ".join(missing_dates[:5])
        raise ValueError(
            f"Some selected dates do not exist in the sheet: {missing_preview}"
        )

    for date_text in set_dates:
        target_col = date_to_col[date_text]
        ws.cell(row=target_row, column=target_col).value = code

    for date_text in clear_dates:
        target_col = date_to_col[date_text]
        ws.cell(row=target_row, column=target_col).value = None

    wb.save(workbook_path)
    return len(set_dates) + len(clear_dates)


# ---- ROUTE ----
@app.route("/")
def index():
    try:
        data = load_calendar_data()
    except (FileNotFoundError, ValueError) as error:
        html = f"""
        <!doctype html>
        <html lang="en">
        <head>
            <meta charset="utf-8">
            <meta name="viewport" content="width=device-width, initial-scale=1">
            <title>Excel Calendar</title>
            <link rel="icon" href="/static/favicon.ico" sizes="any">
            <link rel="icon" type="image/svg+xml" href="/static/favicon.svg">
            <style>
                body {{ font-family: sans-serif; margin: 2rem auto; max-width: 52rem; padding: 0 1rem; line-height: 1.5; }}
                code {{ background: #f3f3f3; padding: 0.1rem 0.3rem; border-radius: 0.25rem; }}
            </style>
        </head>
        <body>
            <h1>Excel Calendar Export</h1>
            <p>{error}</p>
            <p>Current path: <code>{get_excel_path()}</code></p>
            <p>For Docker, mount the workbook and set <code>EXCEL_PATH</code> if needed.</p>
            <p>Example: <code>docker run -p 8765:8765 -e EXCEL_PATH=/app/data/calendar.xlsx -v "/mnt/c/path/to/calendar.xlsx:/app/data/calendar.xlsx:ro" excel-calendar</code></p>
        </body>
        </html>
        """
        return Response(html, mimetype="text/html", status=500)

    events_payload = []
    for city, position, name, code, start, end in data["events"]:
        events_payload.append(
            {
                "city": city,
                "position": position,
                "name": name,
                "code": code,
                "type": CODE_MAP.get(code, code),
                "start": start.strftime("%Y-%m-%d"),
                "end": end.strftime("%Y-%m-%d"),
            }
        )

    events_json = json.dumps(events_payload)
    code_map_json = json.dumps(CODE_MAP)
    write_meta_json = json.dumps(data["write_meta"])
    people_catalog_json = json.dumps(data["people_catalog"])

    html = f"""
    <!doctype html>
    <html lang="en">
    <head>
        <meta charset="utf-8">
        <meta name="viewport" content="width=device-width, initial-scale=1">
        <title>Excel Calendar</title>
        <link rel="icon" href="/static/favicon.ico" sizes="any">
        <link rel="icon" type="image/svg+xml" href="/static/favicon.svg">
        <style>
            :root {{
                --bg: #f2f5fb;
                --bg-2: #e9effa;
                --card: #ffffff;
                --text: #17212b;
                --muted: #536273;
                --line: #d6e0ee;
                --accent: #0f67d6;
                --accent-soft: #e6f0ff;
                --shadow: 0 10px 24px rgba(16, 34, 62, 0.08);
                --cell-min-height: 118px;
            }}
            body[data-theme="dark"] {{
                --bg: #0f1724;
                --bg-2: #172134;
                --card: #101a2a;
                --text: #e8eef9;
                --muted: #9eb0c9;
                --line: #24344e;
                --accent: #63a5ff;
                --accent-soft: #1b2e4a;
                --shadow: 0 10px 24px rgba(2, 8, 16, 0.45);
            }}
            body {{
                margin: 0;
                font-family: "Aptos", "Segoe UI", Tahoma, sans-serif;
                color: var(--text);
                background: radial-gradient(circle at 15% 0%, var(--bg-2), var(--bg) 48%, var(--bg) 100%);
            }}
            .wrap {{
                max-width: 1280px;
                margin: 0 auto;
                padding: 1.1rem;
            }}
            .topbar {{
                display: flex;
                justify-content: space-between;
                align-items: center;
                margin-bottom: 0.8rem;
            }}
            .topbar-left {{
                display: flex;
                align-items: center;
                gap: 0.65rem;
            }}
            .topbar h1 {{
                margin: 0;
                font-size: 1.6rem;
                letter-spacing: 0.01em;
            }}
            #themeToggle {{
                border: 1px solid var(--line);
                background: var(--card);
                color: var(--text);
                width: 2.35rem;
                height: 2.2rem;
                padding: 0;
                display: inline-flex;
                align-items: center;
                justify-content: center;
                border-radius: 999px;
                cursor: pointer;
            }}
            #themeToggle .theme-icon {{ font-size: 1rem; line-height: 1; }}
            body[data-theme="light"] #themeToggle .theme-icon-moon {{ display: none; }}
            body[data-theme="dark"] #themeToggle .theme-icon-sun {{ display: none; }}

            .scheduler-panel {{
                margin-bottom: 0.85rem;
                border: 1px solid var(--line);
                border-radius: 12px;
                background: var(--card);
                box-shadow: var(--shadow);
                overflow: hidden;
            }}
            .scheduler-panel > summary {{
                cursor: pointer;
                list-style: none;
                padding: 0.7rem 0.9rem;
                font-weight: 700;
                background: var(--accent-soft);
            }}
            .scheduler-panel > summary::-webkit-details-marker {{ display: none; }}
            .scheduler {{ padding: 0.75rem; }}
            .scheduler-row {{ display: flex; align-items: center; gap: 0.55rem; flex-wrap: wrap; }}
            .scheduler-row label {{ color: var(--muted); font-size: 0.86rem; display: inline-flex; gap: 0.35rem; align-items: center; }}
            .scheduler-row select, .scheduler-row input[list] {{
                border: 1px solid var(--line);
                background: var(--card);
                color: var(--text);
                border-radius: 8px;
                padding: 0.32rem 0.5rem;
                min-width: 170px;
            }}
            .schedule-role {{
                min-width: 220px;
                border: 1px dashed var(--line);
                border-radius: 8px;
                padding: 0.34rem 0.55rem;
                background: var(--card);
                color: var(--text);
                font-size: 0.84rem;
            }}
            .scheduler-toggle {{ color: var(--text); font-weight: 600; gap: 0.38rem; }}
            #writeBtn {{
                border: 1px solid var(--accent);
                background: var(--accent);
                color: #ffffff;
                border-radius: 10px;
                padding: 0.46rem 0.9rem;
                font-weight: 700;
                cursor: pointer;
            }}
            #writeBtn:disabled {{ opacity: 0.55; cursor: not-allowed; }}
            #writeStatus {{ font-size: 0.83rem; color: var(--muted); }}
            #writeStatus.ok {{ color: #137a37; font-weight: 700; }}
            #writeStatus.error {{ color: #b31d2d; font-weight: 700; }}

            .layout {{
                display: block;
            }}
            .sidebar {{
                position: fixed;
                left: 0;
                top: 0;
                bottom: 0;
                width: 300px;
                z-index: 500;
                background: var(--card);
                border-right: 1px solid var(--line);
                border-radius: 0;
                box-shadow: 6px 0 32px rgba(16, 34, 62, 0.18);
                padding: 0.85rem 0.9rem 2rem;
                display: flex;
                flex-direction: column;
                gap: 0.75rem;
                overflow-y: auto;
                transform: translateX(-100%);
                transition: transform 0.22s cubic-bezier(0.4, 0, 0.2, 1);
            }}
            .sidebar.open {{
                transform: translateX(0);
            }}
            .sidebar-backdrop {{
                position: fixed;
                inset: 0;
                background: rgba(14, 24, 38, 0.42);
                z-index: 499;
                display: none;
                cursor: pointer;
            }}
            .sidebar-backdrop.open {{ display: block; }}
            .sidebar-close {{
                align-self: flex-end;
                border: 1px solid var(--line);
                background: transparent;
                color: var(--text);
                border-radius: 8px;
                padding: 0.25rem 0.5rem;
                cursor: pointer;
                font-size: 1rem;
                line-height: 1;
                flex-shrink: 0;
            }}
            .sidebar-close:hover {{ background: var(--accent-soft); }}
            .sidebar-toggle {{
                border: 1px solid var(--line);
                background: var(--card);
                color: var(--text);
                width: 2.35rem;
                height: 2.2rem;
                padding: 0;
                display: inline-flex;
                align-items: center;
                justify-content: center;
                border-radius: 10px;
                cursor: pointer;
                font-size: 1.2rem;
                line-height: 1;
            }}
            .sidebar-toggle:hover {{ background: var(--accent-soft); }}
            .sidebar-block {{
                display: grid;
                gap: 0.55rem;
            }}
            .meta {{ color: var(--muted); margin: 0; font-size: 0.9rem; word-break: break-word; }}
            .month-label {{ font-weight: 700; }}

            .seg-nav {{
                display: inline-flex;
                border: 1px solid var(--line);
                border-radius: 12px;
                overflow: hidden;
                width: fit-content;
            }}
            .seg-nav button {{
                border: 0;
                border-right: 1px solid var(--line);
                background: var(--card);
                color: var(--text);
                padding: 0.45rem 0.75rem;
                cursor: pointer;
                font-weight: 600;
            }}
            .seg-nav button:last-child {{ border-right: 0; }}
            .seg-nav button:hover {{ background: var(--accent-soft); }}

            .filters {{ display: grid; gap: 0.45rem; }}
            .filters label {{ color: var(--muted); font-size: 0.86rem; display: flex; flex-direction: column; gap: 0.2rem; }}
            .filters input[list], .filters input[type="number"] {{
                border: 1px solid var(--line);
                background: var(--card);
                color: var(--text);
                border-radius: 8px;
                padding: 0.35rem 0.5rem;
            }}
            .legend {{ display: flex; gap: 0.35rem; flex-wrap: wrap; }}
            .legend-item {{
                border: 1px solid var(--line);
                border-radius: 999px;
                background: var(--card);
                padding: 0.24rem 0.52rem;
                display: inline-flex;
                gap: 0.28rem;
                align-items: center;
                font-size: 0.76rem;
                color: var(--muted);
            }}
            .legend-item input {{ margin: 0; }}
            .filter-chips {{ display: flex; gap: 0.35rem; flex-wrap: wrap; }}
            .chip {{ background: var(--accent-soft); color: var(--text); border-radius: 999px; font-size: 0.73rem; padding: 0.2rem 0.52rem; }}

            .calendar-area {{
                display: block;
            }}
            .calendar-shell {{
                border: 1px solid var(--line);
                border-radius: 14px;
                background: color-mix(in srgb, var(--card) 88%, var(--bg) 12%);
                box-shadow: var(--shadow);
                padding: 0.45rem;
                overflow: hidden;
            }}
            .grid {{
                display: grid;
                grid-template-columns: repeat(7, minmax(0, 1fr));
                gap: 0.45rem;
            }}
            .dow, .cell {{ background: var(--card); border: 1px solid var(--line); border-radius: 10px; }}
            .dow {{ text-align: center; padding: 0.45rem; font-size: 0.82rem; color: var(--muted); font-weight: 600; }}
            .cell {{
                min-height: var(--cell-min-height);
                padding: 0.45rem;
                display: flex;
                flex-direction: column;
                gap: 0.2rem;
                overflow: hidden;
                cursor: pointer;
            }}
            .cell.out {{ opacity: 0.5; }}
            .cell.today {{ border-color: var(--accent); box-shadow: 0 0 0 2px var(--accent-soft) inset; }}
            .cell.focus-week {{ box-shadow: 0 0 0 2px #c9ddff inset; }}
            .day {{ font-weight: 600; font-size: 0.9rem; }}
            .topline {{ display: flex; justify-content: space-between; align-items: baseline; gap: 0.4rem; }}
            .week {{ font-size: 0.7rem; color: var(--muted); background: #eef3f9; border-radius: 999px; padding: 0.05rem 0.4rem; }}

            .side-week-nav {{
                position: fixed;
                right: 0.75rem;
                top: 50%;
                transform: translateY(-50%);
                z-index: 200;
                display: flex;
                flex-direction: column;
                border: 1px solid var(--line);
                border-radius: 12px;
                overflow: hidden;
                box-shadow: var(--shadow);
                background: var(--card);
            }}
            .side-week-nav button {{
                border: 0;
                border-bottom: 1px solid var(--line);
                background: var(--card);
                color: var(--text);
                padding: 0.55rem 0.6rem;
                min-width: 52px;
                font-weight: 700;
                cursor: pointer;
                font-size: 0.8rem;
            }}
            .side-week-nav button:last-child {{ border-bottom: 0; }}
            .side-week-nav button:hover {{ background: var(--accent-soft); }}

            .badge {{
                display: block;
                border-radius: 999px;
                padding: 0.1rem 0.5rem;
                font-size: 0.72rem;
                width: fit-content;
                max-width: 100%;
                white-space: nowrap;
                overflow: hidden;
                text-overflow: ellipsis;
                background: #eef3f9;
                color: #26405c;
            }}
            .badge.V {{ background: #fff2d6; color: #7a5400; }}
            .badge.S {{ background: #ffe2e0; color: #8d1d1d; }}
            .badge.T {{ background: #dff5ff; color: #0f4d70; }}
            .badge.E {{ background: #ece8ff; color: #4c2b8f; }}
            .badge.P {{ background: #e6f9e8; color: #256734; }}
            body[data-theme="dark"] .badge.V {{ background: #4d3a0c; color: #f9df95; }}
            body[data-theme="dark"] .badge.S {{ background: #562225; color: #ffc0c5; }}
            body[data-theme="dark"] .badge.T {{ background: #1d4457; color: #aee8ff; }}
            body[data-theme="dark"] .badge.E {{ background: #3b3157; color: #d8c9ff; }}
            body[data-theme="dark"] .badge.P {{ background: #1e4a31; color: #bdeecd; }}
            .badge.pending {{ border: 1px dashed rgba(0, 0, 0, 0.24); box-shadow: inset 0 0 0 1px rgba(255, 255, 255, 0.45); }}
            .badge.pending-clear {{ background: #f1f3f6; color: #5e6773; border: 1px dashed #7f8b9a; }}
            body[data-theme="dark"] .badge.pending-clear {{ background: #273240; color: #d0d9e5; border-color: #92a3ba; }}
            .more {{ font-size: 0.72rem; color: var(--muted); margin-top: auto; }}

            .day-modal {{
                position: fixed;
                inset: 0;
                background: rgba(14, 24, 38, 0.55);
                display: none;
                align-items: center;
                justify-content: center;
                padding: 1rem;
                z-index: 1000;
            }}
            .day-modal.open {{ display: flex; }}
            .day-modal-card {{
                background: var(--card);
                border: 1px solid var(--line);
                border-radius: 12px;
                width: min(680px, 96vw);
                max-height: 82vh;
                display: flex;
                flex-direction: column;
                overflow: hidden;
            }}
            .day-modal-head {{ display: flex; align-items: center; justify-content: space-between; gap: 0.6rem; padding: 0.8rem 1rem; border-bottom: 1px solid var(--line); }}
            .day-modal-head h3 {{ margin: 0; font-size: 1rem; }}
            .day-modal-close {{ border: 1px solid var(--line); background: var(--card); color: var(--text); border-radius: 8px; padding: 0.35rem 0.55rem; cursor: pointer; }}
            .day-modal-body {{ padding: 0.8rem 1rem; overflow: auto; }}
            .day-event {{ border: 1px solid var(--line); border-radius: 10px; padding: 0.55rem 0.65rem; margin-bottom: 0.5rem; background: #fafcff; }}
            .day-event:last-child {{ margin-bottom: 0; }}
            .day-event .line1 {{ display: flex; gap: 0.45rem; align-items: center; flex-wrap: wrap; margin-bottom: 0.2rem; }}
            .day-event .line2 {{ font-size: 0.82rem; color: var(--muted); }}

            @media (max-width: 1080px) {{
                .side-week-nav {{
                    position: static;
                    transform: none;
                    flex-direction: row;
                    width: fit-content;
                    margin-top: 0.5rem;
                }}
                .side-week-nav button {{ border-bottom: 0; border-right: 1px solid var(--line); }}
                .side-week-nav button:last-child {{ border-right: 0; }}
            }}
            .refresh-btn {{
                width: 100%;
                border: 1px solid var(--line);
                background: var(--card);
                color: var(--text);
                border-radius: 10px;
                padding: 0.45rem 0.9rem;
                font-weight: 600;
                cursor: pointer;
                text-align: center;
            }}
            .refresh-btn:hover {{ background: var(--accent-soft); }}

            @media (max-width: 760px) {{
                .wrap {{ padding: 0.75rem; }}
                .topbar {{ margin-bottom: 0.55rem; }}
                .topbar h1 {{ font-size: 1.3rem; }}
                .scheduler-panel {{
                    border: 0;
                    box-shadow: none;
                    background: transparent;
                    overflow: visible;
                    margin-bottom: 0.65rem;
                }}
                .scheduler-panel > summary {{
                    border: 1px solid var(--line);
                    border-radius: 12px;
                    background: var(--card);
                    box-shadow: var(--shadow);
                    padding: 0.58rem 0.7rem;
                    margin-bottom: 0.45rem;
                    font-size: 0.94rem;
                }}
                .scheduler {{
                    border: 1px solid var(--line);
                    border-radius: 12px;
                    background: var(--card);
                    box-shadow: var(--shadow);
                    padding: 0.6rem;
                }}
                .scheduler-row {{ gap: 0.4rem; }}
                .scheduler-row label {{
                    font-size: 0.8rem;
                    width: 100%;
                }}
                .scheduler-row select, .scheduler-row input[list], .schedule-role {{
                    width: 100%;
                    min-width: 0;
                }}
                .schedule-role {{
                    font-size: 0.8rem;
                    padding: 0.32rem 0.48rem;
                }}
                .scheduler-toggle {{ width: 100%; }}
                #writeBtn {{
                    width: 100%;
                    padding: 0.5rem 0.75rem;
                }}
                #writeStatus {{
                    display: block;
                    width: 100%;
                    font-size: 0.78rem;
                }}
                .layout {{ padding: 0; }}
                .meta {{ font-size: 0.82rem; }}
                .month-label {{ font-size: 0.92rem; }}
                .filters {{ gap: 0.35rem; }}
                .filters label {{ font-size: 0.8rem; }}
                .filters input[list], .filters input[type="number"] {{ padding: 0.3rem 0.45rem; }}
                .legend {{ gap: 0.28rem; }}
                .legend-item {{ font-size: 0.72rem; padding: 0.2rem 0.45rem; }}
                .chip {{ font-size: 0.7rem; }}
                .cell {{ min-height: 92px; }}
                .badge {{ font-size: 0.68rem; }}
            }}
        </style>
    </head>
    <body>
        <div class="wrap">
            <div id="sidebarBackdrop" class="sidebar-backdrop" aria-hidden="true"></div>

            <header class="topbar">
                <div class="topbar-left">
                    <button id="sidebarToggle" class="sidebar-toggle" type="button" aria-expanded="false" aria-controls="appSidebar" title="Open sidebar">&#9776;</button>
                    <h1>Excel Calendar</h1>
                </div>
                <button id="themeToggle" type="button" aria-label="Switch theme" title="Switch theme">
                    <span class="theme-icon theme-icon-sun" aria-hidden="true">&#9728;</span>
                    <span class="theme-icon theme-icon-moon" aria-hidden="true">&#9790;</span>
                </button>
            </header>

            <details class="scheduler-panel" open>
                <summary>Schedule time off</summary>
                <section class="scheduler">
                    <div class="scheduler-row">
                        <label for="scheduleType">Type
                            <select id="scheduleType"></select>
                        </label>
                        <label for="scheduleName">Name
                            <input id="scheduleName" list="scheduleNameOptions" placeholder="Choose existing name" autocomplete="off">
                        </label>
                        <span class="schedule-role" id="scheduleRole">Position: -</span>
                        <label class="scheduler-toggle" for="paintMode">
                            <input id="paintMode" type="checkbox">
                            Paint mode (shift+click for range)
                        </label>
                        <button id="writeBtn" type="button">Write to file</button>
                        <span id="writeStatus">No pending changes.</span>
                    </div>
                    <datalist id="scheduleNameOptions"></datalist>
                </section>
            </details>

            <div class="layout">
                <aside class="sidebar" id="appSidebar" aria-label="Filters and navigation">
                    <button id="sidebarClose" class="sidebar-close" type="button" aria-label="Close sidebar" title="Close sidebar">&#10005;</button>
                    <div class="sidebar-block sidebar-meta">
                        <p class="meta">Workbook: <strong>{data['workbook_path']}</strong></p>
                        <p class="meta">Sheets loaded: <strong>{', '.join(data['sheet_names'])}</strong></p>
                        <p class="meta">Detected {data['date_count']} dates and {data['event_count']} events. Feed: <a id="feedLink" href="/calendar.ics">/calendar.ics</a></p>
                        <div class="month-label" id="monthLabel"></div>
                    </div>

                    <div class="sidebar-block sidebar-controls">
                        <button id="refreshBtn" type="button" class="refresh-btn">Read file again</button>
                    </div>

                    <datalist id="sheetOptions"></datalist>
                    <datalist id="personOptions"></datalist>
                    <datalist id="positionOptions"></datalist>

                    <div class="sidebar-block sidebar-filters">
                        <div class="filters">
                            <label for="sheetFilter">Sheet
                                <input id="sheetFilter" list="sheetOptions" placeholder="All" autocomplete="off">
                            </label>
                            <label for="personFilter">Person
                                <input id="personFilter" list="personOptions" placeholder="All people" autocomplete="off">
                            </label>
                            <label for="positionFilter">Position
                                <input id="positionFilter" list="positionOptions" placeholder="All positions" autocomplete="off">
                            </label>
                            <label for="personsPerDayInput">Persons per day
                                <input id="personsPerDayInput" type="number" min="1" max="100" step="1" value="3">
                            </label>
                        </div>
                        <div class="legend" id="legend"></div>
                        <div class="filter-chips" id="filterChips"></div>
                    </div>
                </aside>

                <section class="calendar-area">
                    <section class="calendar-shell">
                        <div class="grid" id="dowRow"></div>
                        <div class="grid" id="monthGrid"></div>
                    </section>

                    <div class="side-week-nav" role="group" aria-label="Month and week navigation">
                        <button id="prevMonthBtn" type="button">Prev</button>
                        <button id="upBtn" type="button">Up</button>
                        <button id="todaySideBtn" type="button">Today</button>
                        <button id="downBtn" type="button">Down</button>
                        <button id="nextMonthBtn" type="button">Next</button>
                    </div>
                </section>
            </div>

            <div class="day-modal" id="dayModal" aria-hidden="true">
                <div class="day-modal-card" role="dialog" aria-modal="true" aria-labelledby="dayModalTitle">
                    <div class="day-modal-head">
                        <h3 id="dayModalTitle">Schedule</h3>
                        <button class="day-modal-close" id="dayModalClose" type="button">Close</button>
                    </div>
                    <div class="day-modal-body" id="dayModalBody"></div>
                </div>
            </div>
        </div>

        <script>
            const events = {events_json};
            const codeMap = {code_map_json};
            const dayNames = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'];
            const dowRow = document.getElementById('dowRow');
            const grid = document.getElementById('monthGrid');
            const monthLabel = document.getElementById('monthLabel');
            const prevMonthBtn = document.getElementById('prevMonthBtn');
            const nextMonthBtn = document.getElementById('nextMonthBtn');
            const sheetFilter = document.getElementById('sheetFilter');
            const personFilter = document.getElementById('personFilter');
            const positionFilter = document.getElementById('positionFilter');
            const sheetOptions = document.getElementById('sheetOptions');
            const personOptions = document.getElementById('personOptions');
            const positionOptions = document.getElementById('positionOptions');
            const themeToggle = document.getElementById('themeToggle');
            const legend = document.getElementById('legend');
            const filterChips = document.getElementById('filterChips');
            const feedLink = document.getElementById('feedLink');
            const personsPerDayInput = document.getElementById('personsPerDayInput');
            const dayModal = document.getElementById('dayModal');
            const dayModalTitle = document.getElementById('dayModalTitle');
            const dayModalBody = document.getElementById('dayModalBody');
            const dayModalClose = document.getElementById('dayModalClose');
            const scheduleType = document.getElementById('scheduleType');
            const scheduleName = document.getElementById('scheduleName');
            const scheduleNameOptions = document.getElementById('scheduleNameOptions');
            const scheduleRole = document.getElementById('scheduleRole');
            const paintMode = document.getElementById('paintMode');
            const writeBtn = document.getElementById('writeBtn');
            const writeStatus = document.getElementById('writeStatus');
            const layout = document.querySelector('.layout');
            const sidebar = document.getElementById('appSidebar');
            const sidebarToggle = document.getElementById('sidebarToggle');
            const sidebarClose = document.getElementById('sidebarClose');
            const sidebarBackdrop = document.getElementById('sidebarBackdrop');
            const validSheets = {json.dumps(data['sheet_names'])};
            const writeMeta = {write_meta_json};
            const peopleCatalog = {people_catalog_json};

            const defaultDate = new Date();
            let cursorDate = new Date(defaultDate.getFullYear(), defaultDate.getMonth(), defaultDate.getDate());
            let viewDate = new Date(cursorDate.getFullYear(), cursorDate.getMonth(), 1);
            let personsPerDay = 3;
            let paintAnchorDate = null;
            let pendingEdits = new Map();
            const sidebarStorageKey = 'calendarSidebarCollapsed';

            const sheetSet = new Set(validSheets);
            sheetOptions.innerHTML = validSheets.map((sheet) => `<option value="${{sheet}}"></option>`).join('');

            const uniquePeople = Array.from(new Set(events.map((event) => event.name))).sort((a, b) => a.localeCompare(b));
            const peopleSet = new Set(uniquePeople);
            personOptions.innerHTML = uniquePeople.map((name) => `<option value="${{name}}"></option>`).join('');
            scheduleNameOptions.innerHTML = uniquePeople.map((name) => `<option value="${{name}}"></option>`).join('');

            scheduleType.innerHTML = Object.entries(codeMap).map(([code, label]) => (
                `<option value="${{code}}">${{code}} - ${{label}}</option>`
            )).join('');

            const uniquePositions = Array.from(new Set(events.map((event) => event.position).filter((value) => value))).sort((a, b) => a.localeCompare(b));
            const positionsSet = new Set(uniquePositions);
            positionOptions.innerHTML = uniquePositions.map((position) => `<option value="${{position}}"></option>`).join('');

            const leaveCodes = Object.keys(codeMap);
            legend.innerHTML = leaveCodes.map((code) => (
                `<label class="legend-item"><input class="typeToggle" type="checkbox" value="${{code}}" checked><span class="badge ${{code}}">${{code}}</span><span>${{codeMap[code]}}</span></label>`
            )).join('');

            const params = new URLSearchParams(window.location.search);
            if (params.has('sheet')) {{
                sheetFilter.value = params.get('sheet');
            }}
            if (params.has('person')) {{
                personFilter.value = params.get('person');
            }}
            if (params.has('position')) {{
                positionFilter.value = params.get('position');
            }}
            if (params.has('ym')) {{
                const ym = params.get('ym');
                const m = /^(\\d{{4}})-(\\d{{2}})$/.exec(ym || '');
                if (m) {{
                    cursorDate = new Date(Number(m[1]), Number(m[2]) - 1, 1);
                    viewDate = new Date(cursorDate.getFullYear(), cursorDate.getMonth(), 1);
                }}
            }}
            const urlTheme = params.get('theme');
            const storedTheme = localStorage.getItem('calendarTheme');
            const systemTheme = window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light';

            function setTheme(theme, persist = false) {{
                const safeTheme = theme === 'dark' ? 'dark' : 'light';
                document.body.setAttribute('data-theme', safeTheme);
                themeToggle.title = safeTheme === 'dark' ? 'Switch to light mode' : 'Switch to dark mode';
                themeToggle.setAttribute('aria-label', themeToggle.title);
                if (persist) {{
                    localStorage.setItem('calendarTheme', safeTheme);
                }}
            }}

            function setSidebarCollapsed(collapsed, persist = false) {{
                const isOpen = !Boolean(collapsed);
                sidebar.classList.toggle('open', isOpen);
                sidebarBackdrop.classList.toggle('open', isOpen);
                sidebarBackdrop.setAttribute('aria-hidden', String(!isOpen));
                sidebarToggle.setAttribute('aria-expanded', String(isOpen));
                sidebarToggle.title = isOpen ? 'Close sidebar' : 'Open sidebar';
                if (persist) {{
                    localStorage.setItem(sidebarStorageKey, collapsed ? '1' : '0');
                }}
            }}

            setTheme(urlTheme || storedTheme || systemTheme);

            if (!urlTheme && !storedTheme && window.matchMedia) {{
                const systemThemeQuery = window.matchMedia('(prefers-color-scheme: dark)');
                const onSystemThemeChange = (event) => setTheme(event.matches ? 'dark' : 'light');
                if (typeof systemThemeQuery.addEventListener === 'function') {{
                    systemThemeQuery.addEventListener('change', onSystemThemeChange);
                }} else if (typeof systemThemeQuery.addListener === 'function') {{
                    systemThemeQuery.addListener(onSystemThemeChange);
                }}
            }}
            if (params.has('people')) {{
                const parsedCount = Number(params.get('people'));
                if (!Number.isNaN(parsedCount)) {{
                    personsPerDay = Math.min(100, Math.max(1, Math.trunc(parsedCount)));
                }}
            }}
            if (params.has('types')) {{
                const selected = new Set((params.get('types') || '').split(',').filter(Boolean));
                document.querySelectorAll('.typeToggle').forEach((toggle) => {{
                    toggle.checked = selected.has(toggle.value);
                }});
            }}
            const storedSidebar = localStorage.getItem(sidebarStorageKey) !== '0';
            setSidebarCollapsed(storedSidebar);

            function normalizeComboboxValue(input, allowedValues) {{
                const value = input.value.trim();
                if (!value) {{
                    input.value = '';
                    return;
                }}
                if (!allowedValues.has(value)) {{
                    input.value = '';
                }}
            }}

            normalizeComboboxValue(sheetFilter, sheetSet);
            normalizeComboboxValue(personFilter, peopleSet);
            normalizeComboboxValue(positionFilter, positionsSet);
            normalizeComboboxValue(scheduleName, peopleSet);
            personsPerDayInput.value = String(personsPerDay);

            function setWriteStatus(message, type = '') {{
                writeStatus.textContent = message;
                writeStatus.className = type ? type : '';
            }}

            function selectedScheduleCandidate() {{
                const selectedName = scheduleName.value.trim();
                if (!selectedName || !peopleSet.has(selectedName)) {{
                    return {{ error: 'Choose a valid existing name.' }};
                }}

                const selectedSheet = sheetFilter.value.trim();
                const candidates = peopleCatalog.filter((item) => item.name === selectedName && (!selectedSheet || item.sheet === selectedSheet));

                if (!candidates.length) {{
                    return {{ error: selectedSheet ? 'Selected name is not in the chosen sheet.' : 'No matching person found.' }};
                }}
                if (candidates.length > 1) {{
                    return {{ error: 'Name exists in multiple sheets. Select Sheet first.' }};
                }}
                return {{ candidate: candidates[0] }};
            }}

            function updateScheduleRole() {{
                const result = selectedScheduleCandidate();
                if (result.error) {{
                    scheduleRole.textContent = 'Position: -';
                    return null;
                }}

                const candidate = result.candidate;
                const label = candidate.roleLabel || (candidate.sheet === 'Orebro' ? 'Function' : 'Position');
                scheduleRole.textContent = `${{label}}: ${{candidate.role || '-'}}`;
                return candidate;
            }}

            function hasExistingEntry(candidate, dateKey) {{
                return events.some((event) => {{
                    if (event.city !== candidate.sheet || event.name !== candidate.name) {{
                        return false;
                    }}
                    return event.start <= dateKey && dateKey < event.end;
                }});
            }}

            function applyPaintToggle(candidate, dateKey) {{
                if (pendingEdits.has(dateKey)) {{
                    pendingEdits.delete(dateKey);
                    return;
                }}

                const action = hasExistingEntry(candidate, dateKey) ? 'clear' : 'set';
                pendingEdits.set(dateKey, action);
            }}

            function addPendingDateRange(startDateKey, endDateKey, candidate) {{
                const startDate = new Date(startDateKey + 'T00:00:00');
                const endDate = new Date(endDateKey + 'T00:00:00');
                const minDate = startDate <= endDate ? startDate : endDate;
                const maxDate = startDate <= endDate ? endDate : startDate;
                const cursor = new Date(minDate);

                while (cursor <= maxDate) {{
                    applyPaintToggle(candidate, toDateKey(cursor));
                    cursor.setDate(cursor.getDate() + 1);
                }}
            }}

            for (const dayName of dayNames) {{
                const cell = document.createElement('div');
                cell.className = 'dow';
                cell.textContent = dayName;
                dowRow.appendChild(cell);
            }}

            function isoWeekNumber(date) {{
                const utcDate = new Date(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()));
                const day = utcDate.getUTCDay() || 7;
                utcDate.setUTCDate(utcDate.getUTCDate() + 4 - day);
                const yearStart = new Date(Date.UTC(utcDate.getUTCFullYear(), 0, 1));
                return Math.ceil((((utcDate - yearStart) / 86400000) + 1) / 7);
            }}

            function toDateKey(date) {{
                const year = String(date.getFullYear());
                const month = String(date.getMonth() + 1).padStart(2, '0');
                const day = String(date.getDate()).padStart(2, '0');
                return `${{year}}-${{month}}-${{day}}`;
            }}

            function isoWeekKey(date) {{
                const utcDate = new Date(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()));
                const day = utcDate.getUTCDay() || 7;
                utcDate.setUTCDate(utcDate.getUTCDate() + 4 - day);
                const isoYear = utcDate.getUTCFullYear();
                const week = isoWeekNumber(date);
                return `${{isoYear}}-${{String(week).padStart(2, '0')}}`;
            }}

            function moveByWeeks(weeksDelta) {{
                cursorDate = new Date(cursorDate);
                cursorDate.setDate(cursorDate.getDate() + weeksDelta * 7);
                viewDate = new Date(cursorDate.getFullYear(), cursorDate.getMonth(), 1);
                render();
            }}

            function buildDayEventMap(filteredEvents) {{
                const map = new Map();
                for (const event of filteredEvents) {{
                    let cursor = new Date(event.start + 'T00:00:00');
                    const endExclusive = new Date(event.end + 'T00:00:00');
                    while (cursor < endExclusive) {{
                        const key = toDateKey(cursor);
                        const list = map.get(key) || [];
                        list.push(event);
                        map.set(key, list);
                        cursor.setDate(cursor.getDate() + 1);
                    }}
                }}
                return map;
            }}

            function openDayModal(cellDate, dayEvents) {{
                dayModalTitle.textContent = 'Schedule for ' + cellDate.toLocaleDateString(undefined, {{ weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' }});

                if (!dayEvents.length) {{
                    dayModalBody.innerHTML = '<p class="meta">No one is scheduled for this day with current filters.</p>';
                }} else {{
                    const sorted = [...dayEvents].sort((a, b) => a.name.localeCompare(b.name));
                    dayModalBody.innerHTML = sorted.map((event) => (
                        `<div class="day-event">` +
                        `<div class="line1"><span class="badge ${{event.code}}">${{event.code}} - ${{event.type}}</span><strong>${{event.name}}</strong></div>` +
                        `<div class="line2">${{event.city}}${{event.position ? ' - ' + event.position : ''}}</div>` +
                        `</div>`
                    )).join('');
                }}

                dayModal.classList.add('open');
                dayModal.setAttribute('aria-hidden', 'false');
            }}

            function closeDayModal() {{
                dayModal.classList.remove('open');
                dayModal.setAttribute('aria-hidden', 'true');
            }}

            function updatePersonsPerDayUi() {{
                personsPerDay = Math.min(100, Math.max(1, Math.trunc(Number(personsPerDayInput.value) || 3)));
                personsPerDayInput.value = String(personsPerDay);
                const cellMinHeight = 52 + personsPerDay * 22;
                document.documentElement.style.setProperty('--cell-min-height', `${{cellMinHeight}}px`);
            }}

            function visibleBadgeCount() {{
                return personsPerDay;
            }}

            function updateRowResizeLabel() {{
                const count = visibleBadgeCount();
                personsPerDayInput.title = `Showing ${{count}} person${{count === 1 ? '' : 's'}} per day cell`;
            }}

            function getFilteredEvents() {{
                const selectedSheet = sheetFilter.value.trim();
                const selectedPerson = personFilter.value.trim();
                const selectedPosition = positionFilter.value.trim();
                const enabledCodes = new Set(Array.from(document.querySelectorAll('.typeToggle:checked')).map((toggle) => toggle.value));

                return events.filter((event) => {{
                    const sheetOk = !selectedSheet || event.city === selectedSheet;
                    const personOk = !selectedPerson || event.name === selectedPerson;
                    const positionOk = !selectedPosition || event.position === selectedPosition;
                    const typeOk = enabledCodes.has(event.code);
                    return sheetOk && personOk && positionOk && typeOk;
                }});
            }}

            function syncUrlState() {{
                const qs = new URLSearchParams();
                if (sheetFilter.value.trim()) {{
                    qs.set('sheet', sheetFilter.value.trim());
                }}
                if (personFilter.value.trim()) {{
                    qs.set('person', personFilter.value.trim());
                }}
                if (positionFilter.value.trim()) {{
                    qs.set('position', positionFilter.value.trim());
                }}
                const enabled = Array.from(document.querySelectorAll('.typeToggle:checked')).map((toggle) => toggle.value);
                if (enabled.length !== leaveCodes.length) {{
                    qs.set('types', enabled.join(','));
                }}
                if (personsPerDay !== 3) {{
                    qs.set('people', String(personsPerDay));
                }}
                const theme = document.body.getAttribute('data-theme') || 'light';
                if (theme === 'dark') {{
                    qs.set('theme', 'dark');
                }}
                qs.set('ym', `${{viewDate.getFullYear()}}-${{String(viewDate.getMonth() + 1).padStart(2, '0')}}`);
                const query = qs.toString();
                const url = query ? `${{window.location.pathname}}?${{query}}` : window.location.pathname;
                history.replaceState(null, '', url);

                const feedQs = new URLSearchParams();
                if (sheetFilter.value.trim()) {{
                    feedQs.set('sheet', sheetFilter.value.trim());
                }}
                if (personFilter.value.trim()) {{
                    feedQs.set('person', personFilter.value.trim());
                }}
                if (positionFilter.value.trim()) {{
                    feedQs.set('position', positionFilter.value.trim());
                }}
                if (enabled.length !== leaveCodes.length) {{
                    feedQs.set('types', enabled.join(','));
                }}
                const feedQuery = feedQs.toString();
                feedLink.href = feedQuery ? `/calendar.ics?${{feedQuery}}` : '/calendar.ics';
            }}

            function renderFilterChips() {{
                const chips = [];
                if (sheetFilter.value.trim()) {{
                    chips.push(`Sheet: ${{sheetFilter.value.trim()}}`);
                }}
                if (personFilter.value.trim()) {{
                    chips.push(`Person: ${{personFilter.value.trim()}}`);
                }}
                if (positionFilter.value.trim()) {{
                    chips.push(`Position: ${{positionFilter.value.trim()}}`);
                }}
                const enabled = Array.from(document.querySelectorAll('.typeToggle:checked')).map((toggle) => toggle.value);
                if (enabled.length !== leaveCodes.length) {{
                    chips.push(`Types: ${{enabled.join(', ') || 'none'}}`);
                }}
                chips.push(`People/day: ${{personsPerDay}}`);
                chips.push(`Month: ${{viewDate.toLocaleString(undefined, {{ month: 'long', year: 'numeric' }})}}`);

                filterChips.innerHTML = chips.map((chip) => `<span class="chip">${{chip}}</span>`).join('');
            }}

            function render() {{
                updatePersonsPerDayUi();
                grid.innerHTML = '';
                const year = viewDate.getFullYear();
                const month = viewDate.getMonth();
                monthLabel.textContent = viewDate.toLocaleString(undefined, {{ month: 'long', year: 'numeric' }});
                prevMonthBtn.textContent = new Date(year, month - 1, 1).toLocaleString(undefined, {{ month: 'long' }});
                nextMonthBtn.textContent = new Date(year, month + 1, 1).toLocaleString(undefined, {{ month: 'long' }});
                const dayEventMap = buildDayEventMap(getFilteredEvents());
                const maxVisibleBadges = visibleBadgeCount();
                renderFilterChips();
                updateRowResizeLabel();
                syncUrlState();

                const firstDay = new Date(year, month, 1);
                const firstWeekday = (firstDay.getDay() + 6) % 7;
                const start = new Date(year, month, 1 - firstWeekday);
                const focusedWeek = isoWeekKey(cursorDate);

                for (let i = 0; i < 42; i += 1) {{
                    const cellDate = new Date(start);
                    cellDate.setDate(start.getDate() + i);
                    const key = toDateKey(cellDate);
                    const dayEvents = dayEventMap.get(key) || [];

                    const cell = document.createElement('div');
                    cell.className = 'cell';
                    if (cellDate.getMonth() !== month) cell.classList.add('out');
                    if (isoWeekKey(cellDate) === focusedWeek) cell.classList.add('focus-week');

                    const today = new Date();
                    if (
                        cellDate.getFullYear() === today.getFullYear() &&
                        cellDate.getMonth() === today.getMonth() &&
                        cellDate.getDate() === today.getDate()
                    ) {{
                        cell.classList.add('today');
                    }}

                    const topline = document.createElement('div');
                    topline.className = 'topline';

                    const day = document.createElement('div');
                    day.className = 'day';
                    day.textContent = String(cellDate.getDate());
                    topline.appendChild(day);

                    if (cellDate.getDay() === 1) {{
                        const week = document.createElement('div');
                        week.className = 'week';
                        week.textContent = 'W' + String(isoWeekNumber(cellDate));
                        topline.appendChild(week);
                    }}

                    cell.appendChild(topline);

                    dayEvents.slice(0, maxVisibleBadges).forEach((event) => {{
                        const badge = document.createElement('span');
                        badge.className = 'badge ' + event.code;
                        badge.title = event.type + ' - ' + event.name + (event.position ? (' (' + event.position + ')') : '');
                        badge.textContent = event.code + ' - ' + event.name;
                        cell.appendChild(badge);
                    }});

                    if (pendingEdits.has(key)) {{
                        const pending = document.createElement('span');
                        const action = pendingEdits.get(key);
                        const selectedCode = scheduleType.value;
                        const selectedName = scheduleName.value.trim() || 'selected name';
                        if (action === 'clear') {{
                            pending.className = 'badge pending pending-clear';
                            pending.title = 'Pending clear';
                            pending.textContent = 'Clear - ' + selectedName;
                        }} else {{
                            pending.className = 'badge ' + selectedCode + ' pending';
                            pending.title = 'Pending write';
                            pending.textContent = selectedCode + ' - ' + selectedName;
                        }}
                        cell.appendChild(pending);
                    }}

                    if (dayEvents.length > maxVisibleBadges) {{
                        const more = document.createElement('div');
                        more.className = 'more';
                        more.textContent = '+' + String(dayEvents.length - maxVisibleBadges) + ' more';
                        cell.appendChild(more);
                    }}

                    cell.addEventListener('click', (event) => {{
                        if (paintMode.checked) {{
                            const result = selectedScheduleCandidate();
                            if (result.error) {{
                                setWriteStatus(result.error, 'error');
                                return;
                            }}
                            const candidate = result.candidate;

                            if (event.shiftKey && paintAnchorDate) {{
                                addPendingDateRange(paintAnchorDate, key, candidate);
                            }} else {{
                                applyPaintToggle(candidate, key);
                            }}
                            paintAnchorDate = key;
                            setWriteStatus(`Pending changes: ${{pendingEdits.size}}`, '');
                            render();
                            return;
                        }}

                        openDayModal(cellDate, dayEvents);
                    }});

                    grid.appendChild(cell);
                }}
            }}

            document.getElementById('prevMonthBtn').addEventListener('click', () => {{
                cursorDate = new Date(cursorDate.getFullYear(), cursorDate.getMonth() - 1, cursorDate.getDate());
                viewDate = new Date(cursorDate.getFullYear(), cursorDate.getMonth(), 1);
                render();
            }});

            document.getElementById('nextMonthBtn').addEventListener('click', () => {{
                cursorDate = new Date(cursorDate.getFullYear(), cursorDate.getMonth() + 1, cursorDate.getDate());
                viewDate = new Date(cursorDate.getFullYear(), cursorDate.getMonth(), 1);
                render();
            }});

            document.getElementById('refreshBtn').addEventListener('click', () => {{
                window.location.reload();
            }});
            themeToggle.addEventListener('click', () => {{
                const nextTheme = document.body.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
                setTheme(nextTheme, true);
                render();
            }});
            sidebarToggle.addEventListener('click', () => {{
                const collapsed = sidebar.classList.contains('open');
                setSidebarCollapsed(collapsed, true);
            }});
            sidebarClose.addEventListener('click', () => {{
                setSidebarCollapsed(true, true);
            }});
            sidebarBackdrop.addEventListener('click', () => {{
                setSidebarCollapsed(true, true);
            }});

            window.addEventListener('wheel', (event) => {{
                const insideCalendar = event.target && event.target.closest('.calendar-shell');
                if (!insideCalendar || event.ctrlKey) {{
                    return;
                }}

                if (Math.abs(event.deltaY) < 2) {{
                    return;
                }}

                event.preventDefault();
                moveByWeeks(event.deltaY > 0 ? 1 : -1);
            }}, {{ passive: false }});

            document.getElementById('upBtn').addEventListener('click', () => {{
                moveByWeeks(-1);
            }});

            document.getElementById('downBtn').addEventListener('click', () => {{
                moveByWeeks(1);
            }});

            document.getElementById('todaySideBtn').addEventListener('click', () => {{
                const today = new Date();
                cursorDate = new Date(today.getFullYear(), today.getMonth(), today.getDate());
                viewDate = new Date(cursorDate.getFullYear(), cursorDate.getMonth(), 1);
                render();
            }});

            sheetFilter.addEventListener('change', () => {{
                updateScheduleRole();
                render();
            }});
            personFilter.addEventListener('change', render);
            positionFilter.addEventListener('change', render);
            sheetFilter.addEventListener('blur', () => {{ normalizeComboboxValue(sheetFilter, sheetSet); render(); }});
            personFilter.addEventListener('blur', () => {{ normalizeComboboxValue(personFilter, peopleSet); render(); }});
            positionFilter.addEventListener('blur', () => {{ normalizeComboboxValue(positionFilter, positionsSet); render(); }});
            scheduleName.addEventListener('change', () => {{
                normalizeComboboxValue(scheduleName, peopleSet);
                updateScheduleRole();
                render();
            }});
            scheduleName.addEventListener('blur', () => {{
                normalizeComboboxValue(scheduleName, peopleSet);
                updateScheduleRole();
                render();
            }});
            paintMode.addEventListener('change', () => {{
                paintAnchorDate = null;
                if (paintMode.checked) {{
                    const result = selectedScheduleCandidate();
                    if (result.error) {{
                        setWriteStatus(result.error, 'error');
                    }} else {{
                        setWriteStatus('Paint mode enabled. Click toggles set/clear. Shift+click toggles a range.', '');
                    }}
                }} else {{
                    setWriteStatus(pendingEdits.size ? `Pending changes: ${{pendingEdits.size}}` : 'No pending changes.', '');
                }}
            }});

            writeBtn.addEventListener('click', async () => {{
                const result = selectedScheduleCandidate();
                if (result.error) {{
                    setWriteStatus(result.error, 'error');
                    return;
                }}
                if (!pendingEdits.size) {{
                    setWriteStatus('Select at least one date in paint mode.', 'error');
                    return;
                }}

                const candidate = result.candidate;
                const setDates = [];
                const clearDates = [];
                pendingEdits.forEach((action, dateText) => {{
                    if (action === 'clear') {{
                        clearDates.push(dateText);
                    }} else {{
                        setDates.push(dateText);
                    }}
                }});

                const payload = {{
                    sheet: candidate.sheet,
                    name: candidate.name,
                    code: scheduleType.value,
                    dates: setDates.sort(),
                    clearDates: clearDates.sort(),
                }};

                if (!payload.dates.length && !payload.clearDates.length) {{
                    setWriteStatus('No pending edits to write.', 'error');
                    return;
                }}

                const sheetMeta = writeMeta[candidate.sheet];
                if (!sheetMeta) {{
                    setWriteStatus('Selected sheet is not writable.', 'error');
                    return;
                }}

                const allDates = [...payload.dates, ...payload.clearDates];
                const missing = allDates.filter((dateText) => !sheetMeta.dateColumns || !sheetMeta.dateColumns[dateText]);
                if (missing.length) {{
                    setWriteStatus('Some selected dates are not valid columns in this sheet.', 'error');
                    return;
                }}

                writeBtn.disabled = true;
                setWriteStatus('Writing changes to file...', '');

                try {{
                    const response = await fetch('/write-time-off', {{
                        method: 'POST',
                        headers: {{ 'Content-Type': 'application/json' }},
                        body: JSON.stringify(payload),
                    }});
                    const resultJson = await response.json();

                    if (!response.ok || !resultJson.ok) {{
                        setWriteStatus(resultJson.error || 'Write failed.', 'error');
                        return;
                    }}

                    pendingEdits = new Map();
                    paintAnchorDate = null;
                    setWriteStatus(resultJson.message || 'Write succeeded.', 'ok');
                    setTimeout(() => window.location.reload(), 700);
                }} catch (error) {{
                    setWriteStatus('Write failed: ' + (error.message || 'network error'), 'error');
                }} finally {{
                    writeBtn.disabled = false;
                }}
            }});
            legend.addEventListener('change', (event) => {{
                if (event.target && event.target.classList.contains('typeToggle')) {{
                    render();
                }}
            }});

            dayModalClose.addEventListener('click', closeDayModal);
            dayModal.addEventListener('click', (event) => {{
                if (event.target === dayModal) {{
                    closeDayModal();
                }}
            }});
            personsPerDayInput.addEventListener('change', render);
            personsPerDayInput.addEventListener('blur', render);
            window.addEventListener('keydown', (event) => {{
                if (event.key === 'Escape') {{
                    if (dayModal.classList.contains('open')) {{
                        closeDayModal();
                    }} else if (sidebar.classList.contains('open')) {{
                        setSidebarCollapsed(true, true);
                    }}
                }}
            }});

            updateScheduleRole();
            render();
        </script>
    </body>
    </html>
    """
    return Response(html, mimetype="text/html")


@app.route("/calendar.ics")
def calendar():
    try:
        data = load_calendar_data()
        enabled_types = [
            item.strip()
            for item in request.args.get("types", "").split(",")
            if item.strip()
        ]
        filtered_events = filter_events_collection(
            data["events"],
            sheet=request.args.get("sheet", "").strip() or None,
            person=request.args.get("person", "").strip() or None,
            position=request.args.get("position", "").strip() or None,
            query=request.args.get("q", "").strip() or None,
            types=enabled_types,
        )
        ics = build_ics(filtered_events)
    except (FileNotFoundError, ValueError) as error:
        return Response(str(error), mimetype="text/plain", status=500)

    return Response(ics, mimetype="text/calendar")


@app.route("/write-time-off", methods=["POST"])
def write_time_off():
    payload = request.get_json(silent=True) or {}
    sheet = str(payload.get("sheet", "")).strip()
    name = str(payload.get("name", "")).strip()
    code = str(payload.get("code", "")).strip().upper()
    dates = payload.get("dates")
    clear_dates = payload.get("clearDates")

    if not sheet:
        return jsonify({"ok": False, "error": "Sheet is required."}), 400
    if not name:
        return jsonify({"ok": False, "error": "Name is required."}), 400
    if code not in CODE_MAP:
        return jsonify({"ok": False, "error": "Invalid time-off type."}), 400
    if not isinstance(dates, list):
        return jsonify({"ok": False, "error": "dates must be a list."}), 400
    if clear_dates is None:
        clear_dates = []
    if not isinstance(clear_dates, list):
        return jsonify({"ok": False, "error": "clearDates must be a list."}), 400
    if not dates and not clear_dates:
        return jsonify({"ok": False, "error": "Select at least one date."}), 400

    cleaned_dates = []
    for value in dates:
        date_text = str(value).strip()
        if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", date_text):
            return (
                jsonify({"ok": False, "error": f"Invalid date format: {date_text}"}),
                400,
            )
        cleaned_dates.append(date_text)

    cleaned_clear_dates = []
    for value in clear_dates:
        date_text = str(value).strip()
        if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", date_text):
            return (
                jsonify(
                    {"ok": False, "error": f"Invalid clear date format: {date_text}"}
                ),
                400,
            )
        cleaned_clear_dates.append(date_text)

    cleaned_dates = sorted(set(cleaned_dates))
    cleaned_clear_dates = sorted(set(cleaned_clear_dates))

    overlap = set(cleaned_dates) & set(cleaned_clear_dates)
    if overlap:
        return (
            jsonify(
                {"ok": False, "error": "The same date cannot be both set and cleared."}
            ),
            400,
        )

    workbook_path = get_excel_path()
    writable, writable_error = check_workbook_writable(workbook_path)
    if not writable:
        return jsonify({"ok": False, "error": writable_error}), 409

    try:
        updated_count = write_time_off_entries(
            sheet, name, code, cleaned_dates, cleaned_clear_dates
        )
    except (FileNotFoundError, ValueError) as error:
        return jsonify({"ok": False, "error": str(error)}), 400
    except PermissionError:
        return (
            jsonify(
                {
                    "ok": False,
                    "error": (
                        "Workbook is not writable in this runtime. "
                        "The mounted file may be read-only or locked by another application (for example Excel). "
                        "Close the workbook on the host and confirm the file has write permission."
                    ),
                }
            ),
            500,
        )

    return jsonify(
        {
            "ok": True,
            "updated": updated_count,
            "message": f"Write succeeded: updated {updated_count} cell(s).",
        }
    )


# ---- MAIN ----
if __name__ == "__main__":
    app.run(host="0.0.0.0", port=8765)
