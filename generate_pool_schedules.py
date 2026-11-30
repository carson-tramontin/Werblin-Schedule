
#!/usr/bin/env python3
"""
Rutgers SWRC Pool Schedule Generator

Reads pool-only hours from the official Rutgers Recreation calendar,
updates the supplied PowerPoint templates, and exports separate PDFs.

Calendar safeguards:
- Loads every month touched by the requested Monday-Sunday week.
- Verifies the displayed month after every navigation click.
- Stops if a month cannot be loaded or verified.
- Never assumes a month was checked just because the page opened.

Operating rule:
- Once every required month has been loaded, a day with no matching
  pool entries is displayed as CLOSED.

The PowerPoint templates and their existing layout are preserved.
"""

import argparse
import re
import subprocess
import sys
from datetime import date, datetime, timedelta
from pathlib import Path

from pptx import Presentation
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt
from playwright.sync_api import sync_playwright


CALENDAR_URL = (
    "https://recreation.rutgers.edu/"
    "recreation-list-calendar?calendar_filter=122"
)

ROOT = Path(__file__).resolve().parent
OUTPUT = ROOT / "output"

POOLS = {
    "olympic": {
        "label": "Olympic Pool",
        "template": ROOT / "Olympic Pool Spring 2026 Hours.pptx",
        "match": re.compile(r"SWRC\s+Olympic\s+Pool", re.I),
    },
    "patio": {
        "label": "Patio Pool",
        "template": ROOT / "Patio Pool Spring 2026 Hours.pptx",
        "match": re.compile(
            r"SWRC\s+(?:Fixed\s+Depth\s+)?Patio\s+Pool", re.I
        ),
    },
}

TIME_RANGE_RE = re.compile(
    r"(?P<start>\d{1,2}:\d{2}\s*[ap]\.?m\.?)"
    r"\s*-\s*"
    r"(?P<end>\d{1,2}:\d{2}\s*[ap]\.?m\.?)",
    re.I,
)

WEEKDAYS = [
    "Monday", "Tuesday", "Wednesday", "Thursday",
    "Friday", "Saturday", "Sunday",
]


# ---------------------------------------------------------------------
# Date and time parsing
# ---------------------------------------------------------------------

def normalize_time(value):
    """Normalize calendar time text to a readable format."""
    value = re.sub(r"\s+", " ", value.strip().lower())
    value = value.replace(".", "")
    parsed = datetime.strptime(value, "%I:%M %p")
    return parsed.strftime("%-I:%M %p")


def parse_time_range(line):
    match = TIME_RANGE_RE.search(line)
    if not match:
        return None

    try:
        start = normalize_time(match.group("start"))
        end = normalize_time(match.group("end"))
    except ValueError:
        return None

    return f"{start} - {end}"


def month_distance(first, second):
    """Return the signed number of months from first to second."""
    return (
        (second.year - first.year) * 12
        + second.month - first.month
    )


def next_month(value):
    """Return the first day of the month following value."""
    if value.month == 12:
        return date(value.year + 1, 1, 1)
    return date(value.year, value.month + 1, 1)


def previous_month(value):
    """Return the first day of the month before value."""
    if value.month == 1:
        return date(value.year - 1, 12, 1)
    return date(value.year, value.month - 1, 1)


def month_label(value):
    return value.strftime("%B %Y")


def parse_date_from_line(line, week_start):
    """
    Return a date found in a calendar line.

    Rutgers sometimes displays dates without a year. In that case,
    choose the year that places the date closest to the requested week.
    This handles weeks crossing December and January.
    """
    iso = re.search(r"\b(\d{4})-(\d{2})-(\d{2})\b", line)

    if iso:
        try:
            return date(
                int(iso.group(1)),
                int(iso.group(2)),
                int(iso.group(3)),
            )
        except ValueError:
            return None

    month_match = re.search(
        r"\b(January|February|March|April|May|June|July|August|"
        r"September|October|November|December)\s+"
        r"(\d{1,2})(?:,?\s+(\d{4}))?\b",
        line,
        re.I,
    )

    if not month_match:
        return None

    month = datetime.strptime(
        month_match.group(1), "%B"
    ).month
    day = int(month_match.group(2))

    explicit_year = month_match.group(3)
    if explicit_year:
        try:
            return date(int(explicit_year), month, day)
        except ValueError:
            return None

    week_end = week_start + timedelta(days=6)
    possible_dates = []

    for year in (
        week_start.year - 1,
        week_start.year,
        week_start.year + 1,
    ):
        try:
            candidate = date(year, month, day)
        except ValueError:
            continue

        if candidate < week_start:
            distance = (week_start - candidate).days
        elif candidate > week_end:
            distance = (candidate - week_end).days
        else:
            distance = 0

        possible_dates.append((distance, candidate))

    if not possible_dates:
        return None

    possible_dates.sort(key=lambda item: item[0])
    return possible_dates[0][1]


def parse_calendar(text, week_start):
    """
    Parse dated calendar sections and pool event lines.

    Dates without a year are assigned to the year nearest the
    requested week, including across a December/January boundary.
    """
    events = []
    current_date = None

    lines = [
        re.sub(r"\s+", " ", line).strip()
        for line in text.splitlines()
        if line.strip()
    ]

    for line in lines:
        parsed_date = parse_date_from_line(line, week_start)

        if parsed_date:
            current_date = parsed_date

        if not TIME_RANGE_RE.search(line):
            continue

        event_date = parsed_date or current_date
        if event_date is None:
            continue

        for pool_key, pool_info in POOLS.items():
            if not pool_info["match"].search(line):
                continue

            time_range = parse_time_range(line)
            if not time_range:
                continue

            events.append({
                "date": event_date,
                "pool": pool_key,
                "hours": time_range,
                "source_line": line,
            })

    # Remove duplicate entries.
    unique = {}

    for event in events:
        key = (
            event["date"],
            event["pool"],
            event["hours"],
            event["source_line"],
        )
        unique[key] = event

    return list(unique.values())


# ---------------------------------------------------------------------
# Rutgers calendar navigation and retrieval
# ---------------------------------------------------------------------

def read_displayed_month(page):
    """Read the month and year shown in the FullCalendar heading."""
    heading = page.locator(".fc-center h2")

    if heading.count() == 0:
        raise RuntimeError(
            "Could not find the Rutgers calendar month heading "
            "(.fc-center h2). The calendar layout may have changed."
        )

    label = re.sub(r"\s+", " ", heading.inner_text().strip())

    try:
        return datetime.strptime(label, "%B %Y").date()
    except ValueError as exc:
        raise RuntimeError(
            f"Could not understand the displayed calendar month: "
            f"{label!r}"
        ) from exc


def navigate_to_month(page, target_month):
    """
    Navigate with the confirmed FullCalendar previous/next buttons.

    Every click must result in the exact expected month heading.
    """
    current_month = read_displayed_month(page)
    clicks_needed = abs(month_distance(current_month, target_month))

    if clicks_needed > 120:
        raise RuntimeError(
            "The requested week is more than 120 months away from "
            "the calendar's starting month. Refusing excessive navigation."
        )

    while current_month != target_month:
        if current_month < target_month:
            button = page.locator("button.fc-next-button")
            expected_month = next_month(current_month)
        else:
            button = page.locator("button.fc-prev-button")
            expected_month = previous_month(current_month)

        if button.count() == 0 or not button.is_visible():
            raise RuntimeError(
                "Could not find the calendar month navigation button."
            )

        button.click()

        expected_label = month_label(expected_month)

        try:
            page.wait_for_function(
                """
                (expected) => {
                    const heading =
                        document.querySelector(".fc-center h2");
                    return heading &&
                        heading.textContent.trim() === expected;
                }
                """,
                arg=expected_label,
                timeout=15000,
            )
        except Exception as exc:
            raise RuntimeError(
                f"Clicked the calendar navigation button, but the "
                f"calendar did not change to {expected_label}. "
                "No schedules were generated."
            ) from exc

        # Allow the calendar's event list to finish refreshing.
        page.wait_for_timeout(1500)
        current_month = read_displayed_month(page)

        if current_month != expected_month:
            raise RuntimeError(
                f"Calendar navigation mismatch. Expected "
                f"{expected_label}, but found {month_label(current_month)}."
            )


def get_month_text(page, expected_month):
    """
    Capture the rendered calendar for one month.

    The heading must match the requested month, and the calendar
    view must exist. An empty list is accepted only when the calendar
    explicitly displays its empty-list message.
    """
    expected_label = month_label(expected_month)

    actual_month = read_displayed_month(page)
    if actual_month != expected_month:
        raise RuntimeError(
            f"Calendar month verification failed. Expected "
            f"{expected_label}, found {month_label(actual_month)}."
        )

    view = page.locator(".fc-view-container")

    if view.count() == 0:
        raise RuntimeError(
            f"The calendar view was missing for {expected_label}."
        )

    view_text = view.inner_text(timeout=15000).strip()

    # FullCalendar's list view may legitimately have no events.
    empty_message = page.locator(".fc-list-empty").count() > 0

    if not view_text and not empty_message:
        raise RuntimeError(
            f"The calendar content for {expected_label} was empty "
            "and did not show the calendar's normal empty-list message. "
            "Refusing to assume the pools are closed."
        )

    print(f"Verified calendar month: {expected_label}")

    return view_text


def months_for_week(week_start):
    """Return every first-of-month date touched by the requested week."""
    week_end = week_start + timedelta(days=6)
    months = []

    current = week_start.replace(day=1)
    final_month = week_end.replace(day=1)

    while current <= final_month:
        months.append(current)
        current = next_month(current)

    return months


def fetch_calendar_text(week_start):
    """
    Open the Rutgers calendar and retrieve every month needed
    for the requested Monday-Sunday week.
    """
    required_months = months_for_week(week_start)
    first_month = required_months[0]

    print("Opening the official Rutgers Recreation calendar...")

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch()

        try:
            page = browser.new_page()
            page.goto(
                CALENDAR_URL,
                wait_until="domcontentloaded",
                timeout=60000,
            )

            # These selectors were confirmed from the user's
            # Rutgers calendar screenshot and Chrome Elements panel.
            page.locator(
                "button.fc-next-button"
            ).wait_for(state="visible", timeout=30000)

            page.locator(
                ".fc-center h2"
            ).wait_for(state="visible", timeout=30000)

            page.locator(
                ".fc-view-container"
            ).wait_for(state="attached", timeout=30000)

            page.wait_for_timeout(2000)

            # Start at the first month of the requested week.
            navigate_to_month(page, first_month)

            collected_months = []

            for index, requested_month in enumerate(required_months):
                if index > 0:
                    navigate_to_month(page, requested_month)

                month_text = get_month_text(
                    page, requested_month
                )

                collected_months.append(
                    f"\n{month_label(requested_month)}\n"
                    f"{month_text}"
                )

            if len(collected_months) != len(required_months):
                raise RuntimeError(
                    "Not every required calendar month was retrieved."
                )

            print(
                f"Successfully retrieved {len(collected_months)} "
                "calendar month(s)."
            )

            return "\n".join(collected_months)

        finally:
            browser.close()


# ---------------------------------------------------------------------
# Week and pool event handling
# ---------------------------------------------------------------------

def monday_date(value):
    try:
        result = date.fromisoformat(value)
    except ValueError as exc:
        raise argparse.ArgumentTypeError(
            "Enter the week start as YYYY-MM-DD."
        ) from exc

    if result.weekday() != 0:
        raise argparse.ArgumentTypeError(
            f"{result.isoformat()} is not a Monday. "
            "Choose the Monday of the schedule week."
        )

    return result


def pool_events_for_week(events, pool_key, week_start):
    end_date = week_start + timedelta(days=6)

    return [
        event for event in events
        if event["pool"] == pool_key
        and week_start <= event["date"] <= end_date
    ]


# ---------------------------------------------------------------------
# Time-range merging and display
# ---------------------------------------------------------------------

def time_to_minutes(value):
    """Convert a normalized time to minutes after midnight."""
    parsed = datetime.strptime(value.strip().upper(), "%I:%M %p")
    return parsed.hour * 60 + parsed.minute


def format_display_time(minutes):
    """Format minutes compactly, e.g. 10AM or 4:30PM."""
    minutes = minutes % (24 * 60)
    hour24, minute = divmod(minutes, 60)

    suffix = "AM" if hour24 < 12 else "PM"
    hour12 = hour24 % 12 or 12

    if minute:
        return f"{hour12}:{minute:02d}{suffix}"

    return f"{hour12}{suffix}"


def merge_time_ranges(hours):
    """Merge overlapping or back-to-back ranges; preserve real gaps."""
    ranges = []

    for value in hours:
        match = TIME_RANGE_RE.search(value)
        if not match:
            continue

        try:
            start = time_to_minutes(
                normalize_time(match.group("start"))
            )
            end = time_to_minutes(
                normalize_time(match.group("end"))
            )
        except ValueError:
            continue

        if end < start:
            end += 24 * 60

        ranges.append((start, end))

    if not ranges:
        return []

    ranges.sort()
    merged = [list(ranges[0])]

    for start, end in ranges[1:]:
        if start <= merged[-1][1]:
            merged[-1][1] = max(merged[-1][1], end)
        else:
            merged.append([start, end])

    return [
        f"{format_display_time(start)} - "
        f"{format_display_time(end)}"
        for start, end in merged
    ]


# ---------------------------------------------------------------------
# PowerPoint template editing
# ---------------------------------------------------------------------

def set_centered_text(shape, replacement):
    """Update an existing text box without changing its design."""
    if not shape.has_text_frame:
        return

    text_frame = shape.text_frame
    text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    text_frame.word_wrap = True

    text_frame.margin_top = Inches(0.04)
    text_frame.margin_bottom = Inches(0.04)
    text_frame.margin_left = Inches(0.06)
    text_frame.margin_right = Inches(0.06)

    paragraphs = list(text_frame.paragraphs)
    existing_runs = [
        run
        for paragraph in paragraphs
        for run in paragraph.runs
    ]

    if existing_runs:
        first_run = existing_runs[0]
        first_run.text = replacement

        for run in existing_runs[1:]:
            run.text = ""
    else:
        first_run = paragraphs[0].add_run()
        first_run.text = replacement

    for paragraph in paragraphs:
        paragraph.alignment = PP_ALIGN.CENTER
        paragraph.space_before = Pt(0)
        paragraph.space_after = Pt(0)
        paragraph.line_spacing = 1.0


def update_template(pool_key, week_start, events):
    """Update the seven known hours boxes without changing the design."""

    if pool_key not in POOLS:
        raise RuntimeError(f"Unknown pool key: {pool_key}")

    label = POOLS[pool_key]["label"]
    template = POOLS[pool_key]["template"]

    if not template.is_file():
        raise RuntimeError(
            f"Template not found: {template.name}"
        )

    presentation = Presentation(str(template))

    if len(presentation.slides) != 1:
        raise RuntimeError(
            f"Expected one slide in {template.name}; "
            f"found {len(presentation.slides)}."
        )

    slide = presentation.slides[0]

    expected_names = {
        f"Google Shape;{number};p1"
        for number in range(91, 98)
    }

    hour_boxes = {
        shape.name: shape
        for shape in slide.shapes
        if shape.name in expected_names and shape.has_text_frame
    }

    missing = expected_names - set(hour_boxes)

    if missing:
        raise RuntimeError(
            f"Template {template.name} is missing expected "
            f"hours boxes: {sorted(missing)}"
        )

    ordered_boxes = [
        hour_boxes[f"Google Shape;{number};p1"]
        for number in range(91, 98)
    ]

    days = [
        week_start + timedelta(days=i)
        for i in range(7)
    ]

    events_by_date = {}

    for event in events:
        if event.get("pool") == pool_key:
            events_by_date.setdefault(
                event["date"], []
            ).append(event)

    for day, shape in zip(days, ordered_boxes):
        day_events = events_by_date.get(day, [])

        hours = [
            event["hours"]
            for event in day_events
            if event.get("hours")
        ]

        merged_hours = merge_time_ranges(hours)

        if not merged_hours:
            # All required calendar months have already been verified.
            # The user's rule is that no pool entry means CLOSED.
            display = "CLOSED"
        else:
            # Separate operating sessions remain on separate lines.
            # Adjacent sessions have already been merged.
            display = "\n".join(merged_hours)

        set_centered_text(shape, display)

    OUTPUT.mkdir(parents=True, exist_ok=True)

    safe_pool_name = label.replace(" ", "_")
    pptx_path = (
        OUTPUT
        / f"{safe_pool_name}_{week_start.isoformat()}.pptx"
    )

    presentation.save(str(pptx_path))
    return pptx_path


# ---------------------------------------------------------------------
# PDF export
# ---------------------------------------------------------------------

def export_pdf(pptx_path):
    """Export a PowerPoint file to PDF using LibreOffice."""
    result = subprocess.run(
        [
            "libreoffice",
            "--headless",
            "--convert-to", "pdf",
            "--outdir", str(OUTPUT),
            str(pptx_path),
        ],
        capture_output=True,
        text=True,
        timeout=120,
    )

    pdf_path = OUTPUT / f"{pptx_path.stem}.pdf"

    if result.returncode != 0 or not pdf_path.exists():
        raise RuntimeError(
            "LibreOffice could not export the PDF.\n"
            f"stdout: {result.stdout}\n"
            f"stderr: {result.stderr}"
        )

    return pdf_path


# ---------------------------------------------------------------------
# Main workflow
# ---------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser()

    parser.add_argument("--week-start", required=True)
    parser.add_argument("--olympic", default="true")
    parser.add_argument("--patio", default="true")

    args = parser.parse_args()

    week_start = monday_date(args.week_start)
    week_end = week_start + timedelta(days=6)

    selected = []

    if args.olympic.lower() in ("true", "1", "yes"):
        selected.append("olympic")

    if args.patio.lower() in ("true", "1", "yes"):
        selected.append("patio")

    if not selected:
        raise RuntimeError(
            "No pool was selected for generation."
        )

    print(f"Reading official calendar: {CALENDAR_URL}")
    print(
        f"Requested week: {week_start} through {week_end}"
    )

    # Retrieve and verify all months before parsing or generating.
    text = fetch_calendar_text(week_start)
    events = parse_calendar(text, week_start)

    # Do not generate schedules if the calendar produced no identifiable
    # SWRC pool events anywhere in the retrieved months.
    if not events:
        raise RuntimeError(
            "No dated SWRC pool events were parsed from the "
            "verified calendar months. The calendar layout may "
            "have changed. No schedules were created."
        )

    print(f"Parsed {len(events)} dated SWRC pool event(s).")

    OUTPUT.mkdir(parents=True, exist_ok=True)

    for pool_key in selected:
        week_events = pool_events_for_week(
            events, pool_key, week_start
        )

        print(
            f"{POOLS[pool_key]['label']}: "
            f"{len(week_events)} event(s) in requested week"
        )

        pptx_path = update_template(
            pool_key,
            week_start,
            week_events,
        )

        pdf_path = export_pdf(pptx_path)

        print(f"Created PowerPoint: {pptx_path}")
        print(f"Created PDF: {pdf_path}")

    print("Generation finished.")
    print(
        "Review the PDFs before posting, especially days "
        "marked CLOSED."
    )


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        sys.exit(1)
