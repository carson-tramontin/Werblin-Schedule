#!/usr/bin/env python3
"""Rutgers SWRC Pool Schedule Generator."""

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


# ------------------------------------------------------------
# Date and time parsing
# ------------------------------------------------------------

def normalize_time(value):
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


def parse_date_from_line(line, week_start):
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

    match = re.search(
        r"\b(January|February|March|April|May|June|July|August|"
        r"September|October|November|December)\s+"
        r"(\d{1,2})(?:,?\s+(\d{4}))?\b",
        line,
        re.I,
    )

    if not match:
        return None

    month = datetime.strptime(match.group(1), "%B").month
    day = int(match.group(2))

    if match.group(3):
        try:
            return date(int(match.group(3)), month, day)
        except ValueError:
            return None

    week_end = week_start + timedelta(days=6)
    candidates = []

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

        candidates.append((distance, candidate))

    if not candidates:
        return None

    return min(candidates, key=lambda item: item[0])[1]


# ------------------------------------------------------------
# Calendar month navigation
# ------------------------------------------------------------

def next_month(value):
    if value.month == 12:
        return date(value.year + 1, 1, 1)
    return date(value.year, value.month + 1, 1)


def previous_month(value):
    if value.month == 1:
        return date(value.year - 1, 12, 1)
    return date(value.year, value.month - 1, 1)


def month_distance(first, second):
    return (
        (second.year - first.year) * 12
        + second.month - first.month
    )


def month_label(value):
    return value.strftime("%B %Y")


def read_displayed_month(page):
    heading = page.locator(".fc-center h2")

    if heading.count() == 0:
        raise RuntimeError("Rutgers calendar month heading was not found.")

    label = re.sub(r"\s+", " ", heading.inner_text().strip())

    try:
        return datetime.strptime(label, "%B %Y").date()
    except ValueError as exc:
        raise RuntimeError(
            f"Could not understand calendar month: {label}"
        ) from exc


def navigate_to_month(page, target_month):
    current = read_displayed_month(page)

    if abs(month_distance(current, target_month)) > 120:
        raise RuntimeError("Requested month is too far away to navigate safely.")

    while current != target_month:
        if current < target_month:
            button = page.locator("button.fc-next-button")
            expected = next_month(current)
        else:
            button = page.locator("button.fc-prev-button")
            expected = previous_month(current)

        if button.count() == 0 or not button.is_visible():
            raise RuntimeError("Calendar navigation button was not found.")

        button.click()

        expected_label = month_label(expected)

        try:
            page.wait_for_function(
                """
                (expected) => {
                    const heading = document.querySelector(".fc-center h2");
                    return heading &&
                        heading.textContent.trim() === expected;
                }
                """,
                arg=expected_label,
                timeout=15000,
            )
        except Exception as exc:
            raise RuntimeError(
                f"Calendar did not change to {expected_label}."
            ) from exc

        page.wait_for_timeout(1200)
        current = read_displayed_month(page)

        if current != expected:
            raise RuntimeError(
                f"Expected {expected_label}, found {month_label(current)}."
            )


def get_month_text(page, expected_month):
    actual = read_displayed_month(page)

    if actual != expected_month:
        raise RuntimeError(
            f"Expected {month_label(expected_month)}, "
            f"but calendar shows {month_label(actual)}."
        )

    view = page.locator(".fc-view-container")

    if view.count() == 0:
        raise RuntimeError("Calendar event view was not found.")

    text = view.inner_text(timeout=15000).strip()
    empty_message = page.locator(".fc-list-empty").count() > 0

    if not text and not empty_message:
        raise RuntimeError(
            f"Calendar content for {month_label(expected_month)} "
            "was empty. Refusing to assume the pools are closed."
        )

    print(f"Verified calendar month: {month_label(expected_month)}")
    return text


def fetch_calendar_text(week_start):
    week_end = week_start + timedelta(days=6)

    required_months = []
    current = week_start.replace(day=1)
    last_month = week_end.replace(day=1)

    while current <= last_month:
        required_months.append(current)
        current = next_month(current)

    print("Opening Rutgers Recreation calendar...")

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch()

        try:
            page = browser.new_page()
            page.goto(
                CALENDAR_URL,
                wait_until="domcontentloaded",
                timeout=60000,
            )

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

            navigate_to_month(page, required_months[0])

            collected = []

            for index, month in enumerate(required_months):
                if index:
                    navigate_to_month(page, month)

                month_text = get_month_text(page, month)
                collected.append(
                    f"\n{month_label(month)}\n{month_text}"
                )

            if len(collected) != len(required_months):
                raise RuntimeError("Not all requested months were retrieved.")

            print(f"Retrieved {len(collected)} calendar month(s).")
            return "\n".join(collected)

        finally:
            browser.close()


# ------------------------------------------------------------
# Event parsing
# ------------------------------------------------------------

def parse_calendar(text, week_start):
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

            hours = parse_time_range(line)

            if hours:
                events.append({
                    "date": event_date,
                    "pool": pool_key,
                    "hours": hours,
                    "source_line": line,
                })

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


def monday_date(value):
    try:
        result = date.fromisoformat(value)
    except ValueError as exc:
        raise argparse.ArgumentTypeError(
            "Enter the week start as YYYY-MM-DD."
        ) from exc

    if result.weekday() != 0:
        raise argparse.ArgumentTypeError(
            f"{result} is not a Monday."
        )

    return result


def pool_events_for_week(events, pool_key, week_start):
    week_end = week_start + timedelta(days=6)

    return [
        event for event in events
        if event["pool"] == pool_key
        and week_start <= event["date"] <= week_end
    ]


# ------------------------------------------------------------
# Time merging and single-line formatting
# ------------------------------------------------------------

def time_to_minutes(value):
    parsed = datetime.strptime(value.strip().upper(), "%I:%M %p")
    return parsed.hour * 60 + parsed.minute


def format_display_time(minutes):
    minutes %= 24 * 60
    hour24, minute = divmod(minutes, 60)
    suffix = "AM" if hour24 < 12 else "PM"
    hour12 = hour24 % 12 or 12

    if minute:
        return f"{hour12}:{minute:02d}{suffix}"

    return f"{hour12}{suffix}"


def merge_time_ranges(hours):
    ranges = []

    for value in hours:
        match = TIME_RANGE_RE.search(value)

        if not match:
            continue

        try:
            start = time_to_minutes(normalize_time(match.group("start")))
            end = time_to_minutes(normalize_time(match.group("end")))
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
        f"{format_display_time(start)} - {format_display_time(end)}"
        for start, end in merged
    ]


def display_for_day(day_events):
    hours = [
        event["hours"]
        for event in day_events
        if event.get("hours")
    ]

    merged = merge_time_ranges(hours)

    if not merged:
        return "CLOSED"

    # IMPORTANT: Separate sessions stay on ONE line.
    # Spaces separate sessions; no newline is inserted.
    return "     ".join(merged)


# ------------------------------------------------------------
# Shared font sizing and PowerPoint formatting
# ------------------------------------------------------------

def estimate_text_width_units(text):
    """
    Estimate the relative width of a line in font-size units.
    This allows the longest day to determine one shared font size.
    """
    total = 0.0

    for char in text:
        if char == " ":
            total += 0.28
        elif char in "ilI.,:;!|'":
            total += 0.28
        elif char in "MW@":
            total += 0.85
        elif char in "ABCDEFGHJKLMNOPQRSTUVWXYZ":
            total += 0.65
        elif char.isdigit():
            total += 0.58
        elif char == "-":
            total += 0.38
        else:
            total += 0.55

    return max(total, 1.0)


def calculate_shared_font_size(boxes, displays):
    """
    Calculate one font size that fits every day's line.
    The longest/widest line controls the size for the whole week.
    """
    available_sizes = []

    for shape, text in zip(boxes, displays):
        available_width_points = (
            shape.width / 12700
            - 0.12 * 72
        )

        width_units = estimate_text_width_units(text)

        # A little extra safety margin prevents text touching box edges.
        size = (available_width_points / width_units) * 0.92
        available_sizes.append(size)

    if not available_sizes:
        return 18

    # Keep the entire week consistent, while avoiding excessively
    # small text if a very unusual line appears.
    shared_size = min(available_sizes)
    return max(10, min(30, shared_size))


def set_centered_text(shape, replacement, font_size):
    """Update the existing text box while retaining its template styling."""
    if not shape.has_text_frame:
        return

    text_frame = shape.text_frame
    text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE

    # Critical: do not allow PowerPoint to wrap the second session.
    text_frame.word_wrap = False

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
        # Reuse the original run to retain its font face, color,
        # bolding, and other template styling.
        first_run = existing_runs[0]
        first_run.text = replacement
        first_run.font.size = Pt(font_size)

        for run in existing_runs[1:]:
            run.text = ""
    else:
        first_run = paragraphs[0].add_run()
        first_run.text = replacement
        first_run.font.size = Pt(font_size)

    for paragraph in paragraphs:
        paragraph.alignment = PP_ALIGN.CENTER
        paragraph.space_before = Pt(0)
        paragraph.space_after = Pt(0)
        paragraph.line_spacing = 1.0


# ------------------------------------------------------------
# PowerPoint template editing
# ------------------------------------------------------------

def update_template(pool_key, week_start, events):
    if pool_key not in POOLS:
        raise RuntimeError(f"Unknown pool: {pool_key}")

    pool_info = POOLS[pool_key]
    template = pool_info["template"]

    if not template.is_file():
        raise RuntimeError(f"Template not found: {template.name}")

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
            f"Missing hours boxes in {template.name}: {sorted(missing)}"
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
            events_by_date.setdefault(event["date"], []).append(event)

    # Build all seven lines before setting font sizes.
    displays = [
        display_for_day(events_by_date.get(day, []))
        for day in days
    ]

    # One shared font size across every day of the week.
    shared_font_size = calculate_shared_font_size(
        ordered_boxes,
        displays,
    )

    print(
        f"{pool_info['label']} shared font size: "
        f"{shared_font_size:.1f} pt"
    )

    for shape, display in zip(ordered_boxes, displays):
        set_centered_text(
            shape,
            display,
            shared_font_size,
        )

    OUTPUT.mkdir(parents=True, exist_ok=True)

    safe_name = pool_info["label"].replace(" ", "_")
    pptx_path = (
        OUTPUT / f"{safe_name}_{week_start.isoformat()}.pptx"
    )

    presentation.save(str(pptx_path))
    return pptx_path


# ------------------------------------------------------------
# PDF export
# ------------------------------------------------------------

def export_pdf(pptx_path):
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


# ------------------------------------------------------------
# Main
# ------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser()

    parser.add_argument("--week-start", required=True)
    parser.add_argument("--olympic", default="true")
    parser.add_argument("--patio", default="true")

    args = parser.parse_args()
    week_start = monday_date(args.week_start)

    selected = []

    if args.olympic.lower() in ("true", "1", "yes"):
        selected.append("olympic")

    if args.patio.lower() in ("true", "1", "yes"):
        selected.append("patio")

    if not selected:
        raise RuntimeError("No pool was selected.")

    week_end = week_start + timedelta(days=6)

    print(f"Reading official calendar: {CALENDAR_URL}")
    print(f"Requested week: {week_start} through {week_end}")

    # Fetch every month touched by the requested week.
    text = fetch_calendar_text(week_start)
    events = parse_calendar(text, week_start)

    if not events:
        raise RuntimeError(
            "No dated SWRC pool events were parsed from the "
            "verified calendar months. No schedules were created."
        )

    print(f"Parsed {len(events)} dated SWRC pool event(s).")

    OUTPUT.mkdir(parents=True, exist_ok=True)

    for pool_key in selected:
        week_events = pool_events_for_week(
            events,
            pool_key,
            week_start,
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


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        sys.exit(1)
