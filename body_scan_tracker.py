#!/usr/bin/env python3
"""Build an Excel progress workbook from Styku body-scan PDF reports.

Usage: python body_scan_tracker.py "/path/to/RLT Body Scans" [--workbook PATH]

Every run rebuilds the workbook from all PDFs in the folder, so re-running is
always safe and a scan can never be imported twice.

Exit codes: 0 = success, 1 = workbook updated but some PDFs were skipped,
2 = workbook not updated.
"""
from __future__ import annotations

import argparse
import math
import os
import re
import sys
import tempfile
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import pymupdf
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.axis import DateAxis
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

WORKBOOK_NAME = "Body Scan Tracker.xlsx"
MEASUREMENTS_HEADER = "Body Measurements (lbs, in)"
NUMBER = re.compile(r"^-?\d+(?:\.\d+)?$")

# Known report labels in display order. The report states its measurement table
# is in lbs and inches; "Region" values have no stated unit, so none is shown.
KNOWN_METRICS: list[tuple[str, str]] = [
    ("Body Fat %", "%"),
    ("Lean Mass %", "%"),
    ("Bone Mass %", "%"),
    ("Fat Mass", "lb"),
    ("Lean Mass", "lb"),
    ("Bone Mass", "lb"),
    ("Visceral Fat", "lb"),
    ("Subcutaneous Fat", "lb"),
    ("Android Mass", "lb"),
    ("Android Fat Mass", "lb"),
    ("Gynoid Mass", "lb"),
    ("Gynoid Fat Mass", "lb"),
    ("Appendicular Lean Soft Tissue", "lb"),
    ("Left Arm Lean Soft Tissue", "lb"),
    ("Right Arm Lean Soft Tissue", "lb"),
    ("Left Leg Lean Soft Tissue", "lb"),
    ("Right Leg Lean Soft Tissue", "lb"),
    ("Neck", "in"),
    ("Chest", "in"),
    ("Waist (Narrowest)", "in"),
    ("Waist (Abdominal)", "in"),
    ("Waist (Lower)", "in"),
    ("High Hip", "in"),
    ("Hip", "in"),
    ("Bicep Left", "in"),
    ("Bicep Left Lower", "in"),
    ("Bicep Right", "in"),
    ("Bicep Right Lower", "in"),
    ("Forearm Left", "in"),
    ("Forearm Right", "in"),
    ("Thigh Left Upper", "in"),
    ("Mid-Thigh Left", "in"),
    ("Thigh Left Lower", "in"),
    ("Thigh Right Upper", "in"),
    ("Mid-Thigh Right", "in"),
    ("Thigh Right Lower", "in"),
    ("Calf Left", "in"),
    ("Calf Right", "in"),
    ("Chest Region", ""),
    ("Upper Waist Region", ""),
    ("Lower Waist Region", ""),
    ("Hip Region", ""),
    ("Upper Arm Left Region", ""),
    ("Upper Arm Right Region", ""),
    ("Thigh Left Region", ""),
    ("Thigh Right Region", ""),
    ("Calf Left Region", ""),
    ("Calf Right Region", ""),
]
KNOWN_UNITS = dict(KNOWN_METRICS)
SUMMARY_METRICS = ("Weight", "Height", "BMI", "BMR")

DASHBOARD_METRICS = [
    "Weight",
    "BMI",
    "BMR",
    "Body Fat %",
    "Fat Mass",
    "Lean Mass",
    "Visceral Fat",
    "Waist (Narrowest)",
    "Waist (Abdominal)",
    "Waist (Lower)",
    "Hip",
    "Chest",
]

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")


class ReportError(Exception):
    """The PDF is not a body-scan report in a recognized layout."""


@dataclass
class Scan:
    source: Path
    scanned_at: datetime
    values: dict[str, float]
    body_fat_rank: str | None = None
    peer_comparison: str | None = None
    location: str | None = None
    notes: list[str] = field(default_factory=list)


def page_lines(page: pymupdf.Page) -> list[str]:
    return [line.strip() for line in page.get_text().splitlines() if line.strip()]


def value_after(lines: list[str], label: str) -> str | None:
    try:
        return lines[lines.index(label) + 1]
    except (ValueError, IndexError):
        return None


def first_number(text: str | None) -> float | None:
    match = re.search(r"-?\d+(?:\.\d+)?", text or "")
    return float(match.group()) if match else None


def parse_scan_date(text: str | None) -> datetime:
    for fmt in ("%m/%d/%Y %I:%M:%S %p", "%m/%d/%Y %H:%M:%S", "%m/%d/%Y"):
        try:
            return datetime.strptime(text or "", fmt)
        except ValueError:
            continue
    raise ReportError(f"Could not read the scan date ({text!r}).")


def parse_pairs(lines: list[str]) -> list[tuple[str, float]]:
    """Read alternating label/value lines, stopping at the first non-pair."""
    pairs = []
    for i in range(0, len(lines) - 1, 2):
        label, value = lines[i], lines[i + 1]
        if NUMBER.match(label) or not NUMBER.match(value):
            break
        pairs.append((label, float(value)))
    return pairs


def parse_measurements(doc: pymupdf.Document) -> dict[str, float]:
    for index, page in enumerate(doc):
        lines = page_lines(page)
        if MEASUREMENTS_HEADER not in lines:
            continue
        body = lines[lines.index(MEASUREMENTS_HEADER) + 1 :]
        pairs = parse_pairs(body)
        # Newer reports continue the table on the next page with no header.
        if len(pairs) * 2 == len(body) and index + 1 < doc.page_count:
            pairs += parse_pairs(page_lines(doc[index + 1]))
        metrics: dict[str, float] = {}
        for label, value in pairs:
            if label in metrics:
                raise ReportError(f"Measurement '{label}' appears twice.")
            metrics[label] = value
        return metrics
    raise ReportError(f"No '{MEASUREMENTS_HEADER}' table found.")


def parse_report(path: Path) -> Scan:
    try:
        doc = pymupdf.open(path)
    except Exception as exc:  # PyMuPDF raises several types for unreadable files
        raise ReportError(f"Could not open the PDF ({exc}).") from exc
    with doc:
        if doc.page_count < 2:
            raise ReportError("Too few pages for a body-scan report.")
        summary = page_lines(doc[0])
        if "Scan Date" not in summary or "Wellness Information" not in summary:
            raise ReportError("First page is not a recognized scan summary.")

        scanned_at = parse_scan_date(value_after(summary, "Scan Date"))
        values = parse_measurements(doc)
        for required in ("Body Fat %", "Fat Mass", "Lean Mass"):
            if required not in values:
                raise ReportError(f"Measurement table has no '{required}'.")
            if first_number(value_after(summary, required)) != values[required]:
                raise ReportError(
                    f"'{required}' differs between the summary and measurement table."
                )

        # Snapshot pages caption each measurement as "Label | value".
        for page in doc:
            for line in page_lines(page):
                label, sep, value = line.rpartition(" | ")
                if sep and NUMBER.match(value) and label in values:
                    if float(value) != values[label]:
                        raise ReportError(
                            f"'{label}' differs between the table and snapshot pages."
                        )

        height_weight = value_after(summary, "Height & Weight") or ""
        match = re.search(
            r"(\d+)\s*ft\s*(\d+(?:\.\d+)?)\s*in\s*&\s*(\d+(?:\.\d+)?)\s*lbs?", height_weight
        )
        if not match:
            raise ReportError(f"Could not read height and weight ({height_weight!r}).")
        values["Height"] = int(match.group(1)) * 12 + float(match.group(2))
        values["Weight"] = float(match.group(3))
        for label in ("BMI", "BMR"):
            number = first_number(value_after(summary, label))
            if number is not None:
                values[label] = number

        prefix = "Your body fat % rank is "
        rank = next((line for line in summary if line.startswith(prefix)), None)
        comparison = None
        if "Comparison" in summary and "BMR" in summary:
            start, end = summary.index("Comparison") + 1, summary.index("BMR")
            comparison = " ".join(line for line in summary[start:end] if line != "Rank") or None

        scan = Scan(
            source=path,
            scanned_at=scanned_at,
            values=values,
            body_fat_rank=rank.removeprefix(prefix) if rank else None,
            peer_comparison=comparison,
            location=value_after(summary, "Location"),
        )
        for label in values:
            if label not in KNOWN_UNITS and label not in SUMMARY_METRICS:
                scan.notes.append(f"New measurement '{label}' (unit not verified).")
        return scan


def find_pdfs(folder: Path) -> list[Path]:
    return sorted(
        (
            p
            for p in folder.iterdir()
            if p.is_file()
            and p.suffix.lower() == ".pdf"
            and not p.name.startswith((".", "~$"))  # macOS "._" files and lock files
        ),
        key=lambda p: p.name.lower(),
    )


def unit_for(label: str) -> str:
    return {"Weight": "lb", "Height": "in", "BMI": "", "BMR": "kcal/day"}.get(
        label, KNOWN_UNITS.get(label, "")
    )


def header_for(label: str) -> str:
    unit = unit_for(label)
    return f"{label} [{unit}]" if unit and unit != "%" else label


def number_format_for(label: str) -> str:
    return "0" if label == "BMR" else "0.0"


def style_header_row(ws, row: int, columns: int) -> None:
    for col in range(1, columns + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center")


def metric_columns(scans: list[Scan]) -> list[str]:
    present = {label for scan in scans for label in scan.values}
    columns = [label for label in SUMMARY_METRICS if label in present]
    columns += [label for label, _ in KNOWN_METRICS if label in present]
    for scan in scans:
        columns += [label for label in scan.values if label not in columns]
    return columns


def write_scans_sheet(ws, scans: list[Scan]) -> dict[str, int]:
    metrics = metric_columns(scans)
    headers = (
        ["Scan Date"]
        + [header_for(m) for m in metrics]
        + ["Body Fat Rank", "Peer Comparison", "Location", "Source PDF"]
    )
    ws.append(headers)
    for scan in scans:
        ws.append(
            [scan.scanned_at]
            + [scan.values.get(m) for m in metrics]
            + [scan.body_fat_rank, scan.peer_comparison, scan.location, scan.source.name]
        )

    last_row = len(scans) + 1
    for row in range(2, last_row + 1):
        ws.cell(row=row, column=1).number_format = "yyyy-mm-dd h:mm AM/PM"
        for col, metric in enumerate(metrics, start=2):
            ws.cell(row=row, column=col).number_format = number_format_for(metric)

    table = Table(displayName="ScanData", ref=f"A1:{get_column_letter(len(headers))}{last_row}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)
    style_header_row(ws, 1, len(headers))
    ws.row_dimensions[1].height = 45
    ws.freeze_panes = "B2"
    ws.column_dimensions["A"].width = 21
    for col in range(2, len(headers) + 1):
        ws.column_dimensions[get_column_letter(col)].width = 12
    for offset, width in zip(range(4, 0, -1), (14, 34, 28, 40)):
        ws.column_dimensions[get_column_letter(len(headers) - offset + 1)].width = width
    return {metric: col for col, metric in enumerate(metrics, start=2)}


def axis_bounds(values: list[float]) -> tuple[float, float]:
    low, high = min(values), max(values)
    pad = max((high - low) * 0.15, 0.5)
    return math.floor(low - pad), math.ceil(high + pad)


def add_chart(dashboard, data_ws, scans, columns, title, metrics, anchor) -> None:
    metrics = [m for m in metrics if m in columns]
    values = [s.values[m] for s in scans for m in metrics if m in s.values]
    if not values:
        return
    chart = LineChart()
    chart.title = title
    chart.title.overlay = False
    chart.y_axis.crossAx = 500
    chart.y_axis.number_format = "General"
    chart.y_axis.scaling.min, chart.y_axis.scaling.max = axis_bounds(values)
    chart.x_axis = DateAxis(crossAx=100)
    chart.x_axis.number_format = "m/d"
    chart.x_axis.majorTimeUnit = "days"
    # openpyxl hides axes by default, which leaves charts without labels in Excel.
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.varyColors = False
    if len(metrics) > 1:
        chart.legend.position = "b"
        chart.legend.overlay = False
    else:
        chart.legend = None
    chart.width, chart.height = 14, 8
    last_row = len(scans) + 1
    for metric in metrics:
        chart.add_data(
            Reference(data_ws, min_col=columns[metric], min_row=1, max_row=last_row),
            titles_from_data=True,
        )
    chart.set_categories(Reference(data_ws, min_col=1, min_row=2, max_row=last_row))
    for series in chart.series:
        series.marker.symbol = "circle"
        series.marker.size = 6
        series.smooth = False
    dashboard.add_chart(chart, anchor)


def latest_with(scans: list[Scan], metric: str, before: int | None = None):
    pool = scans if before is None else scans[:before]
    for index in range(len(pool) - 1, -1, -1):
        if metric in pool[index].values:
            return index, pool[index].values[metric]
    return None, None


def friendly_date(value: datetime) -> str:
    return f"{value:%b} {value.day}, {value:%Y}"


def write_dashboard(ws, data_ws, scans: list[Scan], columns: dict[str, int]) -> None:
    first, latest = scans[0], scans[-1]
    now = datetime.now()
    ws["A1"] = "Body Scan Progress"
    ws["A1"].font = Font(size=18, bold=True)
    ws["A2"] = f"Updated {friendly_date(now)} at {now.hour % 12 or 12}:{now:%M %p}"
    ws["A3"] = (
        f"{len(scans)} scans from {friendly_date(first.scanned_at)} "
        f"to {friendly_date(latest.scanned_at)}"
    )
    ws["A3"].font = Font(italic=True, color="595959")

    headers = ["Measurement", "Unit", "First", "Previous", "Latest",
               "Change vs previous", "Change vs first"]
    for col, text in enumerate(headers, start=1):
        ws.cell(row=5, column=col, value=text)
    style_header_row(ws, 5, len(headers))
    ws.row_dimensions[5].height = 30

    row = 6
    for metric in DASHBOARD_METRICS:
        latest_index, latest_value = latest_with(scans, metric)
        if latest_index is None:
            continue
        first_value = next(s.values[metric] for s in scans if metric in s.values)
        _, previous_value = latest_with(scans, metric, before=latest_index)
        cells = [
            metric,
            unit_for(metric),
            first_value,
            previous_value,
            latest_value,
            None if previous_value is None else round(latest_value - previous_value, 1),
            round(latest_value - first_value, 1),
        ]
        fmt = number_format_for(metric)
        for col, value in enumerate(cells, start=1):
            cell = ws.cell(row=row, column=col, value=value)
            if col in (3, 4, 5):
                cell.number_format = fmt
            elif col in (6, 7):
                cell.number_format = f"+{fmt};-{fmt};{fmt}"
        ws.cell(row=row, column=5).font = Font(bold=True)
        row += 1

    ws.cell(row=row + 1, column=1, value=(
        "Changes are differences between reported values, not a health assessment."
    )).font = Font(italic=True, size=9, color="595959")

    for col, width in zip("ABCDEFG", (24, 9, 11, 11, 11, 13, 13)):
        ws.column_dimensions[col].width = width

    chart_row = row + 3
    add_chart(ws, data_ws, scans, columns, "Weight (lb)", ["Weight"], f"A{chart_row}")
    add_chart(ws, data_ws, scans, columns, "Body Fat %", ["Body Fat %"], f"G{chart_row}")
    add_chart(ws, data_ws, scans, columns, "Fat & Lean Mass (lb)", ["Fat Mass", "Lean Mass"],
              f"A{chart_row + 17}")
    add_chart(ws, data_ws, scans, columns, "Waist & Hip (in)",
              ["Waist (Narrowest)", "Waist (Abdominal)", "Waist (Lower)", "Hip"],
              f"G{chart_row + 17}")


def write_log(ws, log: list[tuple[str, str, datetime | None, str]]) -> None:
    ws.append(["Source PDF", "Status", "Scan Date", "Details"])
    style_header_row(ws, 1, 4)
    for entry in log:
        ws.append(list(entry))
    for row in range(2, len(log) + 2):
        ws.cell(row=row, column=3).number_format = "yyyy-mm-dd h:mm AM/PM"
    for col, width in zip("ABCD", (40, 12, 21, 80)):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"


def write_notes(ws) -> None:
    notes = [
        "About this workbook",
        "",
        "This workbook is rebuilt from every PDF in its folder each time Update Body Scans runs.",
        "Do not edit it by hand: changes are replaced on the next update.",
        "The scan date comes from inside each PDF, not from the file name.",
        "Values are copied exactly as printed in the Styku reports.",
        "",
        "Units: the reports label their measurement table 'lbs, in'. Masses are pounds and "
        "circumferences are inches.",
        "'Region' measurements (newer reports only) have no stated unit, so none is shown.",
        "Older reports list 'Android Mass' and 'Gynoid Mass'; newer reports list "
        "'Android Fat Mass' and 'Gynoid Fat Mass'. They are kept in separate columns.",
        "Blank cells mean that report did not include the measurement.",
        "Charts in the reports (such as Shape Score) are images and are not imported.",
    ]
    for text in notes:
        ws.append([text])
    ws["A1"].font = Font(size=14, bold=True)
    ws.column_dimensions["A"].width = 110


def build_workbook(scans: list[Scan], log) -> Workbook:
    wb = Workbook()
    dashboard = wb.active
    dashboard.title = "Dashboard"
    data_ws = wb.create_sheet("Scans")
    columns = write_scans_sheet(data_ws, scans)
    write_dashboard(dashboard, data_ws, scans, columns)
    write_log(wb.create_sheet("Import Log"), log)
    write_notes(wb.create_sheet("Notes"))
    return wb


def save_atomically(wb: Workbook, target: Path) -> None:
    # No leading dot: Samba marks dot-files hidden, and the flag survives the rename.
    handle, temp_name = tempfile.mkstemp(
        prefix=f"{target.stem} (updating) ", suffix=".xlsx", dir=target.parent
    )
    os.close(handle)
    try:
        wb.save(temp_name)
        os.replace(temp_name, target)
    finally:
        if os.path.exists(temp_name):
            os.remove(temp_name)


def run(folder: Path, workbook_path: Path) -> int:
    if not folder.is_dir():
        print(f"ERROR: Scan folder not found: {folder}")
        return 2
    lock_file = workbook_path.with_name(f"~${workbook_path.name}")
    if lock_file.exists():
        print(f"ERROR: '{workbook_path.name}' appears to be open in Excel. Close it and try again.")
        print(f"(If Excel is closed, delete the leftover lock file '{lock_file.name}'.)")
        return 2

    pdfs = find_pdfs(folder)
    if not pdfs:
        print(f"ERROR: No PDF files found in {folder}")
        return 2

    log: list[tuple[str, str, datetime | None, str]] = []
    by_date: dict[datetime, Scan] = {}
    failures = 0
    for pdf in pdfs:
        try:
            scan = parse_report(pdf)
        except ReportError as exc:
            failures += 1
            log.append((pdf.name, "Error", None, str(exc)))
            print(f"SKIPPED   {pdf.name}: {exc}")
            continue
        if scan.scanned_at in by_date:
            original = by_date[scan.scanned_at].source.name
            log.append((pdf.name, "Duplicate", scan.scanned_at, f"Same scan as '{original}'."))
            print(f"DUPLICATE {pdf.name}: same scan as '{original}'")
            continue
        by_date[scan.scanned_at] = scan
        details = " ".join([f"{len(scan.values)} values imported."] + scan.notes)
        log.append((pdf.name, "Imported", scan.scanned_at, details))
        print(f"IMPORTED  {scan.scanned_at:%Y-%m-%d}  {pdf.name}")

    if not by_date:
        print("ERROR: None of the PDFs could be read; the workbook was not changed.")
        return 2

    scans = sorted(by_date.values(), key=lambda s: s.scanned_at)
    log.sort(key=lambda entry: (entry[2] is None, entry[2] or datetime.min, entry[0]))
    try:
        save_atomically(build_workbook(scans, log), workbook_path)
    except OSError as exc:
        print(f"ERROR: Could not save the workbook ({exc}). Is it open in Excel?")
        return 2

    print(f"\nUpdated {workbook_path} with {len(scans)} scans.")
    if failures:
        print(f"WARNING: {failures} PDF(s) were skipped. See the Import Log sheet.")
        return 1
    return 0


def main() -> int:
    # File names synced from a Mac can contain characters some consoles can't print.
    sys.stdout.reconfigure(errors="replace")
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("folder", type=Path, help="Folder containing the body-scan PDFs")
    parser.add_argument("--workbook", type=Path,
                        help=f"Output path (default: FOLDER/{WORKBOOK_NAME})")
    args = parser.parse_args()
    return run(args.folder, args.workbook or args.folder / WORKBOOK_NAME)


if __name__ == "__main__":
    sys.exit(main())
