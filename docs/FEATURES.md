# Body Scan Tracker: Features and Functionality

**Version: 1.0**

Body Scan Tracker reads supported Styku PDF reports and builds an Excel workbook
for tracking reported measurements over time. The importer runs on the Mac; the
PDFs and workbook are stored on the QNAP share. The Dashboard is one sheet in
the tracker workbook, not a separate dashboard project.

## Dashboard sheet

The **Dashboard** sheet shows the update time, number of imported scans and
date range, followed by a summary of the available key measurements:

- Weight, BMI and basal metabolic rate (BMR).
- Body fat percentage, fat mass, lean mass and visceral fat.
- Narrowest, abdominal and lower waist, hip, and chest measurements.

For each measurement, the table shows its unit, first, previous and latest
available values, and the changes from the previous and first values. These
are selected per measurement: if a report does not include one, its latest
available value can come from an earlier scan. A previous value and change are
blank when only one value is available. Body-fat percentage changes are
**percentage-point** differences, not relative percent changes.

Four date-based line charts show:

1. Weight.
2. Body fat percentage.
3. Fat mass and lean mass.
4. Narrowest, abdominal and lower waist, and hip.

Charts are created when their data is available. Their vertical ranges are
adjusted to the available values rather than starting at zero; read the axis
labels when comparing changes.

## Other workbook sheets

| Sheet | Purpose |
| --- | --- |
| **Scans** | One row per imported scan, with the scan date and time, available measurements, report rank and peer comparison when present, location, and source filename. The table can be filtered in Excel. |
| **Import Log** | Each PDF's imported, duplicate or error status, scan date when available, and details including unfamiliar measurement labels. |
| **Notes** | Reminders about rebuilding, units, missing fields and report differences. |

Measurements not included in a report remain blank. Older `Android Mass` and
`Gynoid Mass` labels and newer `Android Fat Mass` and `Gynoid Fat Mass` labels
are stored separately, rather than assumed equivalent. Region measurements
are included without a unit because their units were not established from the
reports.

## Importing and updating

1. Save a supported PDF in the `RLT Body Scans` folder on the QNAP share.
2. Close `Body Scan Tracker.xlsx` in Excel.
3. Open **Update Body Scans** on the Mac desktop. The app locates or attempts
   to connect to the share, rebuilds the workbook and opens it. It does not
   open a Terminal window for routine updates.

The importer reads selectable PDF text; it does not use OCR. It reads scan
dates from inside reports and sorts scans chronologically. PDFs with the same
scan date and time are treated as duplicates; this is a timestamp check, not a
content comparison. Hidden files, including macOS `._` files, are ignored.

For supported layouts, the importer reads the measurement table, including its
continuation page in newer reports. It checks body fat percentage, fat mass and
lean mass against the summary, and compares available measurement snapshot
captions with the table. Unreadable or unrecognized reports are skipped and
listed in the Import Log. If some PDFs are skipped, the app displays a warning;
if none can be imported, the workbook is not replaced.

Each update rebuilds the workbook from the PDFs currently in the folder.
Removing a PDF removes its scan from the next workbook, and manual workbook
edits are lost. The importer checks for Excel's lock file and saves through a
temporary file before replacement; close the workbook before updating.

## Requirements, privacy and limitations

- macOS with Python 3.10 or later, Excel, access to the QNAP share set in the
  local `config.sh`, and the installed **Update Body Scans** app. See
  [README.md](../README.md) for setup.
- PDF processing is local to the Mac. The reports and workbook remain on the
  configured share; dependency installation requires internet access.
- The importer supports the observed text-based report layouts, not arbitrary
  PDFs or image-only scans. A future report layout may require an importer
  update and should be checked against its source.
- Image-only report content such as Shape Score is not imported.
- Reported body-composition values are estimates. Changes displayed by the
  workbook are differences between reported values, not a health assessment.

See [CHANGELOG.md](../CHANGELOG.md) for the release history.
