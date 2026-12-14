# Body Scan Tracker Changelog

**Current version: 1.0**

The pre-1.0 entries below are **retrospectively numbered development
milestones**, reconstructed from the project conversation. They were not
previously published releases or separately versioned builds. Milestones
describe the progression; the current behavior is documented in
[FEATURES.md](docs/FEATURES.md).

## 1.0 - 2026-12-14

- Marked the completed tracker as version 1.0.
- Added the features and functionality guide and this reconstructed changelog.
- Moved the network share address and scans folder into a local, Git-ignored
  `config.sh`, with `config.example.sh` as a template using a generic address.
- Prepared the GitHub repository structure, MIT license and README preview.
- Organized the repository into `src/`, `mac/`, `assets/` and `docs/` folders.

## 0.5 - 2026-12-12 - Original desktop icon

- Revised the Mac app's icon installation to apply the original artwork as a
  custom Finder icon and use a padded copy for the app's built-in icon.
- Addressed the light background seen behind the desktop app icon.

## 0.4 - 2026-12-12 - Silent Mac app

- Replaced the Terminal-based update launcher with a locally compiled Mac app.
- Kept the workbook-opening workflow and added dialogs for failed updates and
  skipped PDFs, without a routine Terminal window.

## 0.3 - 2026-12-12 - Tracker icon

- Created a body-scan and red-light-therapy icon with transparent corners.
- Added icon installation for the original Mac desktop launcher.

## 0.2 - 2026-12-12 - Importer and Excel workbook

- Built the local PDF importer and Excel workbook with Dashboard, Scans, Import
  Log and Notes sheets, summary comparisons and date-based charts.
- Supported the observed older and newer report layouts, including continued
  measurement tables, separate changed labels and blank missing measurements.
- Added summary and snapshot checks, timestamp-based duplicate handling,
  skipped-file reporting, Excel lock-file checking and temporary-file saves.
- Added the Mac installer and launcher for the QNAP share; corrected the
  workbook's hidden-file behavior on the share.
- Refined chart axes, labels, legends and colours after checking in Excel.

## 0.1 - 2026-12-12 - Feasibility and design

- Examined eight Styku reports and confirmed that their main measurements could
  be extracted from text without OCR.
- Compared Excel, a local application and database options, then selected an
  Excel workbook with a Mac-run importer and PDFs stored on the QNAP share.
- Identified differences in report layouts and the need to preserve original
  labels and review units for regional measurements.
