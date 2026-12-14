<p align="center">
  <img src="assets/icon.png" alt="Body Scan Tracker logo" width="180">
</p>

<h1 align="center">Body Scan Tracker</h1>

<p align="center"><strong>Version 1.0</strong></p>

Body Scan Tracker imports supported Styku body-scan PDFs and builds an Excel
workbook to track reported measurements over time. A macOS app runs the
importer locally, while the PDFs and workbook are stored on a QNAP share.

![Sample Excel Dashboard sheet showing fictional measurements](docs/images/dashboard-sample.png)

*Sample workbook view. All measurements and dates shown are fictional.*

See the [features and functionality guide](docs/FEATURES.md) and
[changelog](CHANGELOG.md) for the 1.0 release and reconstructed development milestones.

## Features

- Read selectable text from supported Styku PDF report layouts.
- Compare first, previous and latest measurements and view progress charts.
- Keep detailed scan records and import statuses in the workbook.
- Update from a Mac app without a routine Terminal window.
- Keep reports and the generated workbook on the configured QNAP share.

## One-time Mac setup

1. Install Python 3.10 or newer from <https://www.python.org/downloads/macos/>.
2. Copy `mac/config.example.sh` to `mac/config.sh` and set:
   - `SHARE_URL`: the SMB share, for example `smb://nas.example.com/Users`.
   - `SCANS_SUBPATH`: the scans folder relative to that share, for example
     `your-user/Documents/RLT Body Scans`.

   `config.sh` is ignored by Git, so your network details stay local.
3. Connect to the share in Finder: **Go > Connect to Server**, enter your `SHARE_URL`.
   Optionally tick **Remember this password in my keychain**.
4. Open **Terminal**, type `bash ` (with a trailing space), drag **Install on Mac.command**
   from the `mac` folder into the Terminal window, and press Return.

The installer puts the tracker and a copy of `config.sh` in
`~/Library/Application Support/Body Scan Tracker`, and adds the **Update Body Scans**
app to your Desktop with the tracker icon (`assets/icon.png`; `assets/icon-app.png` is
the copy built into the app). If `mac/config.sh` is missing, the installer creates it
from the example and asks you to edit it first.
It replaces the earlier `Update Body Scans.command` launcher if present.

## Adding a scan

1. Save the new PDF in the `RLT Body Scans` folder. Any file name works.
2. Close `Body Scan Tracker.xlsx` if it is open.
3. Double-click **Update Body Scans** on your Desktop. It runs without a Terminal window,
   connects to the QNAP if needed, rebuilds the workbook, and opens it. A message appears
   only if the workbook could not be updated or some PDFs were skipped.

The first time, macOS may ask whether **Update Body Scans** can access files on a network
volume. Click **Allow**.

## Workbook sheets

- **Dashboard**: first, previous, and latest values for key measurements, plus charts.
- **Scans**: one row per scan with every measurement in the reports.
- **Import Log**: each PDF's import status, including skipped or duplicate files.
- **Notes**: units and report-format differences.

The workbook is rebuilt from all PDFs on every update, so do not edit it by hand.
Keep the original PDFs in the folder: removing one removes its scan from the next workbook.

## Repository contents

```
Body-Scan-Tracker/
├── assets/            Desktop and app icons (icon.png, icon-app.png)
├── docs/              Feature guide and README images
├── mac/               Mac installer, app launcher and share-settings template
├── src/               PDF importer and workbook generator
├── CHANGELOG.md       Release history
├── LICENSE            MIT License
├── README.md          This file
└── requirements.txt   Pinned Python dependencies
```

| Path | Purpose |
| --- | --- |
| `src/body_scan_tracker.py` | PDF importer and workbook generator |
| `mac/Install on Mac.command` | One-time Mac installer |
| `mac/update_body_scans.sh`, `mac/Update Body Scans.applescript` | Silent app launcher |
| `mac/config.example.sh` | Template for the local, Git-ignored `mac/config.sh` share settings |
| `assets/icon.png`, `assets/icon-app.png` | Desktop and app artwork |
| `docs/images/dashboard-sample.png` | Workbook preview with fictional data |
| [docs/FEATURES.md](docs/FEATURES.md), [CHANGELOG.md](CHANGELOG.md) | Feature guide and release history |

The installer locates `src/`, `assets/` and `requirements.txt` relative to the
`mac/` folder, so keep the repository layout intact.

## Privacy

Do not upload real scan PDFs, generated workbooks, personal screenshots or
other health data. The `.gitignore` excludes PDFs, spreadsheets, `config.sh`
and common local files as a precaution, but review staged files before every upload.

## Updating the tracker

To install changed tracker files, run the installer again.

## License

Licensed under the [MIT License](LICENSE).
