#!/bin/bash
# Updates "Body Scan Tracker.xlsx" from the body-scan PDFs on the network share
# configured in config.sh.
# Run by "Update Body Scans.app"; prints messages for the app to display.

APP_DIR="$HOME/Library/Application Support/Body Scan Tracker"
CONFIG_FILE="$APP_DIR/config.sh"
WORKBOOK_NAME="Body Scan Tracker.xlsx"

if [[ ! -f "$CONFIG_FILE" ]]; then
  echo "The tracker settings are missing. Create config.sh from config.example.sh"
  echo "and run \"Install on Mac.command\" again."
  exit 2
fi
# shellcheck source=config.example.sh
source "$CONFIG_FILE"
if [[ -z "${SHARE_URL:-}" || -z "${SCANS_SUBPATH:-}" ]]; then
  echo "SHARE_URL and SCANS_SUBPATH must be set in $CONFIG_FILE."
  exit 2
fi

find_scans_folder() {
  local volume
  for volume in /Volumes/*; do
    if [[ -d "$volume/$SCANS_SUBPATH" ]]; then
      printf '%s\n' "$volume/$SCANS_SUBPATH"
      return 0
    fi
  done
  return 1
}

if [[ ! -x "$APP_DIR/venv/bin/python" ]]; then
  echo "The tracker is not installed. Run \"Install on Mac.command\" first."
  exit 2
fi

if ! SCANS_DIR="$(find_scans_folder)"; then
  osascript -e "mount volume \"$SHARE_URL\"" >/dev/null 2>&1
  for _ in {1..20}; do
    SCANS_DIR="$(find_scans_folder)" && break
    sleep 1
  done
fi

if [[ -z "$SCANS_DIR" || ! -d "$SCANS_DIR" ]]; then
  echo "Could not find the scans folder on the network share."
  echo "Connect to $SHARE_URL in Finder (Go > Connect to Server) and try again."
  exit 2
fi

"$APP_DIR/venv/bin/python" "$APP_DIR/body_scan_tracker.py" "$SCANS_DIR"
status=$?

if [[ $status -le 1 ]]; then
  open "$SCANS_DIR/$WORKBOOK_NAME"
fi
exit "$status"
