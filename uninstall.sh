#!/usr/bin/env bash
# Remove native desktop integration (and optionally purge all installed Office/Wine data).
set -euo pipefail

REPO_ROOT="$(cd "$(dirname "$0")" && pwd)"
OFFICE_DATA_DIR="${OFFICE_DATA_DIR:-$HOME/.local/share/office-for-linux}"
PURGE=0
ASSUME_YES=0

while [[ $# -gt 0 ]]; do
  case "$1" in
    --purge) PURGE=1; shift ;;
    --yes|-y) ASSUME_YES=1; shift ;;
    --data-dir) OFFICE_DATA_DIR="$2"; shift 2 ;;
    -h|--help)
      echo "Usage: ./uninstall.sh [--purge] [--yes] [--data-dir PATH]"
      exit 0
      ;;
    *)
      echo "Unknown option: $1" >&2
      exit 2
      ;;
  esac
done

export OFFICE_DATA_DIR
python3 "$REPO_ROOT/scripts/desktop-integration.py" remove

if [[ "$PURGE" -eq 1 ]]; then
  if [[ -d "$OFFICE_DATA_DIR" ]]; then
    if [[ "$ASSUME_YES" -eq 0 ]]; then
      read -r -p "Delete ALL data under $OFFICE_DATA_DIR (including Office prefix and login state)? [y/N] " ans
      [[ "$ans" == "y" || "$ans" == "Y" ]] || { echo "Aborted purge."; exit 0; }
    fi
    rm -rf -- "$OFFICE_DATA_DIR"
    echo "Purged $OFFICE_DATA_DIR"
  fi
fi

echo "Uninstall complete."
