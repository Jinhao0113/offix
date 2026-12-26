#!/usr/bin/env bash
# One-click reproducible installer for Office Home 2024 / Microsoft 365 on Linux.
set -euo pipefail

REPO_ROOT="$(cd "$(dirname "$0")" && pwd)"
OFFICE_DATA_DIR="${OFFICE_DATA_DIR:-$HOME/.local/share/office-for-linux}"
SKIP_DEPS=0
BUILD_WINE=0
REBUILD_WINE=0
WINE_TAG=""
WINE_TARBALL=""
FRESH_PREFIX=0
SKIP_DESKTOP=0
NO_DEFAULT=0
NO_DOCK=0
ODT_OVERRIDE=""

while [[ $# -gt 0 ]]; do
  case "$1" in
    --skip-deps) SKIP_DEPS=1; shift ;;
    --build-wine) BUILD_WINE=1; shift ;;
    --rebuild-wine) BUILD_WINE=1; REBUILD_WINE=1; shift ;;
    --wine-tag) WINE_TAG="$2"; shift 2 ;;
    --wine-tarball) WINE_TARBALL="$2"; shift 2 ;;
    --fresh-prefix) FRESH_PREFIX=1; shift ;;
    --skip-desktop) SKIP_DESKTOP=1; shift ;;
    --no-default) NO_DEFAULT=1; shift ;;
    --no-dock) NO_DOCK=1; shift ;;
    --data-dir) OFFICE_DATA_DIR="$2"; shift 2 ;;
    --odt) ODT_OVERRIDE="$2"; shift 2 ;;
    -h|--help)
      cat <<'EOF'
Usage: ./install.sh [options]

Options:
  --skip-deps          Skip system dependency installation (apt-get)
  --build-wine         Build offix-wine from the wine/ submodule instead of using a prebuilt release
  --rebuild-wine       Force rebuilding offix-wine from source (implies --build-wine)
  --wine-tag TAG       Download a specific prebuilt offix-wine release tag (or "latest")
  --wine-tarball PATH  Install prebuilt offix-wine from a local .tar.xz archive
  --fresh-prefix       Force a clean Office installation
  --skip-desktop       Skip .desktop, icons, MIME defaults, and Dock pinning
  --no-default         Do not set Office 2024 as default app for Office files
  --no-dock            Do not pin Word/Excel/PowerPoint to the GNOME Dock
  --data-dir PATH      Override data directory (default: ~/.local/share/office-for-linux)
  --odt PATH           Use a local Office Deployment Tool setup.exe
EOF
      exit 0
      ;;
    *)
      echo "Unknown option: $1 (try --help)" >&2
      exit 2
      ;;
  esac
done

export OFFICE_DATA_DIR

echo "==> [1/6] Checking and installing system dependencies"
if [[ "$SKIP_DEPS" -eq 0 ]]; then
  if [[ "$BUILD_WINE" -eq 1 ]]; then
    "$REPO_ROOT/scripts/install-deps.sh"
  else
    "$REPO_ROOT/scripts/install-deps.sh" --runtime-only
  fi
else
  echo "Skipped (--skip-deps)"
fi

if [[ "$BUILD_WINE" -eq 1 ]]; then
  echo "==> [2/6] Building self-maintained WoW64 Wine from source (office-2024 branch)"
  if [[ ! -f "$REPO_ROOT/wine/configure" ]]; then
    git -C "$REPO_ROOT" submodule update --init wine
  fi
  wine_args=(--data-dir "$OFFICE_DATA_DIR")
  [[ "$REBUILD_WINE" -eq 1 ]] && wine_args+=(--force)
  "$REPO_ROOT/scripts/build-wine.sh" "${wine_args[@]}"
else
  echo "==> [2/6] Downloading prebuilt WoW64 offix-wine release"
  wine_args=(--data-dir "$OFFICE_DATA_DIR")
  [[ -n "$WINE_TAG" ]] && wine_args+=(--tag "$WINE_TAG")
  [[ -n "$WINE_TARBALL" ]] && wine_args+=(--tarball "$WINE_TARBALL")
  "$REPO_ROOT/scripts/fetch-wine.sh" "${wine_args[@]}"
fi

echo "==> [3/6] Fetching and verifying official runtimes and Office media"
fetch_args=(--data-dir "$OFFICE_DATA_DIR")
[[ -n "$ODT_OVERRIDE" ]] && fetch_args+=(--odt "$ODT_OVERRIDE")
if [[ "$FRESH_PREFIX" -eq 0 && -d "$OFFICE_DATA_DIR/profile/prefix/drive_c/Program Files/Microsoft Office/root/Office16" ]]; then
  fetch_args+=(--skip-office-media)
elif [[ "$FRESH_PREFIX" -eq 0 && -d "$REPO_ROOT/.local/home2024/prefix/drive_c/Program Files/Microsoft Office/root/Office16" ]]; then
  fetch_args+=(--skip-office-media)
fi
"$REPO_ROOT/scripts/fetch-media.sh" "${fetch_args[@]}"

echo "==> [4/6] Preparing Office Home 2024 Wine prefix"
prefix_args=(--data-dir "$OFFICE_DATA_DIR")
[[ "$FRESH_PREFIX" -eq 1 ]] && prefix_args+=(--fresh)
"$REPO_ROOT/scripts/setup-prefix.sh" "${prefix_args[@]}"

echo "==> [5/6] Configuring native Linux desktop integration"
if [[ "$SKIP_DESKTOP" -eq 0 ]]; then
  desk_args=(install)
  [[ "$NO_DEFAULT" -eq 1 ]] && desk_args+=(--no-default)
  [[ "$NO_DOCK" -eq 1 ]] && desk_args+=(--no-dock)
  python3 "$REPO_ROOT/scripts/desktop-integration.py" "${desk_args[@]}"
else
  echo "Skipped (--skip-desktop)"
fi

echo "==> [6/6] Running health check"
"$REPO_ROOT/bin/office2024" doctor

cat <<'EOF'

Installation complete!

Next steps:
  1. Launch Word, Excel, or PowerPoint from your Dock / app menu, or run:
       office2024 word
  2. Sign in with a Microsoft account that has a genuine Microsoft 365
     subscription or Office Home 2024 Retail license (redeem retail keys
     first at https://setup.office.com).
  3. Customize Direct2D antialiasing or native file dialog mode via:
       office2024 winecfg
EOF
