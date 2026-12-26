#!/usr/bin/env bash
# Download, SHA-256 verify, and install a prebuilt relocatable offix-wine WoW64 release.
set -euo pipefail

REPO_ROOT="$(cd "$(dirname "$0")/.." && pwd)"
# shellcheck disable=SC1091
source "$REPO_ROOT/manifests/wine-release.env"

OFFICE_DATA_DIR="${OFFICE_DATA_DIR:-$HOME/.local/share/office-for-linux}"
OFFICE_CACHE_DIR="${OFFICE_CACHE_DIR:-$OFFICE_DATA_DIR/cache}"
WINE_INSTALL="$OFFICE_DATA_DIR/wine"
TAG="$OFFIX_WINE_TAG"
TARBALL=""
FORCE=0

usage() {
  cat <<EOF
Usage: $0 [options]

Options:
  --data-dir PATH     Override data directory (default: ~/.local/share/office-for-linux)
  --install-dir PATH  Override Wine installation directory (default: \$OFFICE_DATA_DIR/wine)
  --cache-dir PATH    Override download cache directory (default: \$OFFICE_DATA_DIR/cache)
  --tag TAG           Release tag to download, or "latest" (default: $OFFIX_WINE_TAG)
  --tarball PATH      Install from a local offix-wine .tar.xz archive
  --force             Reinstall even if the pinned revision is already present
  -h, --help          Show this help message
EOF
}

while [[ $# -gt 0 ]]; do
  case "$1" in
    --data-dir)
      OFFICE_DATA_DIR="$2"
      OFFICE_CACHE_DIR="$OFFICE_DATA_DIR/cache"
      WINE_INSTALL="$OFFICE_DATA_DIR/wine"
      shift 2
      ;;
    --install-dir)
      WINE_INSTALL="$2"
      shift 2
      ;;
    --cache-dir)
      OFFICE_CACHE_DIR="$2"
      shift 2
      ;;
    --tag)
      TAG="$2"
      shift 2
      ;;
    --tarball)
      TARBALL="$2"
      shift 2
      ;;
    --force)
      FORCE=1
      shift
      ;;
    -h|--help)
      usage
      exit 0
      ;;
    *)
      usage >&2
      exit 2
      ;;
  esac
done

verify_sha256() {
  local expected=$1 file=$2
  echo "$expected  $file" | sha256sum -c - >/dev/null
}

STAMP_FILE="$WINE_INSTALL/.office-wine-rev"
if [[ "$FORCE" -eq 0 && -z "$TARBALL" && "$TAG" == "$OFFIX_WINE_TAG" && -x "$WINE_INSTALL/bin/wine" && -f "$STAMP_FILE" ]]; then
  if [[ "$(cat "$STAMP_FILE")" == "$OFFIX_WINE_REV" ]]; then
    echo "Prebuilt offix-wine is already installed at revision $OFFIX_WINE_REV ($WINE_INSTALL)"
    exit 0
  fi
fi

mkdir -p "$OFFICE_DATA_DIR" "$OFFICE_CACHE_DIR/downloads" "$(dirname "$WINE_INSTALL")"

ARCHIVE=""
if [[ -n "$TARBALL" ]]; then
  [[ -f "$TARBALL" ]] || {
    echo "Local offix-wine tarball not found: $TARBALL" >&2
    exit 1
  }
  ARCHIVE="$TARBALL"
  echo "Using local offix-wine tarball: $ARCHIVE"
else
  if [[ "$TAG" == "latest" ]]; then
    echo "Resolving latest release tag from $OFFIX_WINE_REPO..."
    TAG="$(curl --proto '=https' -fsSL "https://api.github.com/repos/$OFFIX_WINE_REPO/releases/latest" \
      | python3 -c 'import json, sys; print(json.load(sys.stdin)["tag_name"])' || true)"
    [[ -n "$TAG" ]] || {
      echo "ERROR: Could not resolve latest release tag for $OFFIX_WINE_REPO." >&2
      echo "You can check https://github.com/$OFFIX_WINE_REPO/releases or build from source with ./install.sh --build-wine" >&2
      exit 1
    }
  fi

  PREFIX="$TAG"
  if [[ "$PREFIX" != offix-wine-* ]]; then
    PREFIX="offix-wine-$TAG"
  fi
  ASSET="${PREFIX}-linux-x86_64.tar.xz"
  BASE_URL="https://github.com/$OFFIX_WINE_REPO/releases/download/$TAG"
  ARCHIVE="$OFFICE_CACHE_DIR/downloads/$ASSET"

  EXPECTED_SHA=""
  if [[ -n "$OFFIX_WINE_SHA256" && "$TAG" == "$OFFIX_WINE_TAG" ]]; then
    EXPECTED_SHA="$OFFIX_WINE_SHA256"
  else
    echo "Fetching checksums for $OFFIX_WINE_REPO release $TAG..."
    SUMS_TMP="$(mktemp "$OFFICE_CACHE_DIR/downloads/SHA256SUMS.XXXXXX")"
    trap 'rm -f -- "$SUMS_TMP"' EXIT
    if ! curl --proto '=https' -fLsS --retry 3 "$BASE_URL/SHA256SUMS.txt" -o "$SUMS_TMP"; then
      echo "ERROR: Prebuilt release '$TAG' is unavailable (SHA256SUMS.txt could not be fetched from $BASE_URL/SHA256SUMS.txt)." >&2
      echo "The release may still be building on GitHub Actions: https://github.com/$OFFIX_WINE_REPO/actions" >&2
      echo "Retry later, or compile from source now with: ./install.sh --build-wine" >&2
      exit 1
    fi
    EXPECTED_SHA="$(awk -v asset="$ASSET" '$2 == asset || $2 == ("*" asset) { print $1; exit }' "$SUMS_TMP")"
    rm -f -- "$SUMS_TMP"
    trap - EXIT
    [[ -n "$EXPECTED_SHA" ]] || {
      echo "ERROR: Checksum entry for $ASSET not found in SHA256SUMS.txt for release $TAG." >&2
      exit 1
    }
  fi

  if [[ -f "$ARCHIVE" ]] && verify_sha256 "$EXPECTED_SHA" "$ARCHIVE" 2>/dev/null; then
    echo "Verified cached prebuilt Wine archive: $ASSET"
  else
    echo "Downloading prebuilt offix-wine: $ASSET ($TAG)"
    dl_ok=0
    for attempt in $(seq 1 5); do
      if curl --proto '=https' -fL --retry 3 -C - "$BASE_URL/$ASSET" -o "$ARCHIVE.part"; then
        dl_ok=1
        break
      fi
      echo "Retry $attempt/5 for $ASSET..." >&2
      sleep 2
    done
    [[ "$dl_ok" -eq 1 ]] || {
      echo "ERROR: Failed to download $BASE_URL/$ASSET" >&2
      echo "Retry later, or compile from source with: ./install.sh --build-wine" >&2
      exit 1
    }
    verify_sha256 "$EXPECTED_SHA" "$ARCHIVE.part" || {
      echo "ERROR: SHA-256 verification failed for $ASSET" >&2
      rm -f -- "$ARCHIVE.part"
      exit 1
    }
    mv -f -- "$ARCHIVE.part" "$ARCHIVE"
    echo "Verified download: $ASSET"
  fi
fi

stage="$(mktemp -d "$OFFICE_DATA_DIR/wine-stage.XXXXXX")"
trap 'rm -rf -- "$stage"' EXIT

echo "Extracting prebuilt offix-wine into staging directory..."
first_entry="$(tar -tJf "$ARCHIVE" | head -n 1)"
if [[ "$first_entry" == offix-wine/* || "$first_entry" == ./offix-wine/* ]]; then
  tar -xJf "$ARCHIVE" -C "$stage" --strip-components=1
else
  tar -xJf "$ARCHIVE" -C "$stage"
fi

echo "Verifying prebuilt Wine binaries, PE resources, and exports..."
"$stage/bin/wine" --version
python3 "$REPO_ROOT/scripts/verify-wine.py" "$stage"

if [[ ! -f "$stage/.office-wine-rev" ]]; then
  if [[ "$TAG" == "$OFFIX_WINE_TAG" && -z "$TARBALL" ]]; then
    echo "$OFFIX_WINE_REV" > "$stage/.office-wine-rev"
  else
    echo "$TAG" > "$stage/.office-wine-rev"
  fi
fi

rm -rf -- "$WINE_INSTALL"
mv -T "$stage" "$WINE_INSTALL"
trap - EXIT

echo "Done: $WINE_INSTALL/bin/wine ($("$WINE_INSTALL/bin/wine" --version))"
