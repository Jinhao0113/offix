#!/usr/bin/env bash
# Fetch and SHA-256 verify official runtimes, ODT, and Office Home 2024 Current media.
set -euo pipefail

REPO_ROOT="$(cd "$(dirname "$0")/.." && pwd)"
OFFICE_DATA_DIR="${OFFICE_DATA_DIR:-$HOME/.local/share/office-for-linux}"
OFFICE_CACHE_DIR="${OFFICE_CACHE_DIR:-$OFFICE_DATA_DIR/cache}"
ODT_OVERRIDE=""
SKIP_OFFICE_MEDIA=0

while [[ $# -gt 0 ]]; do
  case "$1" in
    --cache-dir)
      OFFICE_CACHE_DIR="$2"
      shift 2
      ;;
    --data-dir)
      OFFICE_DATA_DIR="$2"
      OFFICE_CACHE_DIR="$OFFICE_DATA_DIR/cache"
      shift 2
      ;;
    --odt)
      ODT_OVERRIDE="$2"
      shift 2
      ;;
    --skip-office-media)
      SKIP_OFFICE_MEDIA=1
      shift
      ;;
    *)
      echo "Usage: $0 [--data-dir PATH] [--cache-dir PATH] [--odt /path/to/setup.exe] [--skip-office-media]" >&2
      exit 2
      ;;
  esac
done

umask 077
mkdir -p "$OFFICE_CACHE_DIR"/{downloads,msxml6,gecko,odt,home-current/Office/Data}

verify_sha256() {
  local expected=$1 file=$2
  echo "$expected  $file" | sha256sum -c - >/dev/null
}

reuse_if_valid() {
  local expected=$1 dst=$2 candidate=$3
  if [[ -f "$candidate" ]] && verify_sha256 "$expected" "$candidate" 2>/dev/null; then
    if [[ "$candidate" != "$dst" ]]; then
      cp -f --reflink=auto "$candidate" "$dst"
    fi
    return 0
  fi
  return 1
}

fetch_pinned() {
  local expected=$1 filename=$2 url=$3
  local dst="$OFFICE_CACHE_DIR/downloads/$filename"
  shift 3

  if [[ -f "$dst" ]] && verify_sha256 "$expected" "$dst" 2>/dev/null; then
    echo "Verified cache: $filename"
    return 0
  fi
  for cand in "$@"; do
    if reuse_if_valid "$expected" "$dst" "$cand"; then
      echo "Reused local verified file: $cand"
      return 0
    fi
  done

  echo "Downloading: $filename"
  for attempt in $(seq 1 10); do
    if curl --proto '=https' -fLsS --retry 3 -C - "$url" -o "$dst.part"; then
      break
    fi
    echo "Retry $attempt/10 for $filename..." >&2
    sleep 2
  done
  verify_sha256 "$expected" "$dst.part" || {
    echo "SHA-256 verification failed for $filename" >&2
    rm -f "$dst.part"
    exit 1
  }
  mv -f "$dst.part" "$dst"
  echo "OK: $filename"
}

# 1. Third-party runtimes (MSXML6 SP2, Wine Gecko 2.47.4, Edge WebView2 159)
while read -r hash filename url; do
  [[ -z "$hash" || "$hash" == \#* ]] && continue
  extras=()
  case "$filename" in
    msxml6-KB2957482-enu-amd64.exe)
      extras+=("$REPO_ROOT/.local/msxml.exe")
      ;;
    wine-gecko-2.47.4-x86_64.tar.xz)
      extras+=("$REPO_ROOT/.local/home-deps/gecko.tar.xz")
      ;;
    MicrosoftEdgeWebView2RuntimeInstallerX64.exe)
      extras+=("$REPO_ROOT/.local/home-deps/webview.exe")
      ;;
  esac
  fetch_pinned "$hash" "$filename" "$url" "${extras[@]}"
done < "$REPO_ROOT/manifests/runtimes.sha256"

# Extract MSXML6 SP2 DLLs for x86_64 and i386
msxml_dst="$OFFICE_CACHE_DIR/msxml6"
if [[ ! -f "$msxml_dst/System32/msxml6.dll" || ! -f "$msxml_dst/SysWOW64/msxml6.dll" ]]; then
  if [[ -f "$REPO_ROOT/.local/sp2/System32/msxml6.dll" && -f "$REPO_ROOT/.local/sp2/SysWOW64/msxml6.dll" ]]; then
    mkdir -p "$msxml_dst/System32" "$msxml_dst/SysWOW64"
    cp -f "$REPO_ROOT/.local/sp2/System32/"msxml6*.dll "$msxml_dst/System32/"
    cp -f "$REPO_ROOT/.local/sp2/SysWOW64/"msxml6*.dll "$msxml_dst/SysWOW64/"
    echo "Reused extracted MSXML6 SP2 DLLs from .local/sp2"
  else
    tmp_msxml=$(mktemp -d "$OFFICE_CACHE_DIR/msxml6-extract.XXXXXX")
    trap 'rm -rf -- "$tmp_msxml"' EXIT
    cabextract -q -d "$tmp_msxml" "$OFFICE_CACHE_DIR/downloads/msxml6-KB2957482-enu-amd64.exe"
    cabextract -q -d "$tmp_msxml" "$tmp_msxml/msxml6.msi"
    mkdir -p "$msxml_dst/System32" "$msxml_dst/SysWOW64"
    cp -f "$tmp_msxml/msxml6.dll.1ECC0691_D2EB_4A33_9CBF_5487E5CB17DB" "$msxml_dst/System32/msxml6.dll"
    cp -f "$tmp_msxml/msxml6r.dll.1ECC0691_D2EB_4A33_9CBF_5487E5CB17DB" "$msxml_dst/System32/msxml6r.dll"
    cp -f "$tmp_msxml/msxml6.dll.86F857F6_A743_463D_B2FE_98CB5F727E09" "$msxml_dst/SysWOW64/msxml6.dll"
    cp -f "$tmp_msxml/msxml6r.dll.86F857F6_A743_463D_B2FE_98CB5F727E09" "$msxml_dst/SysWOW64/msxml6r.dll"
    rm -rf -- "$tmp_msxml"
    trap - EXIT
    echo "Extracted MSXML6 SP2 DLLs"
  fi
fi

# Extract Wine Gecko 2.47.4
gecko_dir="$OFFICE_CACHE_DIR/gecko/wine-gecko-2.47.4-x86_64"
if [[ ! -f "$gecko_dir/xul.dll" ]]; then
  tar -xf "$OFFICE_CACHE_DIR/downloads/wine-gecko-2.47.4-x86_64.tar.xz" -C "$OFFICE_CACHE_DIR/gecko"
  echo "Extracted Wine Gecko 2.47.4"
fi

# 2. Office Deployment Tool (setup.exe)
odt_setup="$OFFICE_CACHE_DIR/odt/setup.exe"
if [[ -n "$ODT_OVERRIDE" ]]; then
  [[ -f "$ODT_OVERRIDE" ]] || { echo "ODT file not found: $ODT_OVERRIDE" >&2; exit 1; }
  cp -f "$ODT_OVERRIDE" "$odt_setup"
  echo "Using provided ODT setup.exe: $ODT_OVERRIDE"
elif [[ ! -f "$odt_setup" ]]; then
  if [[ -f "$REPO_ROOT/.local/install.exe" ]]; then
    cp -f "$REPO_ROOT/.local/install.exe" "$odt_setup"
    echo "Reused local ODT setup.exe from .local/install.exe"
  else
    echo "Resolving latest official Office Deployment Tool URL..."
    odt_page=$(curl --proto '=https' -fsSL --retry 3 \
      'https://www.microsoft.com/en-us/download/details.aspx?id=49117' || true)
    odt_url=$(printf '%s' "$odt_page" \
      | grep -oE 'https://download\.microsoft\.com/download/[^"'"'"'<>[:space:]]*officedeploymenttool_[^"'"'"'<>[:space:]]*\.exe' \
      | head -n 1 || true)
    if [[ -z "$odt_url" ]]; then
      echo "Could not automatically locate Office Deployment Tool download URL." >&2
      echo "Please download it from https://www.microsoft.com/en-us/download/details.aspx?id=49117" >&2
      echo "extract setup.exe, and re-run with: $0 --odt /path/to/setup.exe" >&2
      exit 1
    fi
    odt_exe="$OFFICE_CACHE_DIR/downloads/officedeploymenttool.exe"
    curl --proto '=https' -fLsS --retry 3 "$odt_url" -o "$odt_exe.part"
    mv -f "$odt_exe.part" "$odt_exe"
    tmp_odt=$(mktemp -d "$OFFICE_CACHE_DIR/odt-extract.XXXXXX")
    trap 'rm -rf -- "$tmp_odt"' EXIT
    if cabextract -q -d "$tmp_odt" "$odt_exe" 2>/dev/null && [[ -f "$tmp_odt/setup.exe" ]]; then
      cp -f "$tmp_odt/setup.exe" "$odt_setup"
    else
      cp -f "$odt_exe" "$odt_setup"
    fi
    rm -rf -- "$tmp_odt"
    trap - EXIT
    echo "Downloaded and staged ODT setup.exe"
  fi
fi

# 3. Office Home 2024 Current-channel media (16.0.20625.20262, zh-CN, x64)
if [[ "$SKIP_OFFICE_MEDIA" -eq 0 ]]; then
  manifest="$REPO_ROOT/manifests/home-current.sha256"
  cdn="https://officecdn.microsoft.com/pr/492350f6-3a01-4f97-b9c0-c7c6ddf67d60/Office/Data"
  media_root="$OFFICE_CACHE_DIR/home-current/Office/Data"
  while read -r hash name; do
    [[ -z "$hash" || "$hash" == \#* ]] && continue
    dst="$media_root/$name"
    local_src="$REPO_ROOT/.local/home-current/Office/Data/$name"
    mkdir -p "$(dirname "$dst")"
    if [[ -f "$dst" ]] && verify_sha256 "$hash" "$dst" 2>/dev/null; then
      echo "Verified cache: $name"
      continue
    fi
    if reuse_if_valid "$hash" "$dst" "$local_src"; then
      echo "Reused local Office media: $name"
      continue
    fi
    echo "Downloading Office media: $name"
    for attempt in $(seq 1 40); do
      if curl --proto '=https' -fLsS -C - "$cdn/$name" -o "$dst.part"; then
        break
      fi
      sleep 2
    done
    verify_sha256 "$hash" "$dst.part" || {
      echo "SHA-256 verification failed for Office media: $name" >&2
      rm -f "$dst.part"
      exit 1
    }
    mv -f "$dst.part" "$dst"
  done < "$manifest"
  cp -f "$media_root/v64_16.0.20625.20262.cab" "$media_root/v64.cab"
  echo "OK: Office Home 2024 Current media verified in $OFFICE_CACHE_DIR/home-current"
fi

echo "All runtimes and media are ready in $OFFICE_CACHE_DIR"
