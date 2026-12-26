#!/usr/bin/env bash
# Prepare the Office Home 2024 Current Wine prefix (migrate existing profile or fresh offline install).
set -euo pipefail

REPO_ROOT="$(cd "$(dirname "$0")/.." && pwd)"
OFFICE_DATA_DIR="${OFFICE_DATA_DIR:-$HOME/.local/share/office-for-linux}"
FRESH=0

while [[ $# -gt 0 ]]; do
  case "$1" in
    --data-dir)
      OFFICE_DATA_DIR="$2"
      shift 2
      ;;
    --fresh)
      FRESH=1
      shift
      ;;
    *)
      echo "Usage: $0 [--data-dir PATH] [--fresh]" >&2
      exit 2
      ;;
  esac
done

umask 077
export OFFICE_DATA_DIR
# shellcheck disable=SC1091
source "$REPO_ROOT/runtime/sandbox.sh"

[[ -x "$wine_install/bin/wine" ]] || {
  echo "Custom Wine not found at $wine_install. Run ./scripts/build-wine.sh first." >&2
  exit 1
}

base_dir="$office_data_dir/base"
profile_dir="$office_data_dir/profile"
legacy_profile="$REPO_ROOT/.local/home2024"
legacy_base="$REPO_ROOT/.local/home2024-ready"
mkdir -p "$office_data_dir"

refresh_prefix_with_custom_wine() {
  local target_dir=$1
  # Remove obsolete helper DLL from pre-branch builds if present.
  rm -f "$target_dir/prefix/drive_c/windows/system32/officecompat.dll"
  # Run wineboot -u once under the self-maintained Wine build so built-in PE stubs
  # in system32/syswow64 update cleanly without touching user.reg or Office sign-in state.
  echo "Updating prefix built-ins with custom Wine in $target_dir..."
  options=(--ro-bind "$cache_dir/gecko/wine-gecko-2.47.4-x86_64" /gecko)
  office_sandbox "$target_dir" --raw bash -eu -c '
    trap "wineserver -k || true" EXIT
    wineboot -u >>service.log 2>&1
    wineserver -w
  '
}

if [[ "$FRESH" -eq 0 && -d "$profile_dir/prefix/drive_c/Program Files/Microsoft Office/root/Office16" ]]; then
  echo "Office Home 2024 profile already exists at $profile_dir"
  exit 0
fi

# Non-destructive migration of existing signed-in user profile if available.
if [[ "$FRESH" -eq 0 && ! -d "$profile_dir/prefix" && -d "$legacy_profile/prefix/drive_c/Program Files/Microsoft Office/root/Office16" ]]; then
  echo "Migrating existing Office Home 2024 profile from $legacy_profile (non-destructive copy)..."
  stage=$(mktemp -d "$office_data_dir/profile-migrate.XXXXXX")
  trap 'rm -rf -- "$stage"' EXIT
  cp -a --reflink=auto "$legacy_profile/prefix" "$stage/prefix"
  rm -f "$stage/prefix/drive_c/windows/system32/officecompat.dll"
  mv -T "$stage" "$profile_dir"
  trap - EXIT
  if [[ -d "$cache_dir/gecko/wine-gecko-2.47.4-x86_64" ]]; then
    refresh_prefix_with_custom_wine "$profile_dir"
  fi
  echo "Migrated signed-in profile to $profile_dir (original $legacy_profile left untouched)."
  exit 0
fi

# Reuse existing ready base prefix if present and not forcing --fresh.
if [[ "$FRESH" -eq 0 && ! -d "$base_dir/prefix" && -d "$legacy_base/prefix/drive_c/Program Files/Microsoft Office/root/Office16" ]]; then
  echo "Migrating ready base prefix from $legacy_base (non-destructive copy)..."
  stage=$(mktemp -d "$office_data_dir/base-migrate.XXXXXX")
  trap 'rm -rf -- "$stage"' EXIT
  cp -a --reflink=auto "$legacy_base/prefix" "$stage/prefix"
  rm -f "$stage/prefix/drive_c/windows/system32/officecompat.dll"
  mv -T "$stage" "$base_dir"
  trap - EXIT
fi

if [[ "$FRESH" -eq 1 || ! -d "$base_dir/prefix/drive_c/Program Files/Microsoft Office/root/Office16" ]]; then
  for req in \
    "$cache_dir/msxml6/System32/msxml6.dll" \
    "$cache_dir/msxml6/SysWOW64/msxml6.dll" \
    "$cache_dir/gecko/wine-gecko-2.47.4-x86_64/xul.dll" \
    "$cache_dir/downloads/MicrosoftEdgeWebView2RuntimeInstallerX64.exe" \
    "$cache_dir/odt/setup.exe" \
    "$cache_dir/home-current/Office/Data/v64.cab"; do
    [[ -f "$req" ]] || {
      echo "Missing cached media/runtime: $req — run ./scripts/fetch-media.sh first." >&2
      exit 1
    }
  done

  stage=$(mktemp -d "$office_data_dir/base-setup.XXXXXX")
  trap 'rm -rf -- "$stage"' EXIT
  echo "Installing Office Home 2024 Current (offline ODT) into $stage..."
  options=(
    --ro-bind "$cache_dir/msxml6" /xml
    --ro-bind "$cache_dir/home-current" /media
    --ro-bind "$cache_dir/odt/setup.exe" /test/setup.exe
    --ro-bind "$runtime_dir/odt/home-current.xml" /test/test.xml
  )
  debug='err+all'
  office_sandbox "$stage" --raw bash -eu -c '
    exec > /work/install.log 2>&1
    trap "wineserver -k || true" EXIT
    wine --version
    wineboot -i
    wineserver -w
    for dir in System32 SysWOW64; do
      cp -r --remove-destination "/xml/$dir/." "$WINEPREFIX/drive_c/windows/${dir,,}/"
    done
    ln -sfn /media "$WINEPREFIX/dosdevices/d:"
    ln -sfn /test "$WINEPREFIX/dosdevices/e:"
    wine reg add "HKCU\\Software\\Wine\\AppDefaults\\OfficeClickToRun.exe\\DllOverrides" /v appxdeploymentclient /t REG_SZ /d "" /f
    timeout -k 5 600 wine "E:\\setup.exe" /configure "E:\\test.xml"
    timeout -k 5 30 wineboot -s || true
    wineserver -k || true
    wineserver -w
  '

  # Configure ClickToRunSvc for manual start so SamSs starts first on every launch
  sed -i '/^\[System\\\\ControlSet001\\\\Services\\\\ClickToRunSvc\]/,/^$/s/^"Start"=dword:00000002$/"Start"=dword:00000003/' "$stage/prefix/system.reg"
  if ! sed -n '/^\[System\\\\ControlSet001\\\\Services\\\\ClickToRunSvc\]/,/^$/p' "$stage/prefix/system.reg" | grep -Fx '"Start"=dword:00000003' >/dev/null; then
    echo "ERROR: ClickToRunSvc was not configured for manual start" >&2
    exit 1
  fi

  echo "Configuring Gecko, Edge WebView2 159, OneAuth, and Office graphics..."
  options=(
    --share-net
    --ro-bind "$cache_dir/gecko/wine-gecko-2.47.4-x86_64" /gecko
    --ro-bind "$cache_dir/downloads/MicrosoftEdgeWebView2RuntimeInstallerX64.exe" /webview.exe
  )
  debug='err+all,+slc,+eventlog,fixme+efswrt'
  office_sandbox "$stage" bash /runtime/home-config.sh >"$stage/config.log" 2>&1 || {
    tail -n 30 "$stage/config.log" >&2
    exit 1
  }

  rm -rf -- "$base_dir"
  mv -T "$stage" "$base_dir"
  trap - EXIT
  echo "Ready base prefix created at $base_dir"
fi

if [[ "$FRESH" -eq 1 || ! -d "$profile_dir/prefix" ]]; then
  stage=$(mktemp -d "$office_data_dir/profile-init.XXXXXX")
  trap 'rm -rf -- "$stage"' EXIT
  cp -a --reflink=auto "$base_dir/prefix" "$stage/prefix"
  rm -rf -- "$profile_dir"
  mv -T "$stage" "$profile_dir"
  trap - EXIT
  echo "Interactive user profile initialized at $profile_dir"
fi
