#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "$(readlink -f "$0")")" && pwd)"
REPO_ROOT="$(cd "$SCRIPT_DIR/../.." && pwd)"
umask 077

# shellcheck disable=SC1091
source "$REPO_ROOT/runtime/sandbox.sh"

suites="all"
keep_prefix=0
custom_debug="err+all,fixme+ole,fixme+rpc,fixme+vbscript,fixme+scrrun,fixme+msxml,fixme+efswrt,fixme+dcomp"

while [[ $# -gt 0 ]]; do
  case "$1" in
    --suites)
      suites="${2:?missing value for --suites}"
      shift 2
      ;;
    --keep-prefix)
      keep_prefix=1
      shift
      ;;
    --debug)
      custom_debug="${2:?missing value for --debug}"
      shift 2
      ;;
    -h|--help)
      cat <<'EOF'
Usage: run-stress.sh [--suites <comma-list|all>] [--keep-prefix] [--debug <WINEDEBUG>]

Suites:
  preflight, excel_heavy, word_heavy, ppt_heavy, cross_app_com, vbe_userform_gui, security_and_endurance
EOF
      exit 0
      ;;
    *)
      echo "Unknown option: $1" >&2
      exit 2
      ;;
  esac
done

profile_prefix="$office_data_dir/profile/prefix"
if [[ ! -d "$profile_prefix" ]]; then
  echo "Error: Office profile prefix not found at $profile_prefix" >&2
  exit 1
fi

timestamp="$(date +%Y%m%d-%H%M%S)"
run_dir="$REPO_ROOT/.local/macro-stress-run/$timestamp"
mkdir -p "$run_dir"
echo "Run directory: $run_dir"
echo "Suites: $suites"
echo "WINEDEBUG: $custom_debug"

cleanup() {
  if [[ "$keep_prefix" -eq 0 && -d "$run_dir/prefix" ]]; then
    echo "Cleaning up temporary cloned prefix: $run_dir/prefix"
    rm -rf -- "$run_dir/prefix"
  fi
}
trap cleanup EXIT

echo "Cloning Office 2024 profile prefix (reflink if supported)..."
cp -a --reflink=auto "$profile_prefix" "$run_dir/prefix"

gecko_dir="$cache_dir/gecko/wine-gecko-2.47.4-x86_64"
if [[ ! -d "$gecko_dir" && -d "$REPO_ROOT/.local/home-deps/wine-gecko-2.47.4-x86_64" ]]; then
  gecko_dir="$REPO_ROOT/.local/home-deps/wine-gecko-2.47.4-x86_64"
fi

debug="$custom_debug"
display+=(-n "$((1000 + RANDOM))")
options+=(
  --share-net
  --setenv OFFICE_DPI 96
  --setenv OFFICE_INTERACTIVE_GRAPHICS 1
  --setenv STRESS_SUITES "$suites"
)
if [[ -d "$gecko_dir" ]]; then
  options+=(--ro-bind "$gecko_dir" /gecko)
fi
post_options+=(--ro-bind "$SCRIPT_DIR" /stress)

# Keep exit code from orchestrator so we can still inspect results even when suites fail
set +e
office_sandbox "$run_dir" /usr/bin/python3 -u /stress/orchestrator.py
rc=$?
set -e

echo "Stress suite finished with exit code: $rc"
echo "Results saved under: $run_dir"
exit "$rc"
