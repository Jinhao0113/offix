#!/usr/bin/env bash
set -euo pipefail

CHECK_ONLY=0
RUNTIME_ONLY=0
while [[ $# -gt 0 ]]; do
  case "$1" in
    --check)
      CHECK_ONLY=1
      shift
      ;;
    --runtime-only)
      RUNTIME_ONLY=1
      shift
      ;;
    *)
      echo "Usage: $0 [--runtime-only] [--check]" >&2
      exit 2
      ;;
  esac
done

RUNTIME_PACKAGES=(
  # Runtime tools & shared libraries for prebuilt offix-wine
  curl
  ca-certificates
  xz-utils
  "libgnutls30t64|libgnutls30"
  libfreetype6
  libfontconfig1
  libx11-6
  libxext6
  libxrender1
  libxrandr2
  libxcursor1
  libxi6
  libxcomposite1
  libxfixes3
  libxinerama1
  libxxf86vm1
  libxkbcommon0
  libxkbregistry0
  libvulkan1
  libgl1
  libegl1
  libwayland-client0
  libwayland-egl1
  libpulse0
  "libasound2t64|libasound2"
  "libcups2t64|libcups2"
  libkrb5-3
  libgssapi-krb5-2
  libdbus-1-3
  libudev1
  libusb-1.0-0
  "libpcap0.8t64|libpcap0.8"
  libgstreamer1.0-0
  libgstreamer-plugins-base1.0-0
  libharfbuzz0b
  libharfbuzz-subset0

  # Office setup & native Linux desktop integration
  bubblewrap
  cabextract
  "7zip|p7zip-full"
  imagemagick
  python3
  python3-gi
  gir1.2-glib-2.0
  xdg-utils
  desktop-file-utils
  shared-mime-info
  libnotify-bin
  x11-utils
  x11-xserver-utils
  xvfb
  fonts-noto-cjk
)

BUILD_PACKAGES=(
  # Core build & WoW64 Wine toolchain
  build-essential
  gcc-mingw-w64-x86-64-posix
  gcc-mingw-w64-i686-posix
  g++-mingw-w64-x86-64-posix
  g++-mingw-w64-i686-posix
  bison
  flex
  autoconf
  pkg-config
  gettext
  perl
  git

  # Wine Unix development libraries
  libgnutls28-dev
  libfreetype-dev
  libfontconfig-dev
  libx11-dev
  libxext-dev
  libxrender-dev
  libxrandr-dev
  libxcursor-dev
  libxi-dev
  libxcomposite-dev
  libxfixes-dev
  libxinerama-dev
  libxxf86vm-dev
  libxkbcommon-dev
  libxkbregistry-dev
  libvulkan-dev
  libgl-dev
  libegl-dev
  libwayland-dev
  libwayland-bin
  wayland-protocols
  libpulse-dev
  libasound2-dev
  libcups2-dev
  libkrb5-dev
  libdbus-1-dev
  libudev-dev
  libusb-1.0-0-dev
  libpcap-dev
  libunwind-dev
  libgstreamer1.0-dev
  libgstreamer-plugins-base1.0-dev
  libharfbuzz-dev
)

if [[ "$RUNTIME_ONLY" -eq 1 ]]; then
  APT_PACKAGES=("${RUNTIME_PACKAGES[@]}")
  DEP_LABEL="runtime"
else
  APT_PACKAGES=("${RUNTIME_PACKAGES[@]}" "${BUILD_PACKAGES[@]}")
  DEP_LABEL="build and runtime"
fi

is_debian_like() {
  [[ -r /etc/os-release ]] || return 1
  local id="" id_like=""
  # shellcheck disable=SC1091
  source /etc/os-release
  id="${ID:-}"
  id_like="${ID_LIKE:-}"
  [[ "$id" == "ubuntu" || "$id" == "debian" || "$id_like" == *ubuntu* || "$id_like" == *debian* ]]
}

if ! is_debian_like; then
  echo "Detected non-Debian/Ubuntu distribution." >&2
  echo "Please install equivalent $DEP_LABEL packages manually:" >&2
  printf '  %s\n' "${APT_PACKAGES[@]}" >&2
  if [[ "$CHECK_ONLY" -eq 1 ]]; then
    exit 1
  fi
  echo "Continuing without automatic package installation." >&2
  exit 0
fi

is_pkg_installed() {
  local pkg=$1
  dpkg-query -W -f='${Status}\n' "$pkg" 2>/dev/null | grep -Fxq "install ok installed"
}

resolve_missing_pkg() {
  local spec=$1 alt
  IFS='|' read -r -a alts <<< "$spec"
  for alt in "${alts[@]}"; do
    if is_pkg_installed "$alt"; then
      return 1
    fi
  done
  for alt in "${alts[@]}"; do
    if apt-cache show "$alt" >/dev/null 2>&1; then
      echo "$alt"
      return 0
    fi
  done
  echo "${alts[0]}"
  return 0
}

MISSING=()
for spec in "${APT_PACKAGES[@]}"; do
  if pkg="$(resolve_missing_pkg "$spec")"; then
    MISSING+=("$pkg")
  fi
done

if [[ "${#MISSING[@]}" -eq 0 ]]; then
  echo "All required $DEP_LABEL dependencies are installed."
  exit 0
fi

echo "Missing $DEP_LABEL packages (${#MISSING[@]}):"
printf '  %s\n' "${MISSING[@]}"

if [[ "$CHECK_ONLY" -eq 1 ]]; then
  exit 1
fi

if [[ "${EUID}" -eq 0 ]]; then
  apt-get update
  apt-get install -y --no-install-recommends "${MISSING[@]}"
else
  sudo apt-get update
  sudo apt-get install -y --no-install-recommends "${MISSING[@]}"
fi
