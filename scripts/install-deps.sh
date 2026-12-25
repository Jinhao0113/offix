#!/usr/bin/env bash
set -euo pipefail

CHECK_ONLY=0
if [[ "${1:-}" == "--check" ]]; then
  CHECK_ONLY=1
elif [[ $# -gt 0 ]]; then
  echo "Usage: $0 [--check]" >&2
  exit 2
fi

APT_PACKAGES=(
  # Core build & WoW64 Wine toolchain
  build-essential
  gcc-mingw-w64-x86-64-posix
  gcc-mingw-w64-i686-posix
  bison
  flex
  autoconf
  pkg-config
  gettext
  perl
  git
  curl
  ca-certificates

  # Mandatory & recommended Wine Unix development libraries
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

  # Runtime & native Linux desktop integration
  bubblewrap
  cabextract
  7zip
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
  libharfbuzz-subset0
  libharfbuzz-dev
)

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
  echo "Please install equivalent build and runtime packages manually:" >&2
  printf '  %s\n' "${APT_PACKAGES[@]}" >&2
  if [[ "$CHECK_ONLY" -eq 1 ]]; then
    exit 1
  fi
  echo "Continuing without automatic package installation." >&2
  exit 0
fi

# Fallback if 7zip package is unavailable in older Debian/Ubuntu releases.
if ! apt-cache show 7zip >/dev/null 2>&1 && apt-cache show p7zip-full >/dev/null 2>&1; then
  for i in "${!APT_PACKAGES[@]}"; do
    if [[ "${APT_PACKAGES[$i]}" == "7zip" ]]; then
      APT_PACKAGES[$i]="p7zip-full"
    fi
  done
fi

MISSING=()
for pkg in "${APT_PACKAGES[@]}"; do
  status=$(dpkg-query -W -f='${Status}' "$pkg" 2>/dev/null || true)
  if [[ "$status" != "install ok installed" ]]; then
    MISSING+=("$pkg")
  fi
done

if [[ "${#MISSING[@]}" -eq 0 ]]; then
  echo "All required build and runtime dependencies are installed."
  exit 0
fi

echo "Missing packages (${#MISSING[@]}):"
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
