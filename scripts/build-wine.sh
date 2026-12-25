#!/usr/bin/env bash
# Build full WoW64 Wine (i386 + x86_64) from the self-maintained wine/ submodule.
set -euo pipefail

REPO_ROOT="$(cd "$(dirname "$0")/.." && pwd)"
OFFICE_DATA_DIR="${OFFICE_DATA_DIR:-$HOME/.local/share/office-for-linux}"
WINE_SRC="$REPO_ROOT/wine"
WINE_BUILD="$REPO_ROOT/.local/wine-build"
WINE_INSTALL="$OFFICE_DATA_DIR/wine"
CLEAN=0
FORCE=0

while [[ $# -gt 0 ]]; do
  case "$1" in
    --data-dir)
      OFFICE_DATA_DIR="$2"
      WINE_INSTALL="$OFFICE_DATA_DIR/wine"
      shift 2
      ;;
    --install-dir)
      WINE_INSTALL="$2"
      shift 2
      ;;
    --build-dir)
      WINE_BUILD="$2"
      shift 2
      ;;
    --clean)
      CLEAN=1
      shift
      ;;
    --force)
      FORCE=1
      shift
      ;;
    *)
      echo "Usage: $0 [--data-dir PATH] [--install-dir PATH] [--build-dir PATH] [--clean] [--force]" >&2
      exit 2
      ;;
  esac
done

[[ -f "$WINE_SRC/configure" ]] || {
  echo "Wine source not found at $WINE_SRC. Run: git submodule update --init wine" >&2
  exit 1
}

WINE_REV="$(git -C "$WINE_SRC" rev-parse HEAD 2>/dev/null || echo unknown)"
STAMP_FILE="$WINE_INSTALL/.office-wine-rev"
if [[ "$FORCE" -eq 0 && "$CLEAN" -eq 0 && -x "$WINE_INSTALL/bin/wine" && -f "$STAMP_FILE" ]]; then
  if [[ "$(cat "$STAMP_FILE")" == "$WINE_REV" ]]; then
    echo "Custom Wine is already built at revision $WINE_REV ($WINE_INSTALL)"
    exit 0
  fi
fi

# Verify mandatory cross-compilers before configuring
for cc in x86_64-w64-mingw32-gcc i686-w64-mingw32-gcc; do
  if ! command -v "$cc" >/dev/null 2>&1; then
    echo "Missing required cross-compiler: $cc" >&2
    echo "Run ./scripts/install-deps.sh first." >&2
    exit 1
  fi
done

if [[ "$CLEAN" -eq 1 ]]; then
  rm -rf -- "$WINE_BUILD"
fi
mkdir -p "$WINE_BUILD" "$WINE_INSTALL"

# Provide a user-space fallback sysroot for libxkbregistry development headers/pc
# when libxkbregistry0 runtime is installed on Debian/Ubuntu but libxkbregistry-dev
# has not yet been installed via sudo apt-get.
EXTRA_PKG_CONFIG_PATH=""
EXTRA_CPPFLAGS=""
EXTRA_LDFLAGS=""
if ! pkg-config --exists xkbregistry 2>/dev/null; then
  SYSROOT="$WINE_BUILD/sysroot"
  if [[ ! -f "$SYSROOT/usr/include/xkbcommon/xkbregistry.h" ]] && command -v apt-get >/dev/null 2>&1 && command -v dpkg-deb >/dev/null 2>&1; then
    echo "Fetching libxkbregistry-dev headers into local build sysroot ($SYSROOT)..."
    mkdir -p "$SYSROOT/debs"
    (
      cd "$SYSROOT/debs"
      apt-get download libxkbregistry-dev >/dev/null
      for deb in libxkbregistry-dev_*.deb; do
        [[ -f "$deb" ]] && dpkg-deb -x "$deb" "$SYSROOT"
      done
    )
  fi
  if [[ -f "$SYSROOT/usr/include/xkbcommon/xkbregistry.h" ]]; then
    for pcdir in "$SYSROOT"/usr/lib/*/pkgconfig "$SYSROOT"/usr/share/pkgconfig; do
      if [[ -d "$pcdir" ]]; then
        sed -i "s|^prefix=/usr$|prefix=$SYSROOT/usr|" "$pcdir"/*.pc 2>/dev/null || true
        EXTRA_PKG_CONFIG_PATH="${EXTRA_PKG_CONFIG_PATH:+$EXTRA_PKG_CONFIG_PATH:}$pcdir"
      fi
    done
    EXTRA_CPPFLAGS="-I$SYSROOT/usr/include"
    for libdir in "$SYSROOT"/usr/lib/*; do
      if [[ -d "$libdir" && -L "$libdir/libxkbregistry.so" ]]; then
        sys_target="/usr/lib/$(basename "$libdir")/$(readlink "$libdir/libxkbregistry.so")"
        [[ -e "$sys_target" ]] && ln -sfn "$sys_target" "$libdir/libxkbregistry.so"
        EXTRA_LDFLAGS="${EXTRA_LDFLAGS:+$EXTRA_LDFLAGS }-L$libdir"
      fi
    done
  fi
fi

CONFIG_LOG="$WINE_BUILD/configure.log"
echo "Configuring WoW64 Wine (prefix: $WINE_INSTALL)..."
(
  cd "$WINE_BUILD"
  if [[ -n "$EXTRA_PKG_CONFIG_PATH" ]]; then
    export PKG_CONFIG_PATH="${EXTRA_PKG_CONFIG_PATH}${PKG_CONFIG_PATH:+:$PKG_CONFIG_PATH}"
  fi
  "$WINE_SRC/configure" \
    --prefix="$WINE_INSTALL" \
    --enable-archs=i386,x86_64 \
    ${EXTRA_CPPFLAGS:+CPPFLAGS="$EXTRA_CPPFLAGS"} \
    ${EXTRA_LDFLAGS:+LDFLAGS="$EXTRA_LDFLAGS"}
) 2>&1 | tee "$CONFIG_LOG"

# Fail fast if mandatory subsystems were disabled by configure
python3 - "$CONFIG_LOG" <<'PY'
import sys
from pathlib import Path

log = Path(sys.argv[1]).read_text(encoding="utf-8", errors="replace")
checks = [
    ("libgnutls", "libgnutls28-dev"),
    ("libfreetype", "libfreetype-dev"),
    ("fontconfig", "libfontconfig-dev"),
    ("wayland-client", "libwayland-dev"),
    ("wayland-scanner", "libwayland-bin"),
    ("libxkbcommon", "libxkbcommon-dev"),
    ("libxkbregistry", "libxkbregistry-dev"),
    ("X11", "libx11-dev"),
    ("Xrender", "libxrender-dev"),
    ("Xrandr", "libxrandr-dev"),
    ("Xcursor", "libxcursor-dev"),
    ("XInput", "libxi-dev"),
    ("libvulkan", "libvulkan-dev"),
    ("OpenGL", "libgl-dev"),
]
missing = []
for line in log.splitlines():
    low = line.lower()
    if "not found" in low and "won't be" in low:
        for needle, pkg in checks:
            if needle.lower() in low:
                missing.append((line.strip(), pkg))
if missing:
    print("ERROR: Mandatory Wine build dependencies were missing during configure:", file=sys.stderr)
    for line, pkg in missing:
        print(f"  {line}  (install {pkg})", file=sys.stderr)
    raise SystemExit(1)
print("Verified mandatory Wine configure features (including Wayland driver) are enabled.")
PY

JOBS="$(nproc 2>/dev/null || echo 4)"
echo "Building Wine with -j$JOBS..."
make -C "$WINE_BUILD" -j"$JOBS"
echo "Installing Wine to $WINE_INSTALL..."
make -C "$WINE_BUILD" install

echo "$WINE_REV" > "$STAMP_FILE"

# Post-build PE verification
echo "Verifying built PE resources and exports..."
python3 - "$WINE_INSTALL" <<'PY'
import struct, sys
from pathlib import Path

root = Path(sys.argv[1])
x64 = root / "lib/wine/x86_64-windows"
x86 = root / "lib/wine/i386-windows"

def parse_pe(path: Path):
    data = path.read_bytes()
    e_lfanew = struct.unpack_from("<I", data, 0x3c)[0]
    n_sec = struct.unpack_from("<H", data, e_lfanew + 6)[0]
    opt_sz = struct.unpack_from("<H", data, e_lfanew + 20)[0]
    magic = struct.unpack_from("<H", data, e_lfanew + 24)[0]
    dd_off = e_lfanew + 24 + (112 if magic == 0x20b else 96)
    exp_rva, _ = struct.unpack_from("<II", data, dd_off)
    rsrc_rva, _ = struct.unpack_from("<II", data, dd_off + 16)
    secs = [struct.unpack_from("<4I", data, e_lfanew + 24 + opt_sz + i * 40 + 8) for i in range(n_sec)]
    def rva_to_off(rva):
        for vsz, va, rsz, roff in secs:
            if va <= rva < va + max(vsz, rsz):
                return roff + (rva - va)
        raise SystemExit(f"{path}: unmapped RVA {rva:#x}")
    return data, exp_rva, rsrc_rva, rva_to_off

def list_exports(path: Path):
    data, exp_rva, _, rva_to_off = parse_pe(path)
    if not exp_rva:
        return set()
    off = rva_to_off(exp_rva)
    n_names = struct.unpack_from("<I", data, off + 24)[0]
    addr_names = rva_to_off(struct.unpack_from("<I", data, off + 32)[0])
    names = set()
    for i in range(n_names):
        nrva = struct.unpack_from("<I", data, addr_names + i * 4)[0]
        noff = rva_to_off(nrva)
        end = data.index(0, noff)
        names.add(data[noff:end].decode("ascii", errors="replace"))
    return names

def list_wine_registry_resources(path: Path):
    data, _, rsrc_rva, rva_to_off = parse_pe(path)
    if not rsrc_rva:
        return set()
    base = rva_to_off(rsrc_rva)
    def read_dir(off):
        _, _, _, _, n_named, n_id = struct.unpack_from("<IIHHHH", data, base + off)
        out = []
        for i in range(n_named + n_id):
            noid, dord = struct.unpack_from("<II", data, base + off + 16 + i * 8)
            if noid & 0x80000000:
                soff = base + (noid & 0x7fffffff)
                slen = struct.unpack_from("<H", data, soff)[0]
                name = data[soff+2:soff+2+slen*2].decode("utf-16le")
            else:
                name = noid
            out.append((name, dord))
        return out
    out = set()
    for tname, tval in read_dir(0):
        if tname == "WINE_REGISTRY" and (tval & 0x80000000):
            for rname, _ in read_dir(tval & 0x7fffffff):
                out.add(rname)
    return out

def has_version_info(path: Path, expected_ver: str | None = None):
    data = path.read_bytes()
    has_sig = b"V\x00S\x00_\x00V\x00E\x00R\x00S\x00I\x00O\x00N\x00_\x00I\x00N\x00F\x00O" in data and b"\xbd\x04\xef\xfe" in data
    if not has_sig:
        return False
    if expected_ver:
        return expected_ver.encode("utf-16le") in data
    return True

for dll in ("kernelbase.dll", "kernel32.dll", "msctf.dll", "comdlg32.dll", "dwmapi.dll", "efswrt.dll", "sppc.dll", "user32.dll", "combase.dll", "winewayland.drv"):
    assert (x64 / dll).is_file(), f"Missing {x64 / dll}"

assert (x86 / "efswrt.dll").is_file(), f"Missing {x86 / 'efswrt.dll'}"
assert (x86 / "sppc.dll").is_file(), f"Missing {x86 / 'sppc.dll'}"
assert (x86 / "winewayland.drv").is_file(), f"Missing {x86 / 'winewayland.drv'}"
assert (root / "lib/wine/x86_64-unix/winewayland.so").is_file(), f"Missing {root / 'lib/wine/x86_64-unix/winewayland.so'}"

kb_rgs = list_wine_registry_resources(x64 / "kernelbase.dll")
assert 1 in kb_rgs, f"kernelbase.dll missing WINE_REGISTRY id 1: {kb_rgs}"
assert has_version_info(x64 / "kernelbase.dll", "10.0.19045.5796"), "kernelbase.dll missing VS_VERSION_INFO 10.0.19045.5796"
assert has_version_info(x64 / "kernel32.dll", "10.0.19045.5796"), "kernel32.dll missing VS_VERSION_INFO 10.0.19045.5796"
assert has_version_info(x64 / "msctf.dll"), "msctf.dll missing VS_VERSION_INFO"
assert "MSCTF_CLASSES_R_RES" in list_wine_registry_resources(x64 / "msctf.dll"), "msctf.dll missing MSCTF_CLASSES_R_RES"
assert has_version_info(x64 / "comdlg32.dll"), "comdlg32.dll missing VS_VERSION_INFO"
assert "COMDLG32_CLASSES_R_RES" in list_wine_registry_resources(x64 / "comdlg32.dll"), "comdlg32.dll missing COMDLG32_CLASSES_R_RES"
assert has_version_info(x64 / "dwmapi.dll"), "dwmapi.dll missing VS_VERSION_INFO"

u32_exp = list_exports(x64 / "user32.dll")
for sym in ("CalculatePopupWindowPosition", "InheritWindowMonitor"):
    assert sym in u32_exp, f"user32.dll missing export {sym}"

print("PASS: All custom Wine PE resources and exports verified.")
PY

echo "Done: $WINE_INSTALL/bin/wine ($("$WINE_INSTALL/bin/wine" --version))"
