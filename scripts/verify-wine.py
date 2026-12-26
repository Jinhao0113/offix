#!/usr/bin/env python3
"""Verify required PE resources, exports, and Wayland driver files in an offix-wine install."""
import struct
import sys
from pathlib import Path


def parse_pe(path: Path):
    data = path.read_bytes()
    e_lfanew = struct.unpack_from("<I", data, 0x3c)[0]
    n_sec = struct.unpack_from("<H", data, e_lfanew + 6)[0]
    opt_sz = struct.unpack_from("<H", data, e_lfanew + 20)[0]
    magic = struct.unpack_from("<H", data, e_lfanew + 24)[0]
    dd_off = e_lfanew + 24 + (112 if magic == 0x20b else 96)
    exp_rva, _ = struct.unpack_from("<II", data, dd_off)
    rsrc_rva, _ = struct.unpack_from("<II", data, dd_off + 16)
    secs = [
        struct.unpack_from("<4I", data, e_lfanew + 24 + opt_sz + i * 40 + 8)
        for i in range(n_sec)
    ]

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
                name = data[soff + 2 : soff + 2 + slen * 2].decode("utf-16le")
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
    has_sig = (
        b"V\x00S\x00_\x00V\x00E\x00R\x00S\x00I\x00O\x00N\x00_\x00I\x00N\x00F\x00O" in data
        and b"\xbd\x04\xef\xfe" in data
    )
    if not has_sig:
        return False
    if expected_ver:
        return expected_ver.encode("utf-16le") in data
    return True


def main():
    if len(sys.argv) != 2:
        raise SystemExit(f"Usage: {sys.argv[0]} <wine_install_dir>")

    root = Path(sys.argv[1])
    x64 = root / "lib/wine/x86_64-windows"
    x86 = root / "lib/wine/i386-windows"

    for dll in (
        "kernelbase.dll",
        "kernel32.dll",
        "msctf.dll",
        "comdlg32.dll",
        "dwmapi.dll",
        "efswrt.dll",
        "sppc.dll",
        "user32.dll",
        "combase.dll",
        "winewayland.drv",
    ):
        assert (x64 / dll).is_file(), f"Missing {x64 / dll}"

    assert (x86 / "efswrt.dll").is_file(), f"Missing {x86 / 'efswrt.dll'}"
    assert (x86 / "sppc.dll").is_file(), f"Missing {x86 / 'sppc.dll'}"
    assert (x86 / "winewayland.drv").is_file(), f"Missing {x86 / 'winewayland.drv'}"
    assert (root / "lib/wine/x86_64-unix/winewayland.so").is_file(), (
        f"Missing {root / 'lib/wine/x86_64-unix/winewayland.so'}"
    )

    kb_rgs = list_wine_registry_resources(x64 / "kernelbase.dll")
    assert 1 in kb_rgs, f"kernelbase.dll missing WINE_REGISTRY id 1: {kb_rgs}"
    assert has_version_info(x64 / "kernelbase.dll", "10.0.19045.5796"), (
        "kernelbase.dll missing VS_VERSION_INFO 10.0.19045.5796"
    )
    assert has_version_info(x64 / "kernel32.dll", "10.0.19045.5796"), (
        "kernel32.dll missing VS_VERSION_INFO 10.0.19045.5796"
    )
    assert has_version_info(x64 / "msctf.dll"), "msctf.dll missing VS_VERSION_INFO"
    assert "MSCTF_CLASSES_R_RES" in list_wine_registry_resources(x64 / "msctf.dll"), (
        "msctf.dll missing MSCTF_CLASSES_R_RES"
    )
    assert has_version_info(x64 / "comdlg32.dll"), "comdlg32.dll missing VS_VERSION_INFO"
    assert "COMDLG32_CLASSES_R_RES" in list_wine_registry_resources(x64 / "comdlg32.dll"), (
        "comdlg32.dll missing COMDLG32_CLASSES_R_RES"
    )
    assert has_version_info(x64 / "dwmapi.dll"), "dwmapi.dll missing VS_VERSION_INFO"

    u32_exp = list_exports(x64 / "user32.dll")
    for sym in ("CalculatePopupWindowPosition", "InheritWindowMonitor"):
        assert sym in u32_exp, f"user32.dll missing export {sym}"

    print("PASS: All custom Wine PE resources and exports verified.")


if __name__ == "__main__":
    main()
