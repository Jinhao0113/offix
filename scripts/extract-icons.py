#!/usr/bin/env python3
"""Extract official Office 2024 app and document icons into the user hicolor theme.

Icons are read directly from the user's installed Office 2024 prefix and are never
committed to git.
"""

from __future__ import annotations

import argparse
import os
import shutil
import struct
import subprocess
import tempfile
from pathlib import Path

SIZES = (16, 24, 32, 48, 64, 96, 128, 256)

# (icon_name, category, source_exe, 0-based RT_GROUP_ICON index)
ICON_SPECS = [
    # Application icons
    ("office-for-linux-word", "apps", "WINWORD.EXE", 0),
    ("office-for-linux-excel", "apps", "EXCEL.EXE", 0),
    ("office-for-linux-powerpoint", "apps", "POWERPNT.EXE", 0),
    # Document icons (indices verified from Office 2024 DefaultIcon registry keys)
    ("office-for-linux-docx", "mimetypes", "WORDICON.EXE", 13),
    ("office-for-linux-doc", "mimetypes", "WORDICON.EXE", 1),
    ("office-for-linux-docm", "mimetypes", "WORDICON.EXE", 15),
    ("office-for-linux-dotx", "mimetypes", "WORDICON.EXE", 14),
    ("office-for-linux-xlsx", "mimetypes", "XLICONS.EXE", 1),
    ("office-for-linux-xls", "mimetypes", "XLICONS.EXE", 28),
    ("office-for-linux-xlsm", "mimetypes", "XLICONS.EXE", 30),
    ("office-for-linux-xlsb", "mimetypes", "XLICONS.EXE", 27),
    ("office-for-linux-xltx", "mimetypes", "XLICONS.EXE", 4),
    ("office-for-linux-pptx", "mimetypes", "PPTICO.EXE", 10),
    ("office-for-linux-ppt", "mimetypes", "PPTICO.EXE", 17),
    ("office-for-linux-pptm", "mimetypes", "PPTICO.EXE", 19),
    ("office-for-linux-ppsx", "mimetypes", "PPTICO.EXE", 12),
    ("office-for-linux-potx", "mimetypes", "PPTICO.EXE", 11),
]


class PeIconExtractor:
    def __init__(self, path: Path) -> None:
        self.path = path
        self.data = path.read_bytes()
        e_lfanew = struct.unpack_from("<I", self.data, 0x3C)[0]
        n_sec = struct.unpack_from("<H", self.data, e_lfanew + 6)[0]
        opt_sz = struct.unpack_from("<H", self.data, e_lfanew + 20)[0]
        magic = struct.unpack_from("<H", self.data, e_lfanew + 24)[0]
        dd_off = e_lfanew + 24 + (112 if magic == 0x20B else 96)
        rsrc_rva, _ = struct.unpack_from("<II", self.data, dd_off + 16)
        if not rsrc_rva:
            raise ValueError(f"No resource table in {path}")
        self.secs = [
            struct.unpack_from("<4I", self.data, e_lfanew + 24 + opt_sz + i * 40 + 8)
            for i in range(n_sec)
        ]
        self.base = self._rva_to_off(rsrc_rva)
        self.rt_icon: dict[int, bytes] = {}
        self.rt_groups: list[tuple[int | str, bytes]] = []
        self._load_resources()

    def _rva_to_off(self, rva: int) -> int:
        for vsz, va, rsz, roff in self.secs:
            if va <= rva < va + max(vsz, rsz):
                return roff + (rva - va)
        raise ValueError(f"Unmapped RVA {rva:#x} in {self.path}")

    def _read_dir(self, off: int) -> list[tuple[int | str, int]]:
        _, _, _, _, n_named, n_id = struct.unpack_from("<IIHHHH", self.data, self.base + off)
        out: list[tuple[int | str, int]] = []
        for i in range(n_named + n_id):
            noid, dord = struct.unpack_from("<II", self.data, self.base + off + 16 + i * 8)
            if noid & 0x80000000:
                soff = self.base + (noid & 0x7FFFFFFF)
                slen = struct.unpack_from("<H", self.data, soff)[0]
                name: int | str = self.data[soff + 2 : soff + 2 + slen * 2].decode("utf-16le")
            else:
                name = noid
            out.append((name, dord))
        return out

    def _read_leaf(self, entry_off: int) -> bytes:
        data_rva, sz, _, _ = struct.unpack_from("<IIII", self.data, self.base + entry_off)
        roff = self._rva_to_off(data_rva)
        return self.data[roff : roff + sz]

    def _load_resources(self) -> None:
        for tname, tval in self._read_dir(0):
            if not (tval & 0x80000000):
                continue
            if tname == 3:  # RT_ICON
                for rname, rval in self._read_dir(tval & 0x7FFFFFFF):
                    if isinstance(rname, int) and (rval & 0x80000000):
                        langs = self._read_dir(rval & 0x7FFFFFFF)
                        if langs:
                            self.rt_icon[rname] = self._read_leaf(langs[0][1])
            elif tname == 14:  # RT_GROUP_ICON
                for rname, rval in self._read_dir(tval & 0x7FFFFFFF):
                    if rval & 0x80000000:
                        langs = self._read_dir(rval & 0x7FFFFFFF)
                        if langs:
                            self.rt_groups.append((rname, self._read_leaf(langs[0][1])))

    def extract_frames(self, group_index: int) -> dict[int, tuple[int, bytes, tuple[int, int, int, int, int, int]]]:
        """Return best frame per pixel width: width -> (bpp, payload, ico_entry_meta)."""
        if group_index < 0 or group_index >= len(self.rt_groups):
            raise IndexError(f"Group index {group_index} out of range for {self.path} ({len(self.rt_groups)} groups)")
        _, raw = self.rt_groups[group_index]
        _, rtype, count = struct.unpack_from("<HHH", raw, 0)
        if rtype != 1:
            raise ValueError(f"Unexpected icon resource type {rtype} in {self.path}")
        best: dict[int, tuple[int, bytes, tuple[int, int, int, int, int, int]]] = {}
        for j in range(count):
            w, h, colors, resv, planes, bpp, _, nid = struct.unpack_from("<BBBBHHIH", raw, 6 + j * 14)
            payload = self.rt_icon.get(nid)
            if not payload:
                continue
            width = w or 256
            prev = best.get(width)
            is_png = payload.startswith(b"\x89PNG\r\n\x1a\n")
            score = (1 if is_png else 0, bpp or 0, len(payload))
            if prev is None:
                best[width] = (score[0] * 10000000 + score[1] * 100000 + score[2], payload, (w, h, colors, resv, planes, bpp))
            else:
                if score[0] * 10000000 + score[1] * 100000 + score[2] > prev[0]:
                    best[width] = (score[0] * 10000000 + score[1] * 100000 + score[2], payload, (w, h, colors, resv, planes, bpp))
        return best


def convert_to_png(payload: bytes, meta: tuple[int, int, int, int, int, int], out_path: Path, target_size: int, tmp_dir: Path) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    is_png = payload.startswith(b"\x89PNG\r\n\x1a\n")
    convert_bin = shutil.which("convert") or shutil.which("magick")
    if is_png:
        src = tmp_dir / "src.png"
        src.write_bytes(payload)
        if convert_bin:
            cmd = [convert_bin, str(src), "-background", "none", "-resize", f"{target_size}x{target_size}", f"PNG32:{out_path}"]
            subprocess.run(cmd, check=True)
        else:
            out_path.write_bytes(payload)
        return

    if not convert_bin:
        raise RuntimeError("ImageMagick (convert/magick) is required to decode DIB icons")
    w, h, colors, resv, planes, bpp = meta
    ico = tmp_dir / "src.ico"
    header = struct.pack("<HHH", 0, 1, 1)
    entry = struct.pack("<BBBBHHII", w, h, colors, resv, planes, bpp, len(payload), 22)
    ico.write_bytes(header + entry + payload)
    cmd = [convert_bin, str(ico), "-background", "none", "-resize", f"{target_size}x{target_size}", f"PNG32:{out_path}"]
    subprocess.run(cmd, check=True)


def extract_all(office16_dir: Path, icon_theme_dir: Path) -> int:
    extractors: dict[str, PeIconExtractor] = {}
    written = 0
    with tempfile.TemporaryDirectory(prefix="office-icons-") as tmp:
        tmp_dir = Path(tmp)
        for icon_name, category, exe_name, group_idx in ICON_SPECS:
            exe_path = office16_dir / exe_name
            if not exe_path.is_file():
                raise FileNotFoundError(f"Office icon source not found: {exe_path}")
            if exe_name not in extractors:
                extractors[exe_name] = PeIconExtractor(exe_path)
            frames = extractors[exe_name].extract_frames(group_idx)
            if not frames:
                raise RuntimeError(f"No icon frames found in {exe_name}[{group_idx}]")
            largest = max(frames.keys())
            for size in SIZES:
                if size in frames:
                    _, payload, meta = frames[size]
                else:
                    # Prefer the smallest frame >= target size, otherwise the largest available.
                    larger = [k for k in sorted(frames.keys()) if k >= size]
                    pick = larger[0] if larger else largest
                    _, payload, meta = frames[pick]
                dst = icon_theme_dir / f"{size}x{size}" / category / f"{icon_name}.png"
                convert_to_png(payload, meta, dst, size, tmp_dir)
                written += 1

    index_theme = icon_theme_dir / "index.theme"
    if not index_theme.exists():
        hicolor_sys = Path("/usr/share/icons/hicolor/index.theme")
        if hicolor_sys.is_file():
            shutil.copy2(hicolor_sys, index_theme)

    cache_cmd = shutil.which("gtk-update-icon-cache")
    if cache_cmd:
        subprocess.run([cache_cmd, "-f", "-t", str(icon_theme_dir)], check=False)
    return written


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--prefix",
        type=Path,
        default=Path(os.environ.get("OFFICE_DATA_DIR", Path.home() / ".local/share/office-for-linux")) / "profile/prefix",
        help="Path to the installed Office 2024 Wine prefix",
    )
    parser.add_argument(
        "--icon-dir",
        type=Path,
        default=Path(os.environ.get("XDG_DATA_HOME", Path.home() / ".local/share")) / "icons/hicolor",
        help="Destination hicolor icon theme directory",
    )
    args = parser.parse_args()
    office16 = args.prefix / "drive_c/Program Files/Microsoft Office/root/Office16"
    count = extract_all(office16, args.icon_dir)
    print(f"Extracted {count} icon PNG files into {args.icon_dir}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
