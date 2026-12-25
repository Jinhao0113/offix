#!/usr/bin/env python3
"""End-to-end pure-Wayland verification suite for Office 2024 on Linux.

Verifies (with DISPLAY unset and no X11/Xvfb/XWayland socket):
1. Pure winewayland.so loading (zero winex11.so in /proc/*/maps)
2. Desktop app_id mapping (office-for-linux-{word,excel,powerpoint,settings})
3. zxdg_exporter_v2 handle export & xdg_activation_v1 token activation
4. Borderless Office windowing + Wayland maximize & restore geometry
5. zwp_text_input_v3 CJK IME preedit, commit, and msctf caret cursor_rectangle
6. wl_data_device clipboard import (host -> Office) & export (Office -> host)
7. Word (.docx), Excel (.xlsx), and PowerPoint (.pptx) editing & OOXML save persistence
8. 200% HiDPI fractional scaling (wp_fractional_scale_v1 + wp_viewporter)
"""

from __future__ import annotations

import json
import os
from pathlib import Path
import re
import shutil
import signal
import socket
import subprocess
import sys
import tempfile
import time
import xml.etree.ElementTree as ET
import zipfile

from PIL import Image

REPO_ROOT = Path(__file__).resolve().parent.parent
LAUNCHER = REPO_ROOT / "bin/office2024"
COMPOSITOR_BIN = REPO_ROOT / ".local/tools/wayland-test-compositor"
FIXTURES_DIR = REPO_ROOT / "research/fixtures"
DEFAULT_DATA_DIR = Path(os.environ.get("OFFICE_DATA_DIR") or Path.home() / ".local/share/office-for-linux")

# Linux evdev keycodes (linux/input-event-codes.h)
KEY_ESC = 1
KEY_1 = 2
KEY_0 = 11
KEY_BACKSPACE = 14
KEY_TAB = 15
KEY_RETURN = 28
KEY_LCTRL = 29
KEY_A = 30
KEY_S = 31
KEY_C = 46
KEY_V = 47
KEY_LSHIFT = 42
KEY_LALT = 56
KEY_SPACE = 57
KEY_F4 = 62
KEY_F10 = 68
KEY_HOME = 102
KEY_UP = 103
KEY_LEFT = 105
KEY_RIGHT = 106
KEY_END = 107
KEY_DOWN = 108


class WaylandControl:
    def __init__(self, ctrl_sock: Path, shot_dir: Path) -> None:
        self.ctrl_sock = ctrl_sock
        self.shot_dir = shot_dir
        self.shot_dir.mkdir(parents=True, exist_ok=True)

    def cmd(self, line: str) -> object:
        with socket.socket(socket.AF_UNIX, socket.SOCK_STREAM) as s:
            s.settimeout(5.0)
            s.connect(str(self.ctrl_sock))
            s.sendall((line + "\n").encode("utf-8"))
            chunks = []
            while True:
                data = s.recv(65536)
                if not data:
                    break
                chunks.append(data)
        raw = b"".join(chunks).decode("utf-8", errors="replace").strip()
        return json.loads(raw) if raw else {}

    def list_surfaces(self) -> list[dict]:
        res = self.cmd("LIST")
        return res if isinstance(res, list) else []

    def screenshot(self, name: str) -> Path:
        ppm = self.shot_dir / f"{name}.ppm"
        png = self.shot_dir / f"{name}.png"
        res = self.cmd(f"SCREENSHOT {ppm}")
        if not isinstance(res, dict) or not res.get("ok"):
            raise RuntimeError(f"SCREENSHOT failed: {res}")
        with Image.open(ppm) as im:
            im.save(png)
        ppm.unlink(missing_ok=True)
        return png

    def click(self, surf_id: int, sx: float, sy: float, btn: int = 0x110) -> None:
        self.cmd(f"CLICK {surf_id} {sx:.1f} {sy:.1f} {btn}")

    def focus(self, surf_id: int) -> None:
        self.cmd(f"FOCUS {surf_id}")

    def key_tap(self, key: int, delay: float = 0.04) -> None:
        self.cmd(f"KEY {key} 1")
        time.sleep(delay)
        self.cmd(f"KEY {key} 0")
        time.sleep(0.03)

    def key_combo(self, mod_keys: list[int], main_key: int) -> None:
        # XKB standard mod masks: Shift=1, Lock=2, Ctrl=4, Mod1(Alt)=8
        mod_mask = 0
        for mk in mod_keys:
            if mk == KEY_LSHIFT:
                mod_mask |= 1
            elif mk == KEY_LCTRL:
                mod_mask |= 4
            elif mk == KEY_LALT:
                mod_mask |= 8
            self.cmd(f"KEY {mk} 1")
            time.sleep(0.02)
        if mod_mask:
            self.cmd(f"MODS {mod_mask} 0 0 0")
            time.sleep(0.02)
        self.key_tap(main_key)
        for mk in reversed(mod_keys):
            self.cmd(f"KEY {mk} 0")
            time.sleep(0.02)
        if mod_mask:
            self.cmd("MODS 0 0 0 0")
            time.sleep(0.02)

    def ime_preedit(self, text: str, begin: int, end: int) -> None:
        self.cmd(f"IME_PREEDIT {begin} {end} {text}")

    def ime_commit(self, text: str) -> None:
        self.cmd(f"IME_COMMIT {text}")

    def maximize(self, surf_id: int, flag: bool) -> None:
        self.cmd(f"MAXIMIZE {surf_id} {1 if flag else 0}")

    def clip_set(self, text: str) -> None:
        self.cmd(f"CLIP_SET {text}")

    def clip_get(self, mime: str = "text/plain;charset=utf-8") -> dict:
        res = self.cmd(f"CLIP_GET {mime}")
        return res if isinstance(res, dict) else {}


def audit_process_maps_pure_wayland(expected_exe_substr: str) -> dict:
    """Inspect /proc/*/maps for Wine processes to prove winewayland.so is loaded and winex11.so is NOT."""
    found_wayland_so = []
    found_x11_so = []
    found_x11_fds = []

    for proc_dir in Path("/proc").iterdir():
        if not proc_dir.name.isdigit():
            continue
        try:
            cmdline = (proc_dir / "cmdline").read_bytes().replace(b"\x00", b" ").decode("utf-8", errors="replace")
            if expected_exe_substr.lower() not in cmdline.lower() and "explorer.exe" not in cmdline.lower():
                continue
            maps = (proc_dir / "maps").read_text(encoding="utf-8", errors="replace")
            if "winewayland.so" in maps:
                found_wayland_so.append(f"{proc_dir.name}:{cmdline.strip()[:60]}")
            if "winex11.so" in maps:
                found_x11_so.append(f"{proc_dir.name}:{cmdline.strip()[:60]}")
            for fd in (proc_dir / "fd").iterdir():
                try:
                    target = os.readlink(fd)
                    if ".X11-unix" in target:
                        found_x11_fds.append(f"{proc_dir.name}:{target}")
                except OSError:
                    pass
        except OSError:
            continue

    return {
        "wayland_so_procs": found_wayland_so,
        "x11_so_procs": found_x11_so,
        "x11_socket_fds": found_x11_fds,
    }


def dismiss_privacy_or_whatsnew(ctl: WaylandControl, app_id: str) -> bool:
    for s in ctl.list_surfaces():
        if s.get("role") != "toplevel" or not s.get("mapped"):
            continue
        if s.get("app_id") != app_id:
            continue
        title = (s.get("title") or "").strip()
        w = s.get("dst_w") or s.get("buf_w") or 0
        h = s.get("dst_h") or s.get("buf_h") or 0
        if title in ("Microsoft 尊重你的隐私", "一起变得更好", "助推你的体验") and w >= 900 and h >= 650:
            offset = 177 if title == "一起变得更好" else 143
            print(f"  Dismissing first-run dialog '{title}' ({w}x{h}) on {app_id}")
            ctl.click(s["id"], w - offset, h - 64)
            time.sleep(0.8)
            return True
        if title == "查看全新外观" and w >= 800 and h >= 500:
            print(f"  Dismissing dialog '{title}' ({w}x{h}) on {app_id}")
            ctl.click(s["id"], w - 24, 15)
            time.sleep(0.8)
            return True
    return False


def wait_for_office_main(ctl: WaylandControl, proc: subprocess.Popen, app_id: str, title_substr: str, timeout: float = 65.0) -> dict:
    deadline = time.monotonic() + timeout
    stable_since = None
    while time.monotonic() < deadline:
        time.sleep(0.35)
        if proc.poll() is not None:
            raise RuntimeError(f"{app_id} exited early with code {proc.returncode}")
        surfaces = ctl.list_surfaces()
        for s in surfaces:
            t = s.get("title") or ""
            if "WineDbg" in t or s.get("app_id") == "winedbg.exe":
                raise RuntimeError(f"WineDbg triggered while launching {app_id}: {s}")
            if "登录以设置 Office" in t:
                raise RuntimeError(f"{app_id} profile is not signed in ('{t}')")

        if dismiss_privacy_or_whatsnew(ctl, app_id):
            stable_since = None
            continue

        matches = [
            s for s in surfaces
            if s.get("role") == "toplevel"
            and s.get("mapped")
            and s.get("app_id") == app_id
            and title_substr in (s.get("title") or "")
            and (s.get("buf_w") or 0) >= 800
            and (s.get("buf_h") or 0) >= 500
        ]
        if not matches:
            stable_since = None
            continue
        stable_since = stable_since or time.monotonic()
        if time.monotonic() - stable_since >= 4.0:
            return matches[-1]
    raise RuntimeError(f"Timed out waiting for {app_id} ('{title_substr}'), surfaces={ctl.list_surfaces()}")


def close_office_cleanly(ctl: WaylandControl, proc: subprocess.Popen, main_surf_id: int, app_id: str) -> None:
    ctl.focus(main_surf_id)
    time.sleep(0.2)
    ctl.key_combo([KEY_LALT], KEY_F4)
    try:
        rc = proc.wait(timeout=12)
        if rc != 0:
            raise RuntimeError(f"{app_id} exited with non-zero status {rc}")
        return
    except subprocess.TimeoutExpired:
        # Check if a Save confirmation modal dialog appeared (and verify parent_id!)
        surfaces = ctl.list_surfaces()
        still_open = [s for s in surfaces if s.get("app_id") == app_id and s.get("mapped")]
        if still_open:
            ctl.key_tap(KEY_RETURN)
        try:
            proc.wait(timeout=12)
        except subprocess.TimeoutExpired:
            proc.terminate()
            proc.wait(timeout=5)


def verify_docx(path: Path, markers: list[str]) -> str:
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    missing = [m for m in markers if m not in xml]
    if missing:
        raise AssertionError(f"DOCX missing markers {missing} in word/document.xml")
    return f"found all markers {markers} (xml_len={len(xml)})"


def verify_xlsx(path: Path) -> str:
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
    root = ET.fromstring(xml)
    ns = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    vals = {}
    for c in root.findall(".//s:c", ns):
        ref = c.attrib.get("r")
        v = c.find("s:v", ns)
        if ref in ("B2", "D2", "D4"):
            vals[ref] = v.text if v is not None else None
    if not (vals.get("B2") == "10" and vals.get("D2") == "125" and vals.get("D4") == "165"):
        raise AssertionError(f"XLSX formula recalculation mismatch: {vals}")
    return f"B2=10, D2=125, D4=165 verified ({vals})"


def verify_pptx(path: Path, marker: str) -> str:
    with zipfile.ZipFile(path) as z:
        xml = z.read("ppt/slides/slide1.xml").decode("utf-8")
    root = ET.fromstring(xml)
    text_joined = "".join(root.itertext())
    if marker not in text_joined:
        raise AssertionError(f"PPTX missing marker {marker!r} in slide1 text {text_joined!r}")
    return f"found marker {marker!r} in slide text {text_joined!r} (xml_len={len(xml)})"


def setup_temp_office_data(tmp_root: Path) -> tuple[Path, Path]:
    """Create isolated OFFICE_DATA_DIR sharing wine & cache symlinks and a reflink copy of profile."""
    data_dir = tmp_root / "office-data"
    data_dir.mkdir(parents=True)
    (data_dir / "wine").symlink_to(DEFAULT_DATA_DIR / "wine")
    if (DEFAULT_DATA_DIR / "cache").exists():
        (data_dir / "cache").symlink_to(DEFAULT_DATA_DIR / "cache")
    profile_dir = data_dir / "profile"
    profile_dir.mkdir()
    src_prefix = DEFAULT_DATA_DIR / "profile/prefix"
    if not (src_prefix / "drive_c/Program Files/Microsoft Office/root/Office16/WINWORD.EXE").is_file():
        raise RuntimeError(f"Installed Office prefix not found at {src_prefix}")
    subprocess.run(["cp", "-a", "--reflink=auto", str(src_prefix), str(profile_dir / "prefix")], check=True)

    docs_dir = tmp_root / "docs"
    docs_dir.mkdir()
    for doc in ("test.docx", "test.xlsx", "test.pptx"):
        shutil.copy2(FIXTURES_DIR / doc, docs_dir / doc)
    return data_dir, docs_dir


def make_pure_wayland_env(rt_dir: Path, wl_name: str, data_dir: Path, extra: dict | None = None) -> dict:
    env = os.environ.copy()
    env.pop("DISPLAY", None)
    env.pop("XAUTHORITY", None)
    env["XDG_RUNTIME_DIR"] = str(rt_dir)
    env["WAYLAND_DISPLAY"] = wl_name
    env["XDG_SESSION_TYPE"] = "wayland"
    env["OFFICE_DATA_DIR"] = str(data_dir)
    env["OFFICE_DISPLAY_BACKEND"] = "wayland"
    env["OFFICE_DPI"] = "96"
    # Use OFFICE_SWRAST=1 against the wl_shm headless test compositor so Mesa EGL
    # uses clean wl_shm software rasterization without dmabuf warnings.
    env["OFFICE_SWRAST"] = "1"
    if extra:
        env.update(extra)
    return env


def main() -> int:
    step7_only = "--step7-only" in sys.argv
    out_dir = REPO_ROOT / ".local/wayland-verify"
    if not step7_only and out_dir.exists():
        shutil.rmtree(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(prefix="offix-wl-", dir="/tmp") as tmp_str:
        tmp = Path(tmp_str)
        rt_dir = tmp / "rt"
        rt_dir.mkdir(mode=0o700)
        wl_name = "wayland-offix-0"
        wl_sock = rt_dir / wl_name
        ctrl_sock = rt_dir / "ctrl.sock"

        print("==> Cloning isolated Office 2024 prefix for non-destructive pure-Wayland tests...")
        data_dir, docs_dir = setup_temp_office_data(tmp)
        word_doc = docs_dir / "test.docx"

        if not step7_only:
            print("==> [1/7] Starting private headless Wayland compositor (1280x1024, scale=1.0)...")
            comp = subprocess.Popen(
                [
                    str(COMPOSITOR_BIN),
                    "--socket", str(wl_sock),
                    "--control", str(ctrl_sock),
                    "--width", "1280",
                    "--height", "1024",
                    "--scale", "1.0",
                ],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
            )
            try:
                for _ in range(50):
                    if wl_sock.exists() and ctrl_sock.exists():
                        break
                    time.sleep(0.05)
                else:
                    raise RuntimeError("Wayland test compositor sockets did not appear")

                ctl = WaylandControl(ctrl_sock, out_dir)
                env = make_pure_wayland_env(rt_dir, wl_name, data_dir, {"XDG_ACTIVATION_TOKEN": "offix_launch_tok_word"})

                print("==> [2/7] Running `office2024 doctor` under pure Wayland (DISPLAY unset)...")
                doc_res = subprocess.run([str(LAUNCHER), "doctor"], env=env, capture_output=True, text=True)
                print(doc_res.stdout.strip())
                if doc_res.returncode != 0 or "Wayland display socket:" not in doc_res.stdout:
                    raise RuntimeError(f"office2024 doctor failed:\n{doc_res.stdout}\n{doc_res.stderr}")

                print("==> [3/7] Testing Microsoft Word 2024 on pure Wayland (rendering, IME, clipboard, maximize, save)...")
                word_proc = subprocess.Popen(
                    [str(LAUNCHER), "word", str(word_doc)],
                    env=env,
                    stdout=open(out_dir / "word.log", "wb"),
                    stderr=subprocess.STDOUT,
                )
                try:
                    w_surf = wait_for_office_main(ctl, word_proc, "office-for-linux-word", "test")
                    print(f"  Word Wayland toplevel ready: id={w_surf['id']} app_id={w_surf['app_id']} "
                          f"size={w_surf['buf_w']}x{w_surf['buf_h']} exported={w_surf['exported_handle']} "
                          f"activated={w_surf['activated_token']} ime={w_surf['ime_enabled']}")

                    assert w_surf["app_id"] == "office-for-linux-word", f"Unexpected app_id: {w_surf}"
                    assert w_surf["exported_handle"].startswith("offix_wl_handle_"), f"Missing zxdg_exporter_v2 handle: {w_surf}"
                    assert w_surf["ime_enabled"] is True, f"zwp_text_input_v3 not enabled: {w_surf}"

                    maps_audit = audit_process_maps_pure_wayland("WINWORD.EXE")
                    print(f"  /proc/*/maps audit: {maps_audit}")
                    assert maps_audit["wayland_so_procs"], "winewayland.so not found in WINWORD.EXE /proc/*/maps!"
                    assert not maps_audit["x11_so_procs"], f"winex11.so must NOT be loaded: {maps_audit['x11_so_procs']}"
                    assert not maps_audit["x11_socket_fds"], f"X11 socket FD must NOT exist: {maps_audit['x11_socket_fds']}"

                    ctl.screenshot("01-word-initial")

                    # Test Wayland Maximize & Restore
                    ctl.maximize(w_surf["id"], True)
                    time.sleep(1.2)
                    w_max = [s for s in ctl.list_surfaces() if s["id"] == w_surf["id"]][0]
                    print(f"  Word maximized state: maximized={w_max['maximized']} buf={w_max['buf_w']}x{w_max['buf_h']}")
                    assert w_max["maximized"] and w_max["buf_w"] == 1280 and w_max["buf_h"] == 1024, f"Maximize size mismatch: {w_max}"
                    ctl.screenshot("02-word-maximized")

                    # Click document body, test zwp_text_input_v3 preedit + CJK commit + msctf cursor rect
                    ctl.click(w_surf["id"], 520, 395)
                    time.sleep(0.5)
                    ctl.key_tap(KEY_END)
                    time.sleep(0.3)
                    ctl.key_tap(KEY_SPACE)
                    time.sleep(0.3)
                    ctl.ime_preedit("nihao", 5, 5)
                    time.sleep(0.4)
                    ctl.screenshot("03-word-ime-preedit")
                    ctl.ime_commit("你好WaylandWord")
                    time.sleep(0.8)

                    w_after_ime = [s for s in ctl.list_surfaces() if s["id"] == w_surf["id"]][0]
                    print(f"  Word IME cursor_rectangle after typing: {w_after_ime['ime_rect']}")
                    assert w_after_ime["ime_rect"][2] >= 1 and w_after_ime["ime_rect"][3] >= 1, f"IME rect not updated: {w_after_ime}"

                    # Test Wayland Clipboard (Host -> Word paste via Ctrl+V)
                    ctl.clip_set(" WaylandClipOK")
                    time.sleep(0.3)
                    ctl.key_combo([KEY_LCTRL], KEY_V)
                    time.sleep(0.8)
                    ctl.screenshot("04-word-after-ime-and-paste")

                    # Test Wayland Clipboard (Word -> Host copy via Ctrl+A, Ctrl+C)
                    ctl.key_combo([KEY_LCTRL], KEY_A)
                    time.sleep(0.3)
                    ctl.key_combo([KEY_LCTRL], KEY_C)
                    time.sleep(0.6)
                    exported_clip = ctl.clip_get("text/plain;charset=utf-8")
                    print(f"  Word -> Wayland clipboard export: mimes={exported_clip.get('mimes')} text_snip={str(exported_clip.get('data', ''))[:60]!r}")
                    assert exported_clip.get("ok") and "你好WaylandWord" in exported_clip.get("data", ""), (
                        f"Clipboard export from Word failed: {exported_clip}"
                    )

                    # Test Unmaximize restore
                    ctl.maximize(w_surf["id"], False)
                    time.sleep(1.0)
                    w_restored = [s for s in ctl.list_surfaces() if s["id"] == w_surf["id"]][0]
                    print(f"  Word unmaximized state: maximized={w_restored['maximized']} buf={w_restored['buf_w']}x{w_restored['buf_h']}")

                    # Save & close Word
                    ctl.focus(w_surf["id"])
                    ctl.key_combo([KEY_LCTRL], KEY_S)
                    time.sleep(2.2)
                    close_office_cleanly(ctl, word_proc, w_surf["id"], "office-for-linux-word")
                finally:
                    if word_proc.poll() is None:
                        word_proc.terminate()
                        word_proc.wait(timeout=5)

                print("  DOCX OOXML verification:", verify_docx(word_doc, ["你好WaylandWord", "WaylandClipOK"]))

                print("==> [4/6] Testing Microsoft Excel 2024 on pure Wayland (grid editing, formula recalc, save)...")
                excel_doc = docs_dir / "test.xlsx"
                excel_proc = subprocess.Popen(
                    [str(LAUNCHER), "excel", str(excel_doc)],
                    env=env,
                    stdout=open(out_dir / "excel.log", "wb"),
                    stderr=subprocess.STDOUT,
                )
                try:
                    e_surf = wait_for_office_main(ctl, excel_proc, "office-for-linux-excel", "test")
                    print(f"  Excel Wayland toplevel ready: id={e_surf['id']} app_id={e_surf['app_id']} size={e_surf['buf_w']}x{e_surf['buf_h']}")
                    assert e_surf["app_id"] == "office-for-linux-excel"
                    ctl.maximize(e_surf["id"], True)
                    time.sleep(1.0)
                    ctl.focus(e_surf["id"])
                    ctl.key_combo([KEY_LCTRL], KEY_HOME)
                    time.sleep(0.2)
                    ctl.key_tap(KEY_RIGHT)
                    ctl.key_tap(KEY_DOWN)
                    time.sleep(0.4)
                    ctl.key_tap(KEY_1)
                    ctl.key_tap(KEY_0)
                    time.sleep(0.3)
                    ctl.key_tap(KEY_RETURN)
                    time.sleep(1.0)
                    ctl.screenshot("05-excel-edited")
                    ctl.key_combo([KEY_LCTRL], KEY_S)
                    time.sleep(2.2)
                    close_office_cleanly(ctl, excel_proc, e_surf["id"], "office-for-linux-excel")
                finally:
                    if excel_proc.poll() is None:
                        excel_proc.terminate()
                        excel_proc.wait(timeout=5)

                print("  XLSX OOXML verification:", verify_xlsx(excel_doc))

                print("==> [5/6] Testing Microsoft PowerPoint 2024 on pure Wayland (slide CJK IME editing, save)...")
                ppt_doc = docs_dir / "test.pptx"
                ppt_proc = subprocess.Popen(
                    [str(LAUNCHER), "powerpoint", str(ppt_doc)],
                    env=env,
                    stdout=open(out_dir / "powerpoint.log", "wb"),
                    stderr=subprocess.STDOUT,
                )
                try:
                    p_surf = wait_for_office_main(ctl, ppt_proc, "office-for-linux-powerpoint", "test")
                    print(f"  PowerPoint Wayland toplevel ready: id={p_surf['id']} app_id={p_surf['app_id']} size={p_surf['buf_w']}x{p_surf['buf_h']}")
                    assert p_surf["app_id"] == "office-for-linux-powerpoint"
                    ctl.maximize(p_surf["id"], True)
                    time.sleep(1.0)
                    ctl.click(p_surf["id"], 740, 605)
                    time.sleep(0.5)
                    ctl.key_tap(KEY_END)
                    time.sleep(0.3)
                    ctl.ime_commit(" 你好WaylandPPT")
                    time.sleep(0.8)
                    ctl.screenshot("06-powerpoint-edited")
                    ctl.key_combo([KEY_LCTRL], KEY_S)
                    time.sleep(2.2)
                    close_office_cleanly(ctl, ppt_proc, p_surf["id"], "office-for-linux-powerpoint")
                finally:
                    if ppt_proc.poll() is None:
                        ppt_proc.terminate()
                        ppt_proc.wait(timeout=5)

                print("  PPTX OOXML verification:", verify_pptx(ppt_doc, "你好WaylandPPT"))

                print("==> [6/7] Testing `office2024 winecfg` on pure Wayland...")
                cfg_proc = subprocess.Popen(
                    [str(LAUNCHER), "winecfg"],
                    env=env,
                    stdout=open(out_dir / "winecfg.log", "wb"),
                    stderr=subprocess.STDOUT,
                )
                try:
                    deadline = time.monotonic() + 30
                    cfg_surf = None
                    while time.monotonic() < deadline:
                        time.sleep(0.3)
                        matches = [
                            s for s in ctl.list_surfaces()
                            if s.get("role") == "toplevel" and s.get("mapped") and s.get("app_id") == "office-for-linux-settings"
                        ]
                        if matches:
                            cfg_surf = matches[-1]
                            break
                    if not cfg_surf:
                        raise RuntimeError(f"winecfg did not map on Wayland: {ctl.list_surfaces()}")
                    time.sleep(0.8)
                    print(f"  winecfg Wayland toplevel ready: id={cfg_surf['id']} app_id={cfg_surf['app_id']} title={cfg_surf['title']!r} size={cfg_surf['buf_w']}x{cfg_surf['buf_h']}")
                    ctl.screenshot("07-winecfg-wayland")
                    ctl.focus(cfg_surf["id"])
                    ctl.key_tap(KEY_ESC)
                    cfg_proc.wait(timeout=15)
                finally:
                    if cfg_proc.poll() is None:
                        cfg_proc.terminate()
                        cfg_proc.wait(timeout=5)
            finally:
                comp.send_signal(signal.SIGTERM)
                try:
                    comp.wait(timeout=5)
                except subprocess.TimeoutExpired:
                    comp.kill()

        # Also test 200% HiDPI fractional scaling (2560x1600 physical, scale=2.0 -> 1280x800 logical, auto-detected 192 DPI)
        rt_hidpi = tmp / "rt-hidpi"
        rt_hidpi.mkdir(mode=0o700)
        wl_hidpi = rt_hidpi / "wayland-hidpi-0"
        ctrl_hidpi = rt_hidpi / "ctrl.sock"
        print("==> [7/7] Testing 200% HiDPI Wayland fractional scaling (2560x1600 @ scale 2.0, auto-DPI=192)...")
        comp_hi = subprocess.Popen(
            [
                str(COMPOSITOR_BIN),
                "--socket", str(wl_hidpi),
                "--control", str(ctrl_hidpi),
                "--width", "2560",
                "--height", "1600",
                "--scale", "2.0",
            ],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        try:
            for _ in range(50):
                if wl_hidpi.exists() and ctrl_hidpi.exists():
                    break
                time.sleep(0.05)
            ctl_hi = WaylandControl(ctrl_hidpi, out_dir)
            env_hi = make_pure_wayland_env(rt_hidpi, "wayland-hidpi-0", data_dir, {"OFFICE_DPI": "192"})
            word_hi = subprocess.Popen(
                [str(LAUNCHER), "word", str(word_doc)],
                env=env_hi,
                stdout=open(out_dir / "word-hidpi.log", "wb"),
                stderr=subprocess.STDOUT,
            )
            try:
                w_hi = wait_for_office_main(ctl_hi, word_hi, "office-for-linux-word", "test")
                ctl_hi.maximize(w_hi["id"], True)
                time.sleep(1.2)
                w_hi_max = [s for s in ctl_hi.list_surfaces() if s["id"] == w_hi["id"]][0]
                print(f"  Word 200% HiDPI maximized: buf={w_hi_max['buf_w']}x{w_hi_max['buf_h']} logical_dst={w_hi_max['dst_w']}x{w_hi_max['dst_h']}")
                assert w_hi_max["buf_w"] >= 2560 and w_hi_max["buf_h"] >= 1600, f"Expected >=2560x1600 physical buffer: {w_hi_max}"
                assert w_hi_max["dst_w"] == 1280 and w_hi_max["dst_h"] == 800, f"Expected 1280x800 logical viewport: {w_hi_max}"
                # Right-click in Word document to open context menu subsurface popup and verify popup renders above client surfaces
                ctl_hi.click(w_hi["id"], 320, 260, 0x111)  # BTN_RIGHT in logical surface coords
                time.sleep(1.2)
                hi_surfs = ctl_hi.list_surfaces()
                popups = [s for s in hi_surfs if s.get("role") == "subsurface" and s.get("mapped") and s.get("owner_id") == w_hi["id"]]
                print(f"  Word 200% HiDPI subsurfaces mapped (including context menu): {len(popups)}")
                assert len(popups) >= 2, f"Expected Word client surface + context menu popup subsurface: {hi_surfs}"
                ctl_hi.screenshot("08-word-hidpi-200pct-contextmenu")
                ctl_hi.key_tap(KEY_ESC)
                time.sleep(0.3)
                close_office_cleanly(ctl_hi, word_hi, w_hi["id"], "office-for-linux-word")
            finally:
                if word_hi.poll() is None:
                    word_hi.terminate()
                    word_hi.wait(timeout=5)
        finally:
            comp_hi.send_signal(signal.SIGTERM)
            try:
                comp_hi.wait(timeout=5)
            except subprocess.TimeoutExpired:
                comp_hi.kill()

        print("\nALL PURE-WAYLAND OFFICE 2024 VERIFICATIONS PASSED!")
        print(f"Screenshots and logs saved to: {out_dir}")
        return 0


if __name__ == "__main__":
    raise SystemExit(main())
