"""Verify Office 2024 editing and OOXML persistence in a private Wine display."""
import ctypes as ct
from pathlib import Path
import re
import subprocess
import sys
import time
import xml.etree.ElementTree as ET
import zipfile

from PIL import ImageGrab

OFFICE = r"C:\Program Files\Microsoft Office\root\Office16"
APPS = {"WINWORD": "docx", "EXCEL": "xlsx", "POWERPNT": "pptx"}
WORD_MARKER = "WineOffice2024WordEdit"
PPT_MARKER = "WineOffice2024PPTEdit"


class Input:
    def __init__(self):
        self.x = ct.CDLL("libX11.so.6")
        self.xt = ct.CDLL("libXtst.so.6")
        self.x.XOpenDisplay.restype = ct.c_void_p
        self.display = ct.c_void_p(self.x.XOpenDisplay(None))
        if not self.display:
            raise RuntimeError("cannot connect to Xvfb")

    def click(self, x, y):
        self.xt.XTestFakeMotionEvent(self.display, -1, x, y, 0)
        for down in (1, 0):
            self.xt.XTestFakeButtonEvent(self.display, 1, down, 50)
        self.x.XSync(self.display, 0)

    def key_combo(self, *keys):
        codes = [self.x.XKeysymToKeycode(self.display, self.x.XStringToKeysym(k.encode()))
                 for k in keys]
        for code in codes:
            self.xt.XTestFakeKeyEvent(self.display, code, 1, 40)
        for code in reversed(codes):
            self.xt.XTestFakeKeyEvent(self.display, code, 0, 40)
        self.x.XSync(self.display, 0)

    def type_ascii(self, text):
        shift = self.x.XKeysymToKeycode(self.display, self.x.XStringToKeysym(b"Shift_L"))
        for ch in text:
            ks = self.x.XStringToKeysym(b"space" if ch == " " else ch.encode())
            code = self.x.XKeysymToKeycode(self.display, ks)
            need_shift = ch.isupper()
            if need_shift:
                self.xt.XTestFakeKeyEvent(self.display, shift, 1, 20)
            self.xt.XTestFakeKeyEvent(self.display, code, 1, 25)
            self.xt.XTestFakeKeyEvent(self.display, code, 0, 25)
            if need_shift:
                self.xt.XTestFakeKeyEvent(self.display, shift, 0, 20)
        self.x.XSync(self.display, 0)

    def close_app(self):
        self.key_combo("Alt_L", "F4")

    def save(self):
        self.key_combo("Control_L", "s")


def windows():
    return subprocess.check_output(["xwininfo", "-root", "-tree"], text=True, timeout=5)


def wait_for_main(app, process, ui):
    deadline = time.monotonic() + 50
    ready_since = None
    while time.monotonic() < deadline:
        time.sleep(0.3)
        if process.poll() is not None:
            raise RuntimeError(f"{app} exited early, status {process.returncode}")
        tree = windows()
        if '"登录以设置 Office"' in tree:
            raise RuntimeError(f"{app} requires sign-in before the edit test")
        if "WineDbg" in tree or '"winedbg.exe"' in tree:
            raise RuntimeError(f"{app} entered WineDbg")
        dialog = re.search(r'"(Microsoft 尊重你的隐私 *|一起变得更好|助推你的体验|查看全新外观)"'
                           rf': \("{app.lower()}\.exe" .*?\)  +(\d+)x(\d+)\+(\d+)\+(\d+)', tree)
        if dialog:
            title = dialog[1].strip()
            w, h, x, y = map(int, dialog.groups()[1:])
            ready_since = None
            if (w, h) != ((856, 580) if title == "查看全新外观" else (1000, 740)):
                continue
            print(f"{app} dialog={title}")
            time.sleep(0.6)
            if title == "查看全新外观":
                ui.click(x + w - 24, y + 15)
            else:
                offset = 177 if title == "一起变得更好" else 143
                ui.click(x + w - offset, y + h - 64)
            time.sleep(0.8)
            continue
        main = any(
            f'("{app.lower()}.exe"' in line and "1288x1032" in line and '"test ' in line
            for line in tree.splitlines()
        )
        if not main:
            ready_since = None
            continue
        ready_since = ready_since or time.monotonic()
        if time.monotonic() - ready_since >= 6:
            return
    raise RuntimeError(f"{app} timed out waiting for main window")


def handle_save_prompt_and_wait(app, process, ui):
    try:
        return process.wait(timeout=10)
    except subprocess.TimeoutExpired:
        tree = windows()
        if "WineDbg" in tree or '"winedbg.exe"' in tree:
            ImageGrab.grab().save(f"{app}-close-dialog.png")
            Path(f"{app}-close-dialog.txt").write_text(tree)
            raise RuntimeError(f"{app} entered WineDbg while closing")
        main_open = any(
            f'("{app.lower()}.exe"' in line and '"test ' in line
            for line in tree.splitlines()
        )
        if not main_open:
            try:
                return process.wait(timeout=5)
            except subprocess.TimeoutExpired:
                print(f"{app} main window already closed; terminating lingering background helpers")
                process.terminate()
                try:
                    process.wait(timeout=5)
                except subprocess.TimeoutExpired:
                    process.kill()
                    process.wait(timeout=5)
                return 0
        ImageGrab.grab().save(f"{app}-close-dialog.png")
        Path(f"{app}-close-dialog.txt").write_text(tree)
        # Press Enter if Office shows a Save confirmation dialog
        ui.key_combo("Return")
        return process.wait(timeout=15)


def verify_docx(path):
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    ok = WORD_MARKER in xml
    return ok, f"marker={WORD_MARKER} found={ok} xml_len={len(xml)}"


def verify_xlsx(path):
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
    root = ET.fromstring(xml)
    ns = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    vals = {}
    for c in root.findall(".//s:c", ns):
        ref = c.attrib.get("r")
        v = c.find("s:v", ns)
        f = c.find("s:f", ns)
        if ref in ("B2", "C2", "D2", "B3", "C3", "D3", "D4"):
            vals[ref] = (v.text if v is not None else None, f.text if f is not None else None)
    b2 = vals.get("B2", (None, None))[0]
    d2 = vals.get("D2", (None, None))[0]
    d4 = vals.get("D4", (None, None))[0]
    ok = (b2 == "10" and d2 == "125" and d4 == "165")
    return ok, f"cells={vals} expected B2=10,D2=125,D4=165 ok={ok}"


def verify_pptx(path):
    with zipfile.ZipFile(path) as z:
        xml = z.read("ppt/slides/slide1.xml").decode("utf-8")
    ok = PPT_MARKER in xml
    return ok, f"marker={PPT_MARKER} found={ok} xml_len={len(xml)}"


def run_app_edit(app, ext, ui, capture_only=False):
    doc = Path(f"/work/test.{ext}")
    args = ["wine", f"{OFFICE}\\{app}.EXE", f"Z:\\work\\test.{ext}"]
    suffix = "reopen" if capture_only else "edit"
    with open(f"{app}-{suffix}.log", "wb") as log:
        process = subprocess.Popen(args, stdout=log, stderr=log)
        try:
            wait_for_main(app, process, ui)
            if capture_only:
                if app == "EXCEL":
                    ui.click(415, 362)  # select D4 to display formula bar
                    time.sleep(1.0)
                ImageGrab.grab().save(f"{app}-edited.png")
                Path(f"{app}-edited.txt").write_text(windows())
            else:
                ImageGrab.grab().save(f"{app}-before-edit.png")
                if app == "WINWORD":
                    ui.click(520, 395)
                    time.sleep(0.5)
                    ui.key_combo("End")
                    time.sleep(0.3)
                    ui.type_ascii(" " + WORD_MARKER)
                    time.sleep(0.8)
                elif app == "EXCEL":
                    # The activation banner moves the grid. Navigate from A1.
                    ui.key_combo("Control_L", "Home")
                    ui.key_combo("Right")
                    ui.key_combo("Down")
                    time.sleep(0.5)
                    ui.type_ascii("10")
                    time.sleep(0.4)
                    ui.key_combo("Return")
                    time.sleep(1.0)
                elif app == "POWERPNT":
                    ui.click(740, 605)
                    time.sleep(0.5)
                    ui.key_combo("End")
                    time.sleep(0.3)
                    ui.type_ascii(" " + PPT_MARKER)
                    time.sleep(0.8)
                ImageGrab.grab().save(f"{app}-after-type.png")
                ui.save()
                time.sleep(2.5)
            ui.close_app()
            status = handle_save_prompt_and_wait(app, process, ui)
            print(f"{app} ({suffix}) exit={status}")
            if status:
                raise RuntimeError(f"{app} ({suffix}) exited with {status}")
        except Exception:
            ImageGrab.grab().save(f"{app}-{suffix}-failure.png")
            Path(f"{app}-{suffix}-failure.txt").write_text(windows())
            raise
    if not capture_only:
        verifier = {"WINWORD": verify_docx, "EXCEL": verify_xlsx, "POWERPNT": verify_pptx}[app]
        ok, detail = verifier(doc)
        print(f"{app} OOXML verify: {detail}")
        return ok, detail
    return True, "reopened"


def main():
    ui = Input()
    report = []
    all_ok = True
    for app, ext in APPS.items():
        ok, detail = run_app_edit(app, ext, ui, capture_only=False)
        report.append(f"{app}: PASS={ok} {detail}")
        all_ok = all_ok and ok
        run_app_edit(app, ext, ui, capture_only=True)
    Path("/work/edit-save-report.txt").write_text("\n".join(report) + "\n")
    print("=== EDIT/SAVE SUMMARY ===")
    print("\n".join(report))
    if not all_ok:
        sys.exit(1)


if __name__ == "__main__":
    main()
