"""Drive the Chinese Office first-run UI inside run-apps' private Xvfb."""
import ctypes as ct
from pathlib import Path
import re
import subprocess
import sys
import time

from PIL import Image, ImageChops, ImageGrab

OFFICE = r"C:\Program Files\Microsoft Office\root\Office16"
APPS = {"EXCEL": "xlsx", "WINWORD": "docx", "POWERPNT": "pptx"}
# Reviewed 1280x1024 captures. Compare foreground masks, so a blank page
# cannot pass just because most of the expected image is also white.
REGIONS = {
    "EXCEL": {
        "grid": (494, 400, 1210, 908),
        "A1:A4": (31, 277, 148, 373),
        "D2=37.5": (420, 303, 460, 322),
        "D3=40": (430, 328, 460, 348),
        "D4=77.5": (420, 353, 460, 373),
        "D4 formula": (215, 217, 315, 241),
    },
    "WINWORD": {
        "heading": (335, 329, 732, 367),
        "paragraph": (328, 384, 880, 412),
        "table": (327, 420, 740, 505),
    },
    "POWERPNT": {
        "title": (375, 445, 1100, 520),
        "subtitle": (530, 580, 950, 635),
        "thumbnail": (49, 242, 173, 295),
    },
}


def mismatches(app, screen, reference):
    def mask(image, box, threshold):
        return image.crop(box).convert("L").point(lambda v: 255 if v < threshold else 0)

    failures = []
    for name, box in REGIONS[app].items():
        threshold = 240 if name == "grid" else 180  # grid lines are light gray
        expected = mask(reference, box, threshold)
        ink = expected.histogram()[255]
        changed = ImageChops.difference(expected, mask(screen, box, threshold)).histogram()[255]
        if not ink or changed > ink * 0.06:
            failures.append(name)
    return failures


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

    def close_app(self):
        codes = [self.x.XKeysymToKeycode(self.display, self.x.XStringToKeysym(key))
                 for key in (b"Alt_L", b"F4")]
        for code in codes:
            self.xt.XTestFakeKeyEvent(self.display, code, 1, 40)
        for code in reversed(codes):
            self.xt.XTestFakeKeyEvent(self.display, code, 0, 40)
        self.x.XSync(self.display, 0)


def windows():
    # A splash screen can disappear while xwininfo is traversing the tree.
    for attempt in range(3):
        result = subprocess.run(["xwininfo", "-root", "-tree"], text=True,
                                capture_output=True, timeout=5)
        if result.returncode == 0:
            return result.stdout
        if "BadWindow" not in result.stderr or attempt == 2:
            raise RuntimeError(result.stderr.strip() or "xwininfo failed")
        time.sleep(0.1)


def wait_for_view(app, process, ui, docs):
    reference = Image.open(f"/references/home-{app}.png") if docs else None
    deadline = time.monotonic() + 40
    ready_since = None
    selected = False
    reason = "missing main window"
    while time.monotonic() < deadline:
        time.sleep(0.3)
        if process.poll() is not None:
            raise RuntimeError(f"{app} exited before rendering, status {process.returncode}")
        tree = windows()
        if "WineDbg" in tree:
            raise RuntimeError(f"{app} entered WineDbg")
        # The three pages use Next, Don't send optional data, Finish.
        dialog = re.search(r'"(Microsoft 尊重你的隐私 *|一起变得更好|助推你的体验|查看全新外观)"'
                           rf': \("{app.lower()}\.exe" .*?\)  +(\d+)x(\d+)\+(\d+)\+(\d+)', tree)
        if dialog:
            title = dialog[1].strip()
            w, h, x, y = map(int, dialog.groups()[1:])
            ready_since = None
            reason = f"waiting for {title} ({w}x{h})"
            if (w, h) != ((856, 580) if title == "查看全新外观" else (1000, 740)):
                continue  # Wine resizes the dialog several times before showing it.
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
            f'("{app.lower()}.exe"' in line and "1288x1032" in line
            and ('"test ' in line if docs else '(has no name)' not in line)
            for line in tree.splitlines()
        )
        if not main:
            ready_since = None
            continue
        ready_since = ready_since or time.monotonic()
        # The main window can precede the first-run modal by several seconds.
        if time.monotonic() - ready_since < 5:
            continue
        if docs and app == "EXCEL" and not selected:
            ui.click(415, 362)  # D4 exposes SUM(D2:D3) in the formula bar
            selected = True
            continue
        screen = ImageGrab.grab()
        if docs:
            failed = mismatches(app, screen, reference)
            if app == "POWERPNT" and failed == ["thumbnail"] and not selected:
                # The first-run recording tip sometimes leaves the slide pane blank.
                ui.click(108, 261)
                selected = True
                time.sleep(0.8)
                continue
            if failed:
                reason = "render mismatch " + ", ".join(failed)
                continue
        screen.save(f"{app}.png")
        Path(f"{app}.txt").write_text(tree)
        return
    raise RuntimeError(f"{app} timed out, {reason}")


def main(docs):
    ui = Input()
    for app, ext in APPS.items():
        args = ["wine", f"{OFFICE}\\{app}.EXE"]
        if docs:
            args.append(f"Z:\\work\\test.{ext}")
        with open(f"{app}.log", "wb") as log:
            process = subprocess.Popen(args, stdout=log, stderr=log)
            try:
                wait_for_view(app, process, ui, docs)
                ui.close_app()
                status = process.wait(timeout=20)
                if status:
                    raise RuntimeError(f"{app} exited with status {status}")
            except Exception:
                ImageGrab.grab().save(f"{app}-failure.png")
                Path(f"{app}-failure.txt").write_text(windows())
                raise
        print(f"{app} PASS exit=0 checks={list(REGIONS[app]) if docs else 'main window'}")


if __name__ == "__main__":
    main(sys.argv[1] == "docs")
