"""Verify Home 2024 Current's OneAuth + WebView2 personal-account sign-in flow in an isolated Xvfb profile."""
from pathlib import Path
import re
import runpy
import subprocess
import time

from PIL import ImageGrab

ui = runpy.run_path("/lab/check-apps.py")
edit_ui = runpy.run_path("/lab/check-edit-save.py")
TEST_EMAIL = "office@example.com"


def check_no_crashpad():
    dumps = list(Path("prefix/drive_c/users/lab/AppData/Local/Microsoft/Office/16.0/Wef/webview2").glob(
        "*/EBWebView/Crashpad/reports/*.dmp"))
    if dumps:
        raise RuntimeError(f"WebView2 crashpad dump(s) found: {dumps}")


def wait_for(step, ready, timeout=50):
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        time.sleep(0.5)
        if word.poll() is not None:
            raise RuntimeError(f"Word exited during {step}: {word.returncode}")
        tree = ui["windows"]()
        if '"winedbg.exe"' in tree:
            raise RuntimeError(f"Wine debugger during {step}")
        check_no_crashpad()
        screen = ImageGrab.grab()
        result = ready(tree, screen)
        if result is not None:
            screen.save(f"{step}.png")
            Path(f"{step}.txt").write_text(tree)
            return result
    raise RuntimeError(f"Timed out waiting for {step}")


def blue_count(screen, box):
    crop = screen.crop(box)
    return sum(b > 140 and b > r + 50 and g > 60 for r, g, b in crop.get_flattened_data())


def is_setup_dialog(tree, screen):
    match = re.search(r'"登录以设置 Office".*?850x542\+(\d+)\+(\d+)', tree)
    if match:
        x, y = map(int, match.groups())
        if blue_count(screen, (x + 40, y + 325, x + 175, y + 365)) > 400:
            return x + 110, y + 345
    return None


def find_setup_or_privacy(tree, screen):
    match = re.search(r'"(Microsoft 尊重你的隐私 *|一起变得更好|助推你的体验)"'
                      r': \("winword\.exe" .*?\)  +(\d+)x(\d+)\+(\d+)\+(\d+)', tree)
    if match:
        title, w, h, x, y = match.group(1).strip(), *map(int, match.groups()[1:])
        return ("privacy", title, x, y, w, h)
    btn = is_setup_dialog(tree, screen)
    if btn is not None:
        return ("setup", btn)
    return None


def find_activate_banner(tree, screen):
    if "Word (未经授权产品)" in tree and "msedgewebview2.exe" not in tree:
        # Click "激活(A)" button inside the red notification banner.
        return (392, 175)
    return None


def find_webview_form(tree, screen):
    match = re.search(r'"winword\.exe".*?450x519\+(\d+)\+(\d+)', tree)
    if not match or "msedgewebview2.exe" not in tree:
        return None
    x, y = map(int, match.groups())
    # Wait for the blue "下一步" button on the right half of the WebView2 form.
    if blue_count(screen, (x + 280, y + 210, x + 415, y + 275)) > 400:
        return (x, y)
    return None


def find_personal_choice(tree, screen):
    # After submitting office@example.com, Microsoft shows the two-option chooser
    # (gray hover row + blue rename link, no wide blue submit button).
    crop = screen.crop((wv_x + 40, wv_y + 240, wv_x + 410, wv_y + 310))
    gray = sum(210 <= r <= 240 and abs(r - g) < 8 and abs(g - b) < 8
               for r, g, b in crop.get_flattened_data())
    if gray > 6000 and blue_count(screen, (wv_x + 280, wv_y + 210, wv_x + 415, wv_y + 275)) < 150:
        return (wv_x + 185, wv_y + 280)
    return None


def find_personal_verification(tree, screen):
    # Live Microsoft personal-account page renders a full-width blue "发送验证码" button
    # across the middle of the WebView2 window (no 7q6ca / 0x80040154 error).
    if blue_count(screen, (wv_x + 30, wv_y + 190, wv_x + 420, wv_y + 260)) > 4500:
        return True
    return None


def type_text(keyboard, text):
    for ch in text:
        if ch == "@":
            keyboard.key_combo("Shift_L", "2")
        elif ch == ".":
            keyboard.key_combo("period")
        elif ch == " ":
            keyboard.key_combo("space")
        else:
            keyboard.type_ascii(ch)


if __name__ == "__main__":
    keyboard = edit_ui["Input"]()
    with open("word.log", "wb") as log:
        word = subprocess.Popen(["wine", ui["OFFICE"] + r"\WINWORD.EXE", "/q", "/w"],
                                stdout=log, stderr=log)
        try:
            btn = wait_for("setup", is_setup_dialog, 60)
            keyboard.click(*btn)

            # A brand-new profile may route the first click through the 3-step privacy wizard.
            for _ in range(6):
                time.sleep(2.5)
                tree = ui["windows"]()
                screen = ImageGrab.grab()
                wv = find_webview_form(tree, screen)
                if wv is not None:
                    break
                state = find_setup_or_privacy(tree, screen)
                if state is not None and state[0] == "privacy":
                    _, title, x, y, w, h = state
                    # "一起变得更好": click right-hand "不发送可选数据" button.
                    keyboard.click(x + w - (175 if "一起" in title else 145), y + h - 64)
                    continue
                if state is not None and state[0] == "setup":
                    keyboard.click(*state[1])
                    continue
                act = find_activate_banner(tree, screen)
                if act is not None:
                    keyboard.click(*act)

            wv_x, wv_y = wait_for("account", find_webview_form, 45)
            time.sleep(1.0)
            keyboard.click(wv_x + 135, wv_y + 164)
            time.sleep(0.5)
            type_text(keyboard, TEST_EMAIL)
            time.sleep(0.6)
            keyboard.click(wv_x + 345, wv_y + 254)

            personal_btn = wait_for("personal", find_personal_choice, 30)
            time.sleep(0.5)
            keyboard.click(*personal_btn)

            wait_for("signin", find_personal_verification, 30)
            # Let the WebView2 fade-in transition settle for a crisp screenshot.
            time.sleep(1.0)
            ImageGrab.grab().save("signin.png")
            check_no_crashpad()

            log_text = Path("word.log").read_text(errors="replace")
            if "windows_globalization_language_factory_QueryInterface" in log_text and "E_NOINTERFACE" in log_text:
                raise RuntimeError("ILanguageStatics returned E_NOINTERFACE")
            for tag in ("7q6ca", "53u4r"):
                if tag in log_text.lower():
                    raise RuntimeError(f"Sign-in error marker found in word.log: {tag}")

            print("Home2024Retail PASS: Word setup, WebView2 159 OneAuth form, personal account verification page")
            print("No crashpad dumps, no ILanguageStatics E_NOINTERFACE, no 7q6ca/53u4r sign-in errors")
            print("Cloud vNext license issuance and editing unlock require your own licensed Microsoft account")
        except Exception:
            ImageGrab.grab().save("failure.png")
            Path("failure.txt").write_text(ui["windows"]())
            raise
