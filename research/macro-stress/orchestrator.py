#!/usr/bin/env python3
"""In-sandbox orchestrator for Office 2024 heavy macro stress tests."""
import ctypes as ct
import json
import os
from pathlib import Path
import re
import subprocess
import sys
import threading
import time
import zipfile

from PIL import Image, ImageDraw, ImageGrab

sys.path.insert(0, "/stress")
import vba_sources  # noqa: E402

WORK = Path("/work")
GEN = WORK / "generated"
OUT = WORK / "out"
RESULTS = WORK / "results"
SHOTS = WORK / "screenshots"
OFFICE = r"C:\Program Files\Microsoft Office\root\Office16"

ALL_SUITES = [
    "preflight",
    "excel_heavy",
    "word_heavy",
    "ppt_heavy",
    "cross_app_com",
    "vbe_userform_gui",
    "security_and_endurance",
]


class X11Input:
    def __init__(self):
        self.x = ct.CDLL("libX11.so.6")
        self.xt = ct.CDLL("libXtst.so.6")
        self.x.XOpenDisplay.restype = ct.c_void_p
        self.display = ct.c_void_p(self.x.XOpenDisplay(None))
        if not self.display:
            raise RuntimeError("cannot connect to Xvfb")

    def click(self, x: int, y: int) -> None:
        self.xt.XTestFakeMotionEvent(self.display, -1, int(x), int(y), 0)
        for down in (1, 0):
            self.xt.XTestFakeButtonEvent(self.display, 1, down, 50)
        self.x.XSync(self.display, 0)

    def key_combo(self, *keys: str) -> None:
        codes = [
            self.x.XKeysymToKeycode(self.display, self.x.XStringToKeysym(k.encode()))
            for k in keys
        ]
        for code in codes:
            self.xt.XTestFakeKeyEvent(self.display, code, 1, 40)
        for code in reversed(codes):
            self.xt.XTestFakeKeyEvent(self.display, code, 0, 40)
        self.x.XSync(self.display, 0)


def win_tree() -> str:
    try:
        return subprocess.check_output(["xwininfo", "-root", "-tree"], text=True, timeout=5)
    except Exception as exc:
        return f"<xwininfo error: {exc}>"


def grab(name: str) -> None:
    try:
        ImageGrab.grab().save(SHOTS / name)
        (SHOTS / (Path(name).stem + ".txt")).write_text(win_tree())
    except Exception as exc:
        print(f"[warn] grab({name}) failed: {exc}")


def reg_add(key: str, val: str, reg_type: str, data: str) -> None:
    subprocess.run(
        ["wine", "reg", "add", key, "/v", val, "/t", reg_type, "/d", str(data), "/f"],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        check=False,
    )


def reg_delete(key: str, val: str | None = None) -> None:
    cmd = ["wine", "reg", "delete", key]
    if val:
        cmd += ["/v", val]
    cmd += ["/f"]
    subprocess.run(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, check=False)


def clear_resiliency(app: str) -> None:
    reg_delete(rf"HKCU\Software\Microsoft\Office\16.0\{app}\Resiliency")


def set_macro_security(app: str, vba_warnings: int, access_vbom: int = 1) -> None:
    key = rf"HKCU\Software\Microsoft\Office\16.0\{app}\Security"
    reg_add(key, "VBAWarnings", "REG_DWORD", str(vba_warnings))
    reg_add(key, "AccessVBOM", "REG_DWORD", str(access_vbom))


def snapshot_dumps() -> set[str]:
    users_dir = WORK / "prefix" / "drive_c" / "users"
    if not users_dir.is_dir():
        return set()
    return {str(p) for p in users_dir.rglob("*.dmp")}


def list_wine_office_procs() -> list[tuple[int, str]]:
    found = []
    for p in Path("/proc").iterdir():
        if not p.name.isdigit():
            continue
        try:
            cmdline = (p / "cmdline").read_bytes().decode("utf-8", errors="ignore").replace("\x00", " ")
        except OSError:
            continue
        up = cmdline.upper()
        for exe in ("WINWORD.EXE", "EXCEL.EXE", "POWERPNT.EXE", "CSCRIPT.EXE", "WINEDBG.EXE"):
            if exe in up:
                found.append((int(p.name), exe))
                break
    return found


def sample_proc_metrics(exe_substr: str) -> dict | None:
    for p in Path("/proc").iterdir():
        if not p.name.isdigit():
            continue
        try:
            cmdline = (p / "cmdline").read_bytes().decode("utf-8", errors="ignore").replace("\x00", " ")
        except OSError:
            continue
        if exe_substr.upper() in cmdline.upper():
            rss_kb = 0
            try:
                for line in (p / "status").read_text().splitlines():
                    if line.startswith("VmRSS:"):
                        rss_kb = int(line.split()[1])
                        break
            except OSError:
                pass
            try:
                fd_count = len(list((p / "fd").iterdir()))
            except OSError:
                fd_count = -1
            return {"pid": int(p.name), "rss_mb": round(rss_kb / 1024.0, 1), "fds": fd_count}
    return None


def kill_office_apps() -> None:
    names = ("WINWORD.EXE", "EXCEL.EXE", "POWERPNT.EXE", "cscript.exe", "winedbg.exe")
    for pid, exe in list_wine_office_procs():
        try:
            os.kill(pid, 15)
        except OSError:
            pass
    time.sleep(0.8)
    for pid, exe in list_wine_office_procs():
        try:
            os.kill(pid, 9)
        except OSError:
            pass
    for n in names:
        subprocess.run(["wineserver", "-k"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        break
    # Wait briefly then restart services cleanly for next suite if needed
    time.sleep(0.5)


def ensure_services_running() -> None:
    for svc in ("SamSs", "ClickToRunSvc"):
        subprocess.run(["wine", "sc", "start", svc], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    for svc in ("SamSs", "ClickToRunSvc"):
        for _ in range(25):
            r = subprocess.run(["wine", "sc", "query", svc], capture_output=True, text=True, errors="replace")
            if "RUNNING" in r.stdout:
                break
            time.sleep(0.5)


def parse_steps_log(path: Path) -> list[dict]:
    steps = []
    if not path.is_file():
        return steps
    raw = path.read_bytes()
    text = raw.decode("gbk", errors="replace")
    for line in text.splitlines():
        if line.startswith("STEP|"):
            parts = line.split("|", 3)
            steps.append(
                {
                    "name": parts[1] if len(parts) > 1 else "",
                    "status": parts[2] if len(parts) > 2 else "",
                    "detail": parts[3] if len(parts) > 3 else "",
                }
            )
    return steps


def inspect_wine_log(path: Path) -> dict:
    if not path.is_file():
        return {"lines": 0, "err_samples": [], "fixme_counts": {}}
    text = path.read_text(encoding="utf-8", errors="replace")
    lines = text.splitlines()
    err_counts: dict[str, int] = {}
    fixme_counts: dict[str, int] = {}
    winedbg = "Unhandled page fault" in text or "Assertion failed" in text
    for ln in lines:
        m = re.match(r"^[0-9a-f]+:(err|fixme):([a-z0-9_]+):([a-zA-Z0-9_]+)", ln)
        if m:
            kind, mod, fn = m.groups()
            key = f"{mod}:{fn}"
            if kind == "err":
                err_counts[key] = err_counts.get(key, 0) + 1
            else:
                fixme_counts[key] = fixme_counts.get(key, 0) + 1
    top_errs = sorted(err_counts.items(), key=lambda kv: -kv[1])[:12]
    top_fixmes = sorted(fixme_counts.items(), key=lambda kv: -kv[1])[:12]
    return {
        "lines": len(lines),
        "crash_signature": winedbg,
        "top_errs": top_errs,
        "top_fixmes": top_fixmes,
    }


def make_fallback_png(path: Path) -> None:
    img = Image.new("RGB", (640, 360), (245, 248, 252))
    draw = ImageDraw.Draw(img)
    draw.rectangle([20, 20, 620, 340], outline=(31, 78, 121), width=3)
    draw.rectangle([80, 120, 180, 300], fill=(68, 114, 196))
    draw.rectangle([240, 80, 340, 300], fill=(237, 125, 49))
    draw.rectangle([400, 160, 500, 300], fill=(112, 173, 71))
    img.save(path)


def verify_png(path: Path) -> dict:
    if not path.is_file():
        return {"exists": False}
    img = Image.open(path).convert("RGB")
    extrema = img.getextrema()
    non_blank = any(hi - lo > 10 for lo, hi in extrema)
    return {
        "exists": True,
        "size_bytes": path.stat().st_size,
        "dims": list(img.size),
        "non_blank": non_blank,
    }


def verify_zip_members(path: Path, expected_prefixes: list[str]) -> dict:
    if not path.is_file():
        return {"exists": False}
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
    hits = {pref: [n for n in names if n.startswith(pref)] for pref in expected_prefixes}
    return {
        "exists": True,
        "size_bytes": path.stat().st_size,
        "total_members": len(names),
        "hits": {k: len(v) for k, v in hits.items()},
    }


def verify_pdf(path: Path, tag: str) -> dict:
    if not path.is_file():
        return {"exists": False}
    prefix = SHOTS / f"pdf_{tag}"
    for old in SHOTS.glob(f"pdf_{tag}-*.png"):
        old.unlink()
    r = subprocess.run(
        ["pdftoppm", "-png", "-r", "110", "-f", "1", "-l", "3", str(path), str(prefix)],
        capture_output=True,
        text=True,
        timeout=30,
    )
    pages = sorted(SHOTS.glob(f"pdf_{tag}-*.png"))
    info = {
        "exists": True,
        "size_bytes": path.stat().st_size,
        "pdftoppm_rc": r.returncode,
        "rendered_pages": [p.name for p in pages],
        "first_page": verify_png(pages[0]) if pages else None,
    }
    return info


def run_vbs_suite(suite: str, vbs_win_path: str, timeout: int = 240, on_tick=None) -> dict:
    wine_log = RESULTS / f"{suite}.wine.log"
    steps_log = RESULTS / f"{suite}.steps.log"
    steps_log.unlink(missing_ok=True)
    dumps_before = snapshot_dumps()
    t0 = time.monotonic()
    timed_out = False
    winedbg_seen = False

    with open(wine_log, "wb") as lf:
        proc = subprocess.Popen(
            ["wine", "cscript.exe", "//nologo", vbs_win_path],
            stdout=lf,
            stderr=lf,
        )
        while proc.poll() is None:
            if on_tick:
                try:
                    on_tick()
                except Exception as exc:
                    print(f"[warn] on_tick({suite}): {exc}")
            tree = win_tree()
            if "WineDbg" in tree or '"winedbg.exe"' in tree:
                winedbg_seen = True
                grab(f"{suite}_winedbg.png")
                proc.terminate()
                break
            if time.monotonic() - t0 > timeout:
                timed_out = True
                grab(f"{suite}_timeout.png")
                proc.terminate()
                try:
                    proc.wait(timeout=5)
                except subprocess.TimeoutExpired:
                    proc.kill()
                break
            time.sleep(0.7)
        rc = proc.wait(timeout=10) if proc.poll() is None else proc.returncode

    elapsed = round(time.monotonic() - t0, 2)
    dumps_after = snapshot_dumps()
    new_dumps = sorted(dumps_after - dumps_before)
    steps = parse_steps_log(steps_log)
    wine_info = inspect_wine_log(wine_log)
    fails = [s for s in steps if s["status"] == "FAIL"]

    return {
        "suite": suite,
        "rc": rc,
        "elapsed_s": elapsed,
        "timed_out": timed_out,
        "winedbg": winedbg_seen,
        "new_dumps": new_dumps,
        "steps": steps,
        "fail_steps": len(fails),
        "wine_log": wine_info,
    }


def dismiss_office_dialogs(app_exe: str, ui: X11Input) -> None:
    tree = win_tree()
    m = re.search(
        r'"(Microsoft 尊重你的隐私 *|一起变得更好|助推你的体验|查看全新外观)"'
        rf': \("{app_exe.lower()}" .*?\)  +(\d+)x(\d+)\+(\d+)\+(\d+)',
        tree,
    )
    if m:
        title = m[1].strip()
        w, h, x, y = map(int, m.groups()[1:])
        if title == "查看全新外观":
            ui.click(x + w - 24, y + 15)
        else:
            offset = 177 if title == "一起变得更好" else 143
            ui.click(x + w - offset, y + h - 64)
        time.sleep(0.8)


def gui_reopen_doc(suite: str, app_exe: str, win_doc_path: str, sentinel: Path | None, ui: X11Input, shot_name: str) -> dict:
    app_name = {"EXCEL.EXE": "Excel", "WINWORD.EXE": "Word", "POWERPNT.EXE": "PowerPoint"}.get(app_exe.upper())
    if app_name:
        clear_resiliency(app_name)
    if sentinel:
        sentinel.unlink(missing_ok=True)
    log_path = RESULTS / f"{suite}_reopen.wine.log"
    t0 = time.monotonic()
    opened = False
    winedbg = False
    with open(log_path, "wb") as lf:
        proc = subprocess.Popen(["wine", f"{OFFICE}\\{app_exe}", win_doc_path], stdout=lf, stderr=lf)
        deadline = time.monotonic() + 55
        while time.monotonic() < deadline:
            if proc.poll() is not None:
                break
            tree = win_tree()
            if "WineDbg" in tree or '"winedbg.exe"' in tree:
                winedbg = True
                grab(f"{suite}_reopen_winedbg.png")
                break
            dismiss_office_dialogs(app_exe, ui)
            if sentinel and sentinel.is_file():
                opened = True
                time.sleep(3.5)
                break
            if not sentinel and any(f'("{app_exe.lower()}"' in ln and "1288x" in ln for ln in tree.splitlines()):
                time.sleep(6.0)
                opened = True
                break
            time.sleep(0.5)
        grab(shot_name)
        ui.key_combo("Control_L", "s")
        time.sleep(1.5)
        ui.key_combo("Alt_L", "F4")
        try:
            rc = proc.wait(timeout=12)
        except subprocess.TimeoutExpired:
            # Handle save prompt if shown
            ui.key_combo("Return")
            try:
                rc = proc.wait(timeout=8)
            except subprocess.TimeoutExpired:
                proc.terminate()
                try:
                    rc = proc.wait(timeout=5)
                except subprocess.TimeoutExpired:
                    proc.kill()
                    rc = -9
    sentinel_text = sentinel.read_text(encoding="gbk", errors="replace").strip() if sentinel and sentinel.is_file() else ""
    return {
        "rc": rc,
        "elapsed_s": round(time.monotonic() - t0, 2),
        "opened": opened,
        "winedbg": winedbg,
        "sentinel_fired": bool(sentinel and sentinel.is_file()),
        "sentinel_text": sentinel_text,
        "screenshot": shot_name,
    }


def run_security_banner_test(ui: X11Input) -> dict:
    sentinel = RESULTS / "excel_reopen_event.txt"
    sentinel.unlink(missing_ok=True)
    xlsm = OUT / "heavy_finance.xlsm"
    if not xlsm.is_file():
        return {"skipped": True, "reason": "heavy_finance.xlsm missing"}

    # Part A1: VBAWarnings = 2 (Disable all with notification)
    clear_resiliency("Excel")
    set_macro_security("Excel", vba_warnings=2, access_vbom=0)
    log_path = RESULTS / "security_banner.wine.log"
    with open(log_path, "wb") as lf:
        proc = subprocess.Popen(["wine", f"{OFFICE}\\EXCEL.EXE", r"Z:\work\out\heavy_finance.xlsm"], stdout=lf, stderr=lf)
        deadline = time.monotonic() + 35
        while time.monotonic() < deadline:
            if proc.poll() is not None:
                break
            dismiss_office_dialogs("EXCEL.EXE", ui)
            tree = win_tree()
            if any('("excel.exe"' in ln and "heavy_finance" in ln for ln in tree.splitlines()):
                time.sleep(5.0)
                break
            time.sleep(0.5)

        fired_before_click = sentinel.is_file()
        grab("security_banner.png")

        # Try clicking yellow security bar "启用内容" button if visible.
        # Scan screenshot for the typical yellow info bar color band (~255, 240..250, 170..220).
        banner_box = None
        try:
            img = Image.open(SHOTS / "security_banner.png").convert("RGB")
            w, h = img.size
            yellow_rows = []
            for y in range(100, min(h, 400)):
                hits = 0
                for x in range(10, w - 10, 4):
                    r, g, b = img.getpixel((x, y))
                    if r > 235 and g > 215 and b < 200 and r >= g:
                        hits += 1
                if hits > w // 12:
                    yellow_rows.append(y)
            if yellow_rows:
                y0, y1 = yellow_rows[0], yellow_rows[-1]
                ymid = (y0 + y1) // 2
                # Find white/gray button box inside the banner around x=260..600
                btn_xs = []
                for x in range(150, 700):
                    r, g, b = img.getpixel((x, ymid))
                    if r > 240 and g > 240 and b > 240:
                        btn_xs.append(x)
                banner_box = {"y_range": [y0, y1], "btn_x_sample": [btn_xs[0], btn_xs[-1]] if btn_xs else None}
                if btn_xs:
                    click_x = (btn_xs[0] + btn_xs[-1]) // 2
                    ui.click(click_x, ymid)
                    time.sleep(4.0)
                    grab("security_banner_after_click.png")
        except Exception as exc:
            banner_box = {"error": str(exc)}

        fired_after_click = sentinel.is_file()
        ui.key_combo("Alt_L", "F4")
        try:
            proc.wait(timeout=10)
        except subprocess.TimeoutExpired:
            ui.key_combo("Tab")
            ui.key_combo("Return")
            try:
                proc.wait(timeout=5)
            except subprocess.TimeoutExpired:
                proc.kill()

    # Part A2: Trusted Location allows auto-run while keeping VBAWarnings = 2
    sentinel.unlink(missing_ok=True)
    tl_key = r"HKCU\Software\Microsoft\Office\16.0\Excel\Security\Trusted Locations\StressTest"
    reg_add(tl_key, "Path", "REG_SZ", r"Z:\work\out")
    reg_add(tl_key, "AllowSubfolders", "REG_DWORD", "1")
    reg_add(tl_key, "Description", "REG_SZ", "Macro Stress Test Out")
    tl_res = gui_reopen_doc(
        "security_trusted_location",
        "EXCEL.EXE",
        r"Z:\work\out\heavy_finance.xlsm",
        sentinel,
        ui,
        "security_trusted_reopen.png",
    )
    reg_delete(tl_key)

    return {
        "vbawarnings_2_fired_before_click": fired_before_click,
        "banner_detected": banner_box,
        "vbawarnings_2_fired_after_click": fired_after_click,
        "trusted_location_test": tl_res,
    }


def main() -> int:
    for d in (GEN, OUT, RESULTS, SHOTS):
        d.mkdir(parents=True, exist_ok=True)
    make_fallback_png(GEN / "fallback_chart.png")

    print("Generating encoded VBA/VBS sources...")
    vba_sources.generate_all(GEN)

    req_raw = os.environ.get("STRESS_SUITES", "all").strip()
    selected = ALL_SUITES if req_raw == "all" else [s.strip() for s in req_raw.split(",") if s.strip()]
    print(f"Selected suites: {selected}")

    # Default automation policy for Suites 0-5
    for app in ("Excel", "Word", "PowerPoint"):
        set_macro_security(app, vba_warnings=1, access_vbom=1)

    ui = X11Input()
    report: dict = {"selected": selected, "suites": {}}
    any_issue = False

    # Suite 0: preflight
    if "preflight" in selected:
        print("\n=== Suite 0: preflight ===")
        res = run_vbs_suite("preflight", r"Z:\work\generated\preflight.vbs", timeout=150)
        report["suites"]["preflight"] = res
        print(f"preflight: rc={res['rc']} elapsed={res['elapsed_s']}s fails={res['fail_steps']} dumps={len(res['new_dumps'])}")
        for s in res["steps"]:
            print(f"  [{s['status']}] {s['name']}: {s['detail']}")
        if res["fail_steps"] or res["timed_out"] or res["winedbg"] or res["new_dumps"]:
            any_issue = True
        kill_office_apps()
        ensure_services_running()

    # Suite 1: excel_heavy
    if "excel_heavy" in selected:
        print("\n=== Suite 1: excel_heavy ===")
        res = run_vbs_suite("excel_heavy", r"Z:\work\generated\excel_heavy.vbs", timeout=240)
        res["artifacts"] = {
            "xlsm": verify_zip_members(OUT / "heavy_finance.xlsm", ["xl/vbaProject.bin", "xl/pivotTables/", "xl/charts/", "xl/tables/"]),
            "chart_png": verify_png(OUT / "excel_chart.png"),
            "pdf": verify_pdf(OUT / "heavy_finance.pdf", "excel_heavy"),
            "xml_exists": (OUT / "财务汇总_report.xml").is_file(),
            "csv_exists": (OUT / "明细导出_utf8.csv").is_file(),
        }
        kill_office_apps()
        ensure_services_running()
        if (OUT / "heavy_finance.xlsm").is_file():
            res["gui_reopen"] = gui_reopen_doc(
                "excel_heavy",
                "EXCEL.EXE",
                r"Z:\work\out\heavy_finance.xlsm",
                RESULTS / "excel_reopen_event.txt",
                ui,
                "excel_heavy_reopen.png",
            )
        report["suites"]["excel_heavy"] = res
        print(f"excel_heavy: rc={res['rc']} elapsed={res['elapsed_s']}s fails={res['fail_steps']} dumps={len(res['new_dumps'])}")
        for s in res["steps"]:
            print(f"  [{s['status']}] {s['name']}: {s['detail']}")
        if res["fail_steps"] or res["timed_out"] or res["winedbg"] or res["new_dumps"]:
            any_issue = True
        kill_office_apps()
        ensure_services_running()

    # Suite 2: word_heavy
    if "word_heavy" in selected:
        print("\n=== Suite 2: word_heavy ===")
        res = run_vbs_suite("word_heavy", r"Z:\work\generated\word_heavy.vbs", timeout=240)
        res["artifacts"] = {
            "docm": verify_zip_members(OUT / "heavy_report.docm", ["word/vbaProject.bin", "word/comments.xml", "word/footnotes.xml", "word/media/"]),
            "pdf": verify_pdf(OUT / "heavy_report.pdf", "word_heavy"),
        }
        kill_office_apps()
        ensure_services_running()
        if (OUT / "heavy_report.docm").is_file():
            res["gui_reopen"] = gui_reopen_doc(
                "word_heavy",
                "WINWORD.EXE",
                r"Z:\work\out\heavy_report.docm",
                RESULTS / "word_reopen_event.txt",
                ui,
                "word_heavy_reopen.png",
            )
        report["suites"]["word_heavy"] = res
        print(f"word_heavy: rc={res['rc']} elapsed={res['elapsed_s']}s fails={res['fail_steps']} dumps={len(res['new_dumps'])}")
        for s in res["steps"]:
            print(f"  [{s['status']}] {s['name']}: {s['detail']}")
        if res["fail_steps"] or res["timed_out"] or res["winedbg"] or res["new_dumps"]:
            any_issue = True
        kill_office_apps()
        ensure_services_running()

    # Suite 3: ppt_heavy
    if "ppt_heavy" in selected:
        print("\n=== Suite 3: ppt_heavy ===")
        res = run_vbs_suite("ppt_heavy", r"Z:\work\generated\ppt_heavy.vbs", timeout=240)
        res["artifacts"] = {
            "pptm": verify_zip_members(OUT / "heavy_deck.pptm", ["ppt/vbaProject.bin", "ppt/charts/", "ppt/embeddings/", "ppt/media/"]),
            "slide1_png": verify_png(OUT / "ppt_slide1.png"),
            "slide2_png": verify_png(OUT / "ppt_slide2_table.png"),
            "slide3_png": verify_png(OUT / "ppt_slide3_chart.png"),
            "pdf": verify_pdf(OUT / "heavy_deck.pdf", "ppt_heavy"),
        }
        kill_office_apps()
        ensure_services_running()
        if (OUT / "heavy_deck.pptm").is_file():
            res["gui_reopen"] = gui_reopen_doc(
                "ppt_heavy",
                "POWERPNT.EXE",
                r"Z:\work\out\heavy_deck.pptm",
                None,
                ui,
                "ppt_heavy_reopen.png",
            )
        report["suites"]["ppt_heavy"] = res
        print(f"ppt_heavy: rc={res['rc']} elapsed={res['elapsed_s']}s fails={res['fail_steps']} dumps={len(res['new_dumps'])}")
        for s in res["steps"]:
            print(f"  [{s['status']}] {s['name']}: {s['detail']}")
        if res["fail_steps"] or res["timed_out"] or res["winedbg"] or res["new_dumps"]:
            any_issue = True
        kill_office_apps()
        ensure_services_running()

    # Suite 4: cross_app_com
    if "cross_app_com" in selected:
        print("\n=== Suite 4: cross_app_com ===")
        res = run_vbs_suite("cross_app_com", r"Z:\work\generated\cross_app_com.vbs", timeout=240)
        zombies = list_wine_office_procs()
        for _ in range(40):
            if not zombies:
                break
            time.sleep(0.5)
            zombies = list_wine_office_procs()
        res["zombies_after_quit"] = zombies
        if zombies:
            chunks = []
            try:
                cmd = ["winedbg"]
                try:
                    p_proc = subprocess.run(cmd, input="info proc\nquit\n", text=True, capture_output=True, timeout=15)
                except FileNotFoundError:
                    cmd = ["wine", "winedbg"]
                    p_proc = subprocess.run(cmd, input="info proc\nquit\n", text=True, capture_output=True, timeout=15)
                proc_out = (p_proc.stdout or "") + (p_proc.stderr or "")
                chunks.append("=== info proc ===\n" + proc_out)
                m = re.search(r"^\s*([0-9a-fA-F]+)\s+\d+\s+.*'EXCEL\.EXE'", proc_out, re.M | re.I)
                if m:
                    wpid = m.group(1)
                    bt_in = f"attach 0x{wpid}\ninfo thread\nbt all\ndetach\nquit\n"
                    p_bt = subprocess.run(cmd, input=bt_in, text=True, capture_output=True, timeout=25)
                    chunks.append(f"\n=== attach 0x{wpid} ===\n" + (p_bt.stdout or "") + (p_bt.stderr or ""))
                else:
                    chunks.append("\n=== EXCEL.EXE not found in info proc ===\n")
            except Exception as exc:
                chunks.append(f"\n=== winedbg error: {exc} ===\n")
            (RESULTS / "zombie_bt.txt").write_text("".join(chunks), encoding="utf-8", errors="replace")
        res["artifacts"] = {
            "cross_docx": verify_zip_members(OUT / "cross_report.docx", ["word/document.xml", "word/media/", "word/embeddings/"]),
            "cross_docx_pdf": verify_pdf(OUT / "cross_report.pdf", "cross_word"),
            "cross_pptx": verify_zip_members(OUT / "cross_deck.pptx", ["ppt/slides/", "ppt/media/", "ppt/embeddings/"]),
            "cross_pptx_pdf": verify_pdf(OUT / "cross_deck.pdf", "cross_ppt"),
        }
        report["suites"]["cross_app_com"] = res
        print(f"cross_app_com: rc={res['rc']} elapsed={res['elapsed_s']}s fails={res['fail_steps']} zombies={zombies}")
        for s in res["steps"]:
            print(f"  [{s['status']}] {s['name']}: {s['detail']}")
        if res["fail_steps"] or res["timed_out"] or res["winedbg"] or res["new_dumps"] or zombies:
            any_issue = True
        kill_office_apps()
        ensure_services_running()

    # Suite 5: vbe_userform_gui
    if "vbe_userform_gui" in selected:
        print("\n=== Suite 5: vbe_userform_gui ===")
        for f in ("userform_visible.txt", "userform_clicked.txt", "vbe_visible.txt", "vbe_capture_done.txt"):
            (RESULTS / f).unlink(missing_ok=True)
        uf_done = {"captured": False, "vbe": False}

        def tick_vbe():
            if not uf_done["captured"] and (RESULTS / "userform_visible.txt").is_file():
                time.sleep(1.5)
                grab("userform_live.png")
                # Click the "提交并关闭" CommandButton center (y=660..697 on 587x427+346+298 form)
                tree = win_tree()
                m = re.search(r'"Office 2024 MSForms 2\.0[^"]*": \("excel\.exe".*?\)  +(\d+)x(\d+)\+(\d+)\+(\d+)', tree)
                if m:
                    w, h, x, y = map(int, m.groups())
                    cx, cy = x + int(w * 0.77), y + int(h * 0.88)
                    ui.click(cx, cy)
                    time.sleep(0.4)
                    if not (RESULTS / "userform_clicked.txt").is_file():
                        ui.click(cx, cy)
                        time.sleep(0.4)
                if not (RESULTS / "userform_clicked.txt").is_file():
                    ui.key_combo("Return")
                uf_done["captured"] = True
            if not uf_done["vbe"] and (RESULTS / "vbe_visible.txt").is_file():
                time.sleep(2.0)
                grab("vbe_ide.png")
                (RESULTS / "vbe_capture_done.txt").write_text("DONE\n")
                uf_done["vbe"] = True

        res = run_vbs_suite("vbe_userform_gui", r"Z:\work\generated\vbe_userform_gui.vbs", timeout=180, on_tick=tick_vbe)
        report["suites"]["vbe_userform_gui"] = res
        print(f"vbe_userform_gui: rc={res['rc']} elapsed={res['elapsed_s']}s fails={res['fail_steps']} uf_captured={uf_done}")
        for s in res["steps"]:
            print(f"  [{s['status']}] {s['name']}: {s['detail']}")
        if res["fail_steps"] or res["timed_out"] or res["winedbg"] or res["new_dumps"]:
            any_issue = True
        kill_office_apps()
        ensure_services_running()

    # Suite 6: security_and_endurance
    if "security_and_endurance" in selected:
        print("\n=== Suite 6: security_and_endurance ===")
        sec_res = run_security_banner_test(ui)
        kill_office_apps()
        ensure_services_running()

        # Part B: Endurance loop with RSS/FD sampling
        set_macro_security("Excel", vba_warnings=1, access_vbom=1)
        samples = []
        last_sample = [0.0]

        def tick_endurance():
            now = time.monotonic()
            if now - last_sample[0] >= 3.0:
                m = sample_proc_metrics("EXCEL.EXE")
                if m:
                    m["t"] = round(now, 1)
                    samples.append(m)
                last_sample[0] = now

        end_res = run_vbs_suite("endurance", r"Z:\work\generated\endurance.vbs", timeout=240, on_tick=tick_endurance)
        end_res["resource_samples"] = samples
        report["suites"]["security_and_endurance"] = {"security": sec_res, "endurance": end_res}
        print(f"security: {json.dumps(sec_res, ensure_ascii=False)}")
        print(f"endurance: rc={end_res['rc']} elapsed={end_res['elapsed_s']}s fails={end_res['fail_steps']} samples={len(samples)}")
        if samples:
            print(f"  RSS: start={samples[0]['rss_mb']}MB end={samples[-1]['rss_mb']}MB max={max(s['rss_mb'] for s in samples)}MB")
            print(f"  FDs: start={samples[0]['fds']} end={samples[-1]['fds']} max={max(s['fds'] for s in samples)}")
        if end_res["fail_steps"] or end_res["timed_out"] or end_res["winedbg"] or end_res["new_dumps"]:
            any_issue = True
        kill_office_apps()

    # Write JSON report
    (RESULTS / "report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    # Write concise Markdown summary
    md = ["# Office 2024 Heavy Macro Stress Report", ""]
    for sname, sdata in report["suites"].items():
        if sname == "security_and_endurance":
            md.append(f"## {sname}")
            md.append(f"- Security banner: `{json.dumps(sdata['security'], ensure_ascii=False)}`")
            ed = sdata["endurance"]
            md.append(f"- Endurance: rc={ed['rc']}, elapsed={ed['elapsed_s']}s, fails={ed['fail_steps']}, dumps={len(ed['new_dumps'])}")
            for st in ed["steps"]:
                md.append(f"  - [{st['status']}] `{st['name']}`: {st['detail']}")
        else:
            md.append(f"## {sname}")
            md.append(f"- rc={sdata['rc']}, elapsed={sdata['elapsed_s']}s, timed_out={sdata['timed_out']}, winedbg={sdata['winedbg']}, fails={sdata['fail_steps']}, dumps={len(sdata['new_dumps'])}")
            for st in sdata["steps"]:
                md.append(f"  - [{st['status']}] `{st['name']}`: {st['detail']}")
            if sdata.get("wine_log", {}).get("top_errs"):
                md.append(f"- Top Wine err: `{sdata['wine_log']['top_errs'][:5]}`")
        md.append("")
    (RESULTS / "report.md").write_text("\n".join(md), encoding="utf-8")
    print(f"\nReport written to {RESULTS / 'report.json'} and {RESULTS / 'report.md'}")
    return 1 if any_issue else 0


if __name__ == "__main__":
    sys.exit(main())
