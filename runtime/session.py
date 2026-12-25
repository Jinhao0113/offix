"""Share one Home prefix, display and wineserver between desktop launch requests."""
import fcntl
import json
import os
from pathlib import Path
import socket
import subprocess
import sys
import time
from urllib.parse import unquote, urlparse

OFFICE = r"C:\Program Files\Microsoft Office\root\Office16"
APPS = {"word": "WINWORD", "excel": "EXCEL", "powerpoint": "POWERPNT"}
TYPES = {
    "word": "doc docx docm dot dotx dotm rtf odt",
    "excel": "xls xlsx xlsm xlsb xlt xltx xltm csv ods",
    "powerpoint": "ppt pptx pptm pps ppsx ppsm pot potx potm odp",
}
EXTENSIONS = {ext: app for app, types in TYPES.items() for ext in types.split()}
SOCKET = Path(".office-session.sock")
MAX_PACKET = 65536


def resolve_input_path(cwd: str, name: str) -> Path:
    """Resolve either a local path or a file:// URI."""
    if name.startswith("file://"):
        parsed = urlparse(name)
        if parsed.netloc not in ("", "localhost"):
            raise ValueError(f"Unsupported remote URI: {name}")
        return Path(unquote(parsed.path))
    if "://" in name:
        raise ValueError(f"Unsupported URI scheme: {name}")
    return Path(cwd) / name


def documents(cwd, mode, files):
    if mode == "open" and not files:
        raise ValueError("open requires at least one file")
    groups = {}
    for name in files:
        path = resolve_input_path(cwd, name)
        app = mode if mode != "open" else EXTENSIONS.get(path.suffix[1:].lower())
        if app not in APPS:
            raise ValueError(f"Unsupported document type: {name}")
        if not path.is_file():
            raise ValueError(f"File not found: {path}")
        groups.setdefault(app, []).append(os.path.abspath(path))
    return groups or {mode: []}


def current_display_id():
    return (
        os.environ.get("OFFICE_DISPLAY_ID")
        or os.environ.get("WAYLAND_DISPLAY")
        or os.environ.get("DISPLAY")
    )


def request(profile, cwd, mode, *files):
    activation_token = os.environ.get("XDG_ACTIVATION_TOKEN") or ""
    payload = json.dumps(
        [current_display_id(), documents(cwd, mode, files), activation_token],
        ensure_ascii=False,
    ).encode()
    if len(payload) > MAX_PACKET:
        raise ValueError("Too many file paths for one launch")

    # FD 9 is shared with the waiting shell. A successful flock survives this
    # helper's exit. A simultaneous launch can arrive before wineboot finishes.
    deadline = time.monotonic() + 45
    profile = Path(profile).absolute()
    while True:
        try:
            fcntl.flock(9, fcntl.LOCK_EX | fcntl.LOCK_NB)
            print(payload.decode())
            return
        except BlockingIOError:
            if time.monotonic() >= deadline:
                raise ValueError("Office profile busy or desktop session not responding")
        with socket.socket(socket.AF_UNIX, socket.SOCK_SEQPACKET) as client:
            client.settimeout(5)
            try:
                os.chdir(profile)
                client.connect(str(SOCKET))
            except (FileNotFoundError, ConnectionRefusedError):
                time.sleep(0.15)
                continue
            client.sendall(payload)
            reply = client.recv(4096)
            if reply != b"ok":
                raise ValueError(reply.decode() or "Office session closed during launch")
            return


def launch(packet, processes):
    parsed = json.loads(packet)
    if not isinstance(parsed, list) or len(parsed) not in (2, 3):
        raise ValueError("Invalid Office request")
    display = parsed[0]
    groups = parsed[1]
    activation_token = parsed[2] if len(parsed) == 3 and isinstance(parsed[2], str) else ""
    if display != current_display_id():
        raise ValueError("Office is already running on a different display")
    if not isinstance(groups, dict) or not groups:
        raise ValueError("Invalid Office request")
    commands = []
    for app, paths in groups.items():
        if app not in APPS or not isinstance(paths, list):
            raise ValueError("Invalid Office application")
        command = ["wine", f"{OFFICE}\\{APPS[app]}.EXE"]
        for path in paths:
            if not isinstance(path, str) or not path.startswith("/") or "\\" in path:
                raise ValueError(f"Invalid Office path: {path}")
            if not os.path.isfile(path):
                raise ValueError(f"File not visible inside the Office session: {path}")
            command.append("Z:" + path.replace("/", "\\"))
        commands.append(command)
    env = os.environ.copy()
    if activation_token:
        env["XDG_ACTIVATION_TOKEN"] = activation_token
    for command in commands:
        processes.append(subprocess.Popen(command, env=env))


def serve(initial):
    processes = []
    status = 0
    SOCKET.unlink(missing_ok=True)
    with socket.socket(socket.AF_UNIX, socket.SOCK_SEQPACKET) as server:
        server.bind(str(SOCKET))
        try:
            server.listen()
            server.settimeout(0.3)
            launch(initial, processes)
            while processes:
                try:
                    conn, _ = server.accept()
                except socket.timeout:
                    for proc in processes.copy():
                        if proc.poll() is not None:
                            status = status or proc.returncode
                            processes.remove(proc)
                    continue
                with conn:
                    conn.settimeout(3)
                    try:
                        packet = conn.recv(MAX_PACKET + 1)
                        if len(packet) > MAX_PACKET:
                            raise ValueError("Office request too large")
                        launch(packet, processes)
                        conn.sendall(b"ok")
                    except (ValueError, TypeError, OSError) as exc:
                        try:
                            conn.sendall(str(exc).encode())
                        except OSError:
                            continue
        finally:
            SOCKET.unlink(missing_ok=True)
    return status


if __name__ == "__main__":
    try:
        if sys.argv[1] == "request":
            request(*sys.argv[2:])
        elif sys.argv[1] == "serve":
            sys.exit(serve(sys.argv[2]))
    except (ValueError, OSError) as exc:
        sys.exit(f"Office 2024: {exc}")
