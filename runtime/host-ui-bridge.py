#!/usr/bin/python3
"""Host-side native Ubuntu file manager & xdg-desktop-portal FileChooser bridge.

Listens on 127.0.0.1:0 with per-session token authentication and handles
newline-delimited JSON RPC requests from Wine's patched comdlg32.dll and
explorer.exe inside the bwrap sandbox.
"""

from __future__ import annotations

import argparse
import hmac
import json
import os
import re
import socketserver
import subprocess
import sys
import threading
import uuid
from pathlib import Path
from typing import Any

import gi

gi.require_version("Gio", "2.0")
gi.require_version("GLib", "2.0")
from gi.repository import Gio, GLib


_PREFIX_USER_FOLDER_RE = re.compile(
    r"^/work/prefix/drive_c/users/[^/]+/(Documents|Desktop|Downloads|Pictures|My Documents)(/.*)?$",
    re.IGNORECASE,
)

_PREFIX_FOLDER_MAP = {
    "documents": ("XDG_DOCUMENTS_DIR", "Documents"),
    "my documents": ("XDG_DOCUMENTS_DIR", "Documents"),
    "desktop": ("XDG_DESKTOP_DIR", "Desktop"),
    "downloads": ("XDG_DOWNLOAD_DIR", "Downloads"),
    "pictures": ("XDG_PICTURES_DIR", "Pictures"),
}


def _read_xdg_user_dirs(host_home: str) -> dict[str, str]:
    """Read localized XDG user directories from $HOME/.config/user-dirs.dirs."""
    cfg = os.path.join(host_home, ".config", "user-dirs.dirs")
    out: dict[str, str] = {}
    if not os.path.isfile(cfg):
        return out
    try:
        with open(cfg, encoding="utf-8", errors="replace") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                key, val = line.split("=", 1)
                key = key.strip()
                val = val.strip().strip('"').replace("$HOME", host_home)
                if val.startswith("/"):
                    out[key] = os.path.normpath(val)
    except OSError:
        pass
    return out


def _resolve_host_user_folder(host_home: str, folder_key: str) -> str:
    xdg_dirs = _read_xdg_user_dirs(host_home)
    xdg_key, english_sub = _PREFIX_FOLDER_MAP.get(folder_key, ("", ""))
    if xdg_key:
        candidate = xdg_dirs.get(xdg_key)
        if candidate and os.path.isdir(candidate):
            return candidate
    if english_sub:
        candidate = os.path.join(host_home, english_sub)
        if os.path.isdir(candidate):
            return candidate
    return host_home


def _normalize_posix(path: str) -> str:
    if not path:
        return ""
    norm = path.replace("\\", "/")
    if norm != "/" and norm.endswith("/"):
        norm = norm.rstrip("/")
    return norm


def sandbox_to_host(
    path: str,
    sandbox_work: str,
    host_home: str,
    *,
    is_initial_folder: bool = False,
) -> str:
    """Translate a sandbox Unix path to a host Unix path."""
    if not path:
        if is_initial_folder:
            return _resolve_host_user_folder(host_home, "documents")
        return ""

    norm = _normalize_posix(path)
    work_root = _normalize_posix(os.path.abspath(sandbox_work))

    if norm == "/work":
        return work_root
    if norm.startswith("/work/"):
        host_path = os.path.join(work_root, norm[6:])
    else:
        host_path = norm

    if is_initial_folder:
        m = _PREFIX_USER_FOLDER_RE.match(norm)
        if m and not m.group(2):
            folder_key = m.group(1).lower()
            # Only redirect if the prefix folder is missing or empty so we
            # don't hide real files explicitly stored inside the prefix.
            try:
                prefix_has_entries = os.path.isdir(host_path) and any(
                    not name.startswith(".") for name in os.listdir(host_path)
                )
            except OSError:
                prefix_has_entries = False
            if not prefix_has_entries:
                return _resolve_host_user_folder(host_home, folder_key)

    return host_path


def host_to_sandbox(path: str, sandbox_work: str, host_home: str) -> str:
    """Translate a host Unix path back to the sandbox Unix path."""
    if not path:
        return ""
    real = os.path.abspath(path)
    work_root = os.path.abspath(sandbox_work)
    if real == work_root:
        return "/work"
    if real.startswith(work_root + os.sep):
        rel = real[len(work_root) + 1 :]
        return "/work/" + rel.replace(os.sep, "/")
    # Host $HOME is bind-mounted 1:1 into bwrap.
    _ = host_home
    return real


def normalize_filter_patterns(raw_patterns: list[str] | str) -> list[str]:
    """Normalize Windows filter glob specs (e.g. '*.docx;*.doc', '*.*') for Portal."""
    if isinstance(raw_patterns, str):
        items = raw_patterns.split(";")
    else:
        items = []
        for entry in raw_patterns:
            items.extend(str(entry).split(";"))

    out: list[str] = []
    seen: set[str] = set()
    for item in items:
        pat = item.strip()
        if not pat:
            continue
        if pat == "*.*":
            pat = "*"
        if pat not in seen:
            seen.add(pat)
            out.append(pat)
    return out


def build_portal_filters(
    filters: list[dict[str, Any]],
) -> list[tuple[str, list[tuple[int, str]]]]:
    """Build xdg-desktop-portal a(sa(us)) filter tuples."""
    out: list[tuple[str, list[tuple[int, str]]]] = []
    for entry in filters:
        name = str(entry.get("name", "")).strip() or "All Files"
        patterns = normalize_filter_patterns(entry.get("patterns", []))
        if not patterns:
            patterns = ["*"]
        out.append((name, [(0, pat) for pat in patterns]))
    return out


def match_filter_index(
    filters: list[dict[str, Any]],
    selected_filter: Any,
) -> int:
    """Match a Portal current_filter tuple back to the original 0-based filter index."""
    if not selected_filter or not filters:
        return -1
    if isinstance(selected_filter, (tuple, list)) and len(selected_filter) == 2:
        sel_name = str(selected_filter[0])
        sel_pats = tuple(
            str(p[1]) if isinstance(p, (tuple, list)) and len(p) == 2 else str(p)
            for p in (selected_filter[1] or [])
        )
    else:
        return -1

    portal_filters = build_portal_filters(filters)
    for idx, (name, pats) in enumerate(portal_filters):
        if name == sel_name and tuple(p for _, p in pats) == sel_pats:
            return idx
    for idx, (name, _pats) in enumerate(portal_filters):
        if name == sel_name:
            return idx
    return -1


def strip_mnemonic(text: str) -> str:
    """Remove Windows '&' accelerator markers while preserving '&&'."""
    if not text:
        return ""
    out: list[str] = []
    i = 0
    while i < len(text):
        ch = text[i]
        if ch == "&":
            if i + 1 < len(text) and text[i + 1] == "&":
                out.append("&")
                i += 2
            else:
                i += 1
        else:
            out.append(ch)
            i += 1
    return "".join(out)


class BridgeState:
    def __init__(self, sandbox_work: str, host_home: str, token: str) -> None:
        self.sandbox_work = os.path.abspath(sandbox_work)
        self.host_home = os.path.abspath(host_home)
        self.token = token

    def open_folder(self, req: dict[str, Any]) -> dict[str, Any]:
        raw_path = str(req.get("path") or "")
        raw_select = str(req.get("select") or "")

        host_select = (
            sandbox_to_host(raw_select, self.sandbox_work, self.host_home)
            if raw_select
            else ""
        )
        host_path = (
            sandbox_to_host(raw_path, self.sandbox_work, self.host_home)
            if raw_path
            else ""
        )

        use_select = bool(host_select and os.path.exists(host_select))
        target_dir = (
            host_path
            if (host_path and os.path.exists(host_path))
            else self.host_home
        )

        try:
            bus = Gio.bus_get_sync(Gio.BusType.SESSION, None)
            if use_select:
                uri = GLib.filename_to_uri(os.path.abspath(host_select), None)
                bus.call_sync(
                    "org.freedesktop.FileManager1",
                    "/org/freedesktop/FileManager1",
                    "org.freedesktop.FileManager1",
                    "ShowItems",
                    GLib.Variant("(ass)", ([uri], "")),
                    None,
                    Gio.DBusCallFlags.NONE,
                    10000,
                    None,
                )
            else:
                uri = GLib.filename_to_uri(os.path.abspath(target_dir), None)
                bus.call_sync(
                    "org.freedesktop.FileManager1",
                    "/org/freedesktop/FileManager1",
                    "org.freedesktop.FileManager1",
                    "ShowFolders",
                    GLib.Variant("(ass)", ([uri], "")),
                    None,
                    Gio.DBusCallFlags.NONE,
                    10000,
                    None,
                )
            return {"status": "ok"}
        except Exception as dbus_exc:
            # Fallback to launching nautilus directly.
            try:
                cmd = (
                    ["nautilus", "--select", os.path.abspath(host_select)]
                    if use_select
                    else ["nautilus", os.path.abspath(target_dir)]
                )
                subprocess.Popen(
                    cmd,
                    stdin=subprocess.DEVNULL,
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    start_new_session=True,
                )
                return {"status": "ok"}
            except Exception as spawn_exc:
                return {
                    "status": "error",
                    "message": f"FileManager1 failed ({dbus_exc}); nautilus failed ({spawn_exc})",
                }

    def file_dialog(self, req: dict[str, Any]) -> dict[str, Any]:
        mode = str(req.get("mode") or "open").lower()
        if mode not in ("open", "save", "folder"):
            return {"status": "fallback", "reason": f"unsupported mode: {mode}"}

        title = str(req.get("title") or "")
        if not title:
            title = (
                "选择文件夹"
                if mode == "folder"
                else ("保存文件" if mode == "save" else "打开文件")
            )
        accept_label = strip_mnemonic(str(req.get("accept_label") or ""))
        parent_window = str(req.get("parent_window") or "")
        multiple = bool(req.get("multiple", False))
        raw_folder = str(req.get("current_folder") or "")
        current_name = str(req.get("current_name") or "")
        filters = req.get("filters") or []
        if not isinstance(filters, list):
            filters = []
        current_filter_index = req.get("current_filter_index", -1)
        try:
            current_filter_index = int(current_filter_index)
        except (TypeError, ValueError):
            current_filter_index = -1
        has_custom_controls = bool(req.get("has_custom_controls", False))
        allow_fallback_switch = bool(req.get("allow_fallback_switch", True))

        host_folder = sandbox_to_host(
            raw_folder,
            self.sandbox_work,
            self.host_home,
            is_initial_folder=True,
        )
        if not host_folder or not os.path.isdir(host_folder):
            host_folder = self.host_home

        ctx = GLib.MainContext.new()
        loop = GLib.MainLoop.new(ctx, False)
        ctx.push_thread_default()
        sub_id = 0
        bus: Gio.DBusConnection | None = None
        outcome: dict[str, Any] = {"status": "fallback", "reason": "no response"}

        try:
            bus = Gio.bus_get_sync(Gio.BusType.SESSION, None)
            unique_name = bus.get_unique_name()
            if not unique_name:
                return {"status": "fallback", "reason": "missing D-Bus unique name"}
            sender = unique_name.lstrip(":").replace(".", "_")
            handle_token = f"office_{uuid.uuid4().hex}"
            request_path = (
                f"/org/freedesktop/portal/desktop/request/{sender}/{handle_token}"
            )

            options: dict[str, GLib.Variant] = {
                "handle_token": GLib.Variant("s", handle_token),
                "modal": GLib.Variant("b", True),
            }
            if accept_label:
                options["accept_label"] = GLib.Variant("s", accept_label)
            if mode == "folder":
                options["directory"] = GLib.Variant("b", True)
            if mode == "open" and multiple:
                options["multiple"] = GLib.Variant("b", True)
            if host_folder and os.path.isdir(host_folder):
                options["current_folder"] = GLib.Variant(
                    "ay", os.fsencode(os.path.abspath(host_folder)) + b"\x00"
                )
            if mode == "save" and current_name:
                options["current_name"] = GLib.Variant("s", current_name)

            portal_filters = build_portal_filters(filters) if mode != "folder" else []
            if portal_filters:
                options["filters"] = GLib.Variant("a(sa(us))", portal_filters)
                if 0 <= current_filter_index < len(portal_filters):
                    options["current_filter"] = GLib.Variant(
                        "(sa(us))", portal_filters[current_filter_index]
                    )

            if allow_fallback_switch:
                label = "高级选项" if has_custom_controls else "对话框模式"
                choices = [
                    (
                        "wine_dialog_action",
                        label,
                        [
                            ("native", "使用 Ubuntu 文件管理器"),
                            (
                                "fallback",
                                "切换到 Windows 高级对话框（含加密/PDF 等扩展选项）",
                            ),
                        ],
                        "native",
                    )
                ]
                options["choices"] = GLib.Variant("a(ssa(ss)s)", choices)

            def on_response(
                _conn: Gio.DBusConnection,
                _sender_name: str,
                _obj_path: str,
                _iface_name: str,
                _sig_name: str,
                parameters: GLib.Variant,
            ) -> None:
                nonlocal outcome
                try:
                    code, results = parameters.unpack()
                    if code == 0:
                        advanced = ("wine_dialog_action", "fallback") in results.get("choices", [])
                        if advanced and mode != "save":
                            outcome = {"status": "fallback", "reason": "user selected fallback"}
                            return
                        uris = results.get("uris", []) or []
                        paths: list[str] = []
                        for uri in uris:
                            filename, _hostname = GLib.filename_from_uri(uri)
                            if filename:
                                paths.append(
                                    host_to_sandbox(
                                        filename, self.sandbox_work, self.host_home
                                    )
                                )
                        if not paths:
                            outcome = {"status": "fallback" if advanced else "cancel"}
                            return
                        matched_idx = match_filter_index(
                            filters, results.get("current_filter")
                        )
                        outcome = {
                            "status": "advanced" if advanced else "ok",
                            "paths": paths,
                            "filter_index": matched_idx,
                        }
                    # The GTK portal reports Escape as 2 with an empty URI list.
                    # Closing the chooser must not reopen the Wine dialog.
                    elif code == 1 or (code == 2 and results.get("uris") == []):
                        outcome = {"status": "cancel"}
                    else:
                        outcome = {
                            "status": "fallback",
                            "reason": f"portal response code {code}",
                        }
                except Exception as exc:
                    outcome = {"status": "fallback", "reason": str(exc)}
                finally:
                    loop.quit()

            sub_id = bus.signal_subscribe(
                "org.freedesktop.portal.Desktop",
                "org.freedesktop.portal.Request",
                "Response",
                request_path,
                None,
                Gio.DBusSignalFlags.NONE,
                on_response,
            )

            method = "SaveFile" if mode == "save" else "OpenFile"
            res = bus.call_sync(
                "org.freedesktop.portal.Desktop",
                "/org/freedesktop/portal/desktop",
                "org.freedesktop.portal.FileChooser",
                method,
                GLib.Variant("(ssa{sv})", (parent_window, title, options)),
                GLib.VariantType("(o)"),
                Gio.DBusCallFlags.NONE,
                15000,
                None,
            )
            returned_path = res.unpack()[0]
            if returned_path != request_path:
                bus.signal_unsubscribe(sub_id)
                sub_id = bus.signal_subscribe(
                    "org.freedesktop.portal.Desktop",
                    "org.freedesktop.portal.Request",
                    "Response",
                    returned_path,
                    None,
                    Gio.DBusSignalFlags.NONE,
                    on_response,
                )

            loop.run()
            return outcome
        except Exception as exc:
            return {"status": "fallback", "reason": str(exc)}
        finally:
            if bus is not None and sub_id:
                try:
                    bus.signal_unsubscribe(sub_id)
                except Exception:
                    pass
            ctx.pop_thread_default()


class BridgeServer(socketserver.ThreadingTCPServer):
    allow_reuse_address = True
    daemon_threads = True

    def __init__(
        self,
        server_address: tuple[str, int],
        handler_cls: type[socketserver.BaseRequestHandler],
        state: BridgeState,
    ) -> None:
        self.state = state
        super().__init__(server_address, handler_cls)


class BridgeHandler(socketserver.StreamRequestHandler):
    def handle(self) -> None:
        state: BridgeState = self.server.state  # type: ignore[attr-defined]
        try:
            raw = self.rfile.readline(1024 * 1024)
            if not raw:
                return
            req = json.loads(raw.decode("utf-8"))
            if not isinstance(req, dict):
                self._send({"status": "error", "message": "invalid request"})
                return
            token = str(req.get("token") or "")
            if not hmac.compare_digest(token, state.token):
                self._send({"status": "error", "message": "unauthorized"})
                return
            op = str(req.get("op") or "")
            if op == "ping":
                self._send({"status": "ok"})
            elif op == "open_folder":
                self._send(state.open_folder(req))
            elif op == "file_dialog":
                self._send(state.file_dialog(req))
            else:
                self._send({"status": "error", "message": f"unknown op: {op}"})
        except Exception as exc:
            try:
                self._send({"status": "error", "message": str(exc)})
            except Exception:
                pass

    def _send(self, payload: dict[str, Any]) -> None:
        data = (json.dumps(payload, ensure_ascii=False) + "\n").encode("utf-8")
        self.wfile.write(data)
        self.wfile.flush()


def main() -> int:
    parser = argparse.ArgumentParser(description="Host UI bridge for Wine")
    parser.add_argument("--sandbox-work", required=True)
    parser.add_argument("--host-home", required=True)
    parser.add_argument("--port-file", required=True)
    parser.add_argument("--token-file", required=True)
    args = parser.parse_args()

    token = Path(args.token_file).read_text(encoding="utf-8").strip()
    if not token:
        print("host-ui-bridge: empty token", file=sys.stderr)
        return 1

    state = BridgeState(args.sandbox_work, args.host_home, token)
    with BridgeServer(("127.0.0.1", 0), BridgeHandler, state) as server:
        port = server.server_address[1]
        port_file = Path(args.port_file)
        tmp = port_file.with_suffix(".tmp")
        tmp.write_text(f"{port}\n", encoding="utf-8")
        os.replace(tmp, port_file)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
