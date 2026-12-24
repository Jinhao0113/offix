# Boundaries and Known Limitations

This document defines the exact scope, licensing boundaries, and technical limitations of **Office 2024 on Linux**.

## 1. Licensing & Activation Boundaries

- **Genuine License Required**: This project does **not** bypass, crack, or emulate Microsoft licensing or cryptography. Editing documents in Office Home 2024 requires a valid retail **Home 2024** license redeemed at <https://setup.office.com> and bound to your personal Microsoft account.
- **LTSC / KMS Cannot Unlock Edit Mode**: Earlier research (archived in `research/` and documented in [RESEARCH.md](../RESEARCH.md)) confirmed that `wbemprox` + `sppc` + KMS v6 allows `OSPP.VBS /dstatus` to report `---LICENSED---` under Wine. However, Office 2024 LTSC applications call `Mso30win32client.dll!AuthenticateStorage` -> `SLSetAuthenticationData` expecting an RSA-2048 mutual-authentication signature from Microsoft's `sppsvc.exe` private key. This repo intentionally returns `SL_E_NOT_SUPPORTED` rather than fabricating private-key authentication, so LTSC remains read-only under Wine.
- **No Proprietary Assets Redistributed**: Neither Office installation media, MSXML6, Edge WebView2, Wine Gecko, nor extracted `.png`/`.ico` Office icons are committed to this repository. Everything is downloaded from official upstream URLs with SHA-256 verification or extracted locally from your own installed Office prefix.

## 2. Supported Environment

- **Architecture**: `x86_64` Linux (WoW64 Wine built with `--enable-archs=i386,x86_64`).
- **Primary Tested OS**: Ubuntu 26.04 LTS (GNOME on Wayland/XWayland, Yaru icon theme).
- **Display Server**: Requires a local X11 or XWayland `DISPLAY` socket (pure Wayland without XWayland is not supported).
- **Package Installer**: `scripts/install-deps.sh` automates `apt-get` on Debian/Ubuntu. Other distributions (Fedora, Arch, etc.) are supported if equivalent Wine build and runtime dependencies are installed manually and `./install.sh --skip-deps` is passed.

## 3. Application Scope & Known Technical Trade-offs

| Area | Status / Boundary |
|---|---|
| **Word / Excel / PowerPoint (Home 2024 Current `16.0.20625.20262`, zh-CN)** | Supported. Uses OneAuth + Edge WebView2 159 for Microsoft account sign-in. |
| **Outlook / Access / OneNote / Publisher** | Not targeted or verified. |
| **Interactive Account Verification** | Automated probes stop at the Microsoft personal account verification page; final cloud vNext license issuance and full edit-mode unlock require interactive sign-in with an entitled account. |
| **Hardware Acceleration** | Disabled (`DisableHardwareAcceleration=1`, `RenderTechnology=1`, `FakeTerminalServer=1`) to avoid black canvases in Word and PowerPoint under Wine. |
| **Font Rendering** | Forced grayscale antialiasing (`fontconfig-grayscale.conf` + `FontSmoothingType=1`) and cloud font preview cache (`PreviewFont`) removed at launch to avoid Wine `win32u` subpixel glyph crashes and `font_lock` deadlocks. |
| **External Links (`xdg-open`)** | Sandboxed via `runtime/sandbox-xdg-open` (logged to stderr instead of launching host Chrome inside `bwrap`, avoiding AppArmor zygote crashes). |
| **DirectComposition WebView2 Hosting** | `kernelbase!SetEnvironmentVariableW` ignores `COREWEBVIEW2_HOSTING_MODE_WINDOW_TO_VISUAL` so the Help sidebar falls back to standard windowed `HWND` hosting. |
| **File Dialogs & File Manager** | Native Ubuntu `xdg-desktop-portal` `FileChooser` and Nautilus via `runtime/host-ui-bridge.py` (localhost token-authenticated IPC). Switchable to `auto` or `wine` via `office2024 winecfg` or `OFFICE_FILE_DIALOG_MODE`. |
| **HiDPI Scaling** | Auto-detected from `Xft.dpi` / GNOME settings, clamped to `96..192` DPI by default (`OFFICE_DPI` overrides; `OFFICE_DPI_UNSAFE=1` lifts cap). |
| **CJK Input Methods** | XIM / IBus forwarded with `UseXIM=Y` and `InputStyle=overthespot`. |
| **Non-`$HOME` Files** | Sub-mounts inside `$HOME`, `/run/media/$USER/*`, `/media/$USER/*`, `/mnt/*`, XDG symlink targets, and parent directories of files passed on the CLI are automatically bound into the sandbox. |
