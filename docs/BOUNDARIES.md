# Boundaries and Known Limitations

This document defines the exact scope, licensing boundaries, runtime addon policy, and technical limitations of **Offix (Office 2024 on Linux)**.

## 1. Licensing & Activation Boundaries

- **Genuine License Required**: This project does **not** bypass, crack, or emulate Microsoft licensing or cryptography. Editing documents requires a genuine **Microsoft 365** subscription or a valid retail **Office Home 2024** license (redeemed at <https://setup.office.com>) bound to your Microsoft account. Because the installed Current-channel Click-to-Run build shares the OneAuth / cloud vNext licensing path across Current-channel SKUs, signing in with a Microsoft 365 account activates and displays the Microsoft 365 subscription directly.
- **LTSC / KMS Cannot Unlock Edit Mode**: Earlier research (archived in `research/` and documented in [RESEARCH.md](../RESEARCH.md)) confirmed that `wbemprox` + `sppc` + KMS v6 allows `OSPP.VBS /dstatus` to report `---LICENSED---` under Wine. However, Office 2024 LTSC applications call `Mso30win32client.dll!AuthenticateStorage` -> `SLSetAuthenticationData` expecting an RSA-2048 mutual-authentication signature from Microsoft's `sppsvc.exe` private key. This repo intentionally returns `SL_E_NOT_SUPPORTED` rather than fabricating private-key authentication, so LTSC remains read-only under Wine.
- **No Proprietary Assets Redistributed**: Neither Office installation media, MSXML6, Edge WebView2, Wine Gecko, nor extracted `.png`/`.ico` Office icons are committed to this repository. Everything is downloaded from official upstream URLs with SHA-256 verification or extracted locally from your own installed Office prefix.

## 2. Offline-Clean Gecko & Mono Policy

- **No Automatic Downloads or Implicit Installs**: `offix-wine` completely removes `dlls/appwiz.cpl/addons.c`, all Gecko/Mono download URLs, progress/error dialogs, and implicit `~/.cache/wine` MSI auto-installation. Running `control.exe appwiz.cpl install_gecko` or `install_mono` logs a warning and exits immediately with no UI prompt or network request.
- **Explicit Local Provisioning Preserved**: `mshtml` retains `find_wine_gecko_reg()`, `find_wine_gecko_datadir()`, and `find_wine_gecko_unix()`. Office 2024 explicitly mounts its SHA-256 verified Wine Gecko 2.47.4 (`manifests/runtimes.sha256`) and registers `HKLM\Software\Wine\MSHTML\2.47.4\GeckoPath = Z:\gecko`.
- **Other Wine Prefixes**: Any non-Office prefix using `offix-wine` that requires Gecko or Mono will not auto-download them and must provide local paths or explicit installation manually.

## 3. Supported Environment

- **Architecture**: `x86_64` Linux (WoW64 Wine built with `--enable-archs=i386,x86_64`).
- **Primary Tested OS**: Ubuntu 26.04 LTS (GNOME on native Wayland, Yaru icon theme).
- **Display Server**: Native **Wayland** (`winewayland.drv`) by default — runs directly against a local Wayland socket (`WAYLAND_DISPLAY`) without mounting `/tmp/.X11-unix` or requiring XWayland. Switchable persistently between `Wayland`, `Auto`, and `X11 / XWayland` in `office2024 winecfg` or per-run via `OFFICE_DISPLAY_BACKEND=wayland|auto|x11`.
- **Package Installer, Prebuilt Releases & Build Sysroot**: By default, `install.sh` downloads a prebuilt, stripped, relocatable `offix-wine` tarball from `Jinhao0113/offix-wine` Releases (built on Ubuntu 24.04, compatible with glibc >= 2.39 such as Ubuntu 24.04+/26.04+, Debian 13+, Fedora 40+, and Arch) via `scripts/fetch-wine.sh` and installs runtime packages only (`scripts/install-deps.sh --runtime-only`). Passing `--build-wine` installs build dependencies and compiles from the `wine/` submodule (including automatic `libxkbregistry-dev` sysroot fallback on Debian/Ubuntu if headers are missing). Other distributions are supported with manually installed dependencies and `./install.sh --skip-deps`.

## 4. Application Scope & Known Technical Trade-offs

| Area | Status / Boundary |
|---|---|
| **Word / Excel / PowerPoint (Current `16.0.20625.20262`, zh-CN)** | Supported for **Microsoft 365** subscriptions and **Home 2024 Retail** licenses via OneAuth + Edge WebView2 159 cloud vNext sign-in. |
| **Outlook / Access / OneNote / Publisher** | Not targeted or verified. |
| **Interactive Account Verification** | Automated probes stop at the Microsoft personal account verification page; interactive sign-in with an active Microsoft 365 account has been verified to recognize the subscription and unlock editing. |
| **Hardware Acceleration** | Disabled (`DisableHardwareAcceleration=1`, `RenderTechnology=1`, `FakeTerminalServer=1`) to avoid black canvases in Word and PowerPoint under Wine. |
| **Typography (DirectWrite / FreeType)** | Quarter-pixel subpixel glyph positioning, stem darkening, and `GASP_DOGRAY` bypass improve readability. Interactive launches still apply grayscale fontconfig overrides (`fontconfig-grayscale.conf` + `FontSmoothingType=1`) and remove cloud `PreviewFont` cache to avoid Wine `win32u` subpixel glyph crashes and `font_lock` deadlocks. |
| **GDI+ / EMF+ Anti-Aliased Vector Rendering** | Root-cause fixes in `gdiplus` (`GdipTransformPoints` device transform and EMF+ `auto_frame` bounds) plus `gdi32/emfdc.c` (`TA_UPDATECP`) passed Wine conformance tests (`graphics`: 6066/0, `metafile`: 1984/0, `region`: 6042/0) and verified OriginPro 2027 `page.aa=1` live rendering and PNG export without `@GAAA=0;` or native `GdiPlus.dll`. |
| **Dual UI Theme Engine (Light & Dark Modes)** | Switchable Windows 10 Classic (`win10`) and Linux GNOME / Adwaita (`gnome`) styles in both Light and Dark color modes via `WINE_UI_STYLE`, `WINE_DARK_MODE` / `AppsUseLightTheme`, or live `office2024 winecfg` switcher. Applies to Wine-drawn Win32 frames, titlebars (`DWMWA_USE_IMMERSIVE_DARK_MODE`), menus, scrollbars, controls (`DarkMode_Explorer`), dialogs, and `notepad.exe`; Office's own Ribbon chrome remains app-rendered. |
| **External Links (`xdg-open`)** | Sandboxed via `runtime/sandbox-xdg-open` (logged to stderr instead of launching host Chrome inside `bwrap`, avoiding AppArmor zygote crashes). |
| **DirectComposition WebView2 Hosting** | `kernelbase!SetEnvironmentVariableW` ignores `COREWEBVIEW2_HOSTING_MODE_WINDOW_TO_VISUAL` so the Help sidebar falls back to standard windowed `HWND` hosting. |
| **File Dialogs & File Manager** | Native Ubuntu `xdg-desktop-portal` `FileChooser` (transient-parented via `zxdg_exporter_v2` `wayland:<handle>` on Wayland or `x11:<xid>` on X11) and Nautilus via `runtime/host-ui-bridge.py` (localhost token-authenticated IPC). Switchable to `auto` or `wine` via `office2024 winecfg` or `OFFICE_FILE_DIALOG_MODE`. |
| **HiDPI Scaling** | Auto-detected from Mutter / Wayland output scale & GNOME settings (or `Xft.dpi` on X11 fallback), clamped to `96..192` DPI by default (`OFFICE_DPI` overrides; `OFFICE_DPI_UNSAFE=1` lifts cap). Uses `wp_fractional_scale_v1` + `wp_viewporter` on Wayland for 1:1 native pixel rendering. |
| **CJK Input Methods** | Native Wayland `zwp_text_input_v3` (IBus / Fcitx5) with TSF caret `cursor_rectangle` tracking (falls back to XIM `overthespot` when `OFFICE_DISPLAY_BACKEND=x11`). |
| **Non-`$HOME` Files** | Sub-mounts inside `$HOME`, `/run/media/$USER/*`, `/media/$USER/*`, `/mnt/*`, XDG symlink targets, and parent directories of files passed on the CLI are automatically bound into the sandbox. |
