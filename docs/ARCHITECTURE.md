# Architecture

## Repository Layout

```text
offix/
├── wine/                              # Git submodule: offix-wine (branch: office-2024, base: wine-12.0-rc3)
├── bin/
│   └── office2024                     # Unified CLI & desktop launcher (symlinked to ~/.local/bin)
├── runtime/
│   ├── sandbox.sh                     # Bubblewrap (bwrap) isolation wrapper using $OFFICE_DATA_DIR/wine
│   ├── office-start.sh                # Inside-sandbox drivers, registry, locale, font, VBA MSI & services
│   ├── session.py                     # Single-session AF_UNIX launcher (paths, file:// URIs, activation token)
│   ├── host-ui-bridge.py              # Host-side token-auth Portal FileChooser & Nautilus IPC bridge
│   ├── register-vba-msi.py            # Idempotent VBAFiles* MSI / FeatureListForC2RGimme registration
│   ├── home-config.sh                 # One-time GeckoPath, WebView2 159, OneAuth, Wayland AppId & graphics setup
│   ├── fontconfig-grayscale.conf      # Grayscale AA fontconfig override
│   ├── xresources-grayscale           # Xft.rgba: none override (X11 fallback)
│   ├── sandbox-xdg-open               # Safe no-op xdg-open wrapper inside bwrap
│   └── odt/home-current.xml           # Offline ODT config for Home 2024 Current zh-CN
├── scripts/
│   ├── install-deps.sh                # Distro package installer (--runtime-only / --check supported)
│   ├── fetch-wine.sh                  # Download, SHA-256 verify & install prebuilt offix-wine release
│   ├── build-wine.sh                  # Full WoW64 Wine source build & sysroot fallback (--build-wine)
│   ├── verify-wine.py                 # Shared PE resource, export & Wayland driver verifier
│   ├── fetch-media.sh                 # Official downloads with SHA-256 verification & cache reuse
│   ├── setup-prefix.sh                # Non-destructive profile migration or fresh offline ODT install
│   ├── extract-icons.py               # Pure-Python PE RT_GROUP_ICON -> hicolor PNG extractor
│   └── desktop-integration.py         # .desktop, MIME icon XML, default handlers, GNOME Dock pinning
├── manifests/
│   ├── wine-release.env               # Pinned prebuilt offix-wine release repo, tag & commit SHA
│   ├── home-current.sha256            # Pinned Office Home 2024 Current (16.0.20625.20262) media
│   └── runtimes.sha256                # Pinned MSXML6 SP2, Wine Gecko 2.47.4, Edge WebView2 159
├── docs/
│   ├── ARCHITECTURE.md
│   └── BOUNDARIES.md
├── research/
│   ├── check-wayland-office.py        # End-to-end pure-Wayland verification suite (IME/clipboard/HiDPI/save)
│   ├── wayland-test-compositor.c      # Headless Wayland compositor for automated verification
│   ├── macro-stress/                  # Heavy VBA/COM/ADODB/PDF stress test suite
│   ├── check-home-login.py            # Automated Home 2024 OneAuth sign-in probe
│   ├── check-edit-save.py             # Edit/save persistence check
│   └── ...                            # Archived phase 1–4 LTSC/KMS/VM/regression tools
├── evidence/                          # Historical screenshots and verification logs
├── RESEARCH.md                        # Archived Chinese research report (phases 1–5)
├── install.sh                         # One-click reproducible installer
└── uninstall.sh                       # Clean uninstaller (restores MIME defaults & Dock)
```

## Self-Maintained Wine Branch (`wine/`, `offix-wine` branch `office-2024`)

All Wine fixes live directly as git commits on top of upstream tag `wine-12.0-rc3` (no external `.patch` queue, no binary byte-patches, no forwarding shims):

### 1. Licensing, WinRT & WMI
- **`sppc/slc`** — License store, `pkeyconfig-office.xrm-ms` validation, KMS v6 client, and honest `SL_E_NOT_SUPPORTED` for `SLSetAuthenticationData`.
- **`efswrt`** — `Windows.Security.EnterpriseData.ProtectionPolicyManager` WinRT stub (registered in `configure.ac`).
- **`wbemprox/wbemdisp/wscript`** — `SoftwareLicensingProduct`/`Service` WMI classes, `DISPATCH_METHOD`, and `IServiceProvider`.

### 2. Core Win32, COM, Automation & Networking
- **`combase/oleaut32`** — `CoRegisterActivationFilter` returns `S_OK`, STA shutdown & cross-thread stub release fixes, typelib vft scaling, and out-of-proc `Invoke` leak fix.
- **`kernel32/kernelbase/user32`** — `SetFileShortNameW/A`, `FindPackagesByPackageFamily`, `QueueUserAPC2` guard, `COREWEBVIEW2_FORCED_HOSTING_MODE` ignore, `VS_VERSION_INFO 10.0.19045.5796` (preserving `WINE_REGISTRY`), and native `user32` `CalculatePopupWindowPosition` / `InheritWindowMonitor`.
- **`wintrust/virtdisk/xmllite`** — `SoftpubCleanup` handle fix, `ERROR_VIRTDISK_NOT_VIRTUAL_DISK`, and `IXmlWriter` `xmlns` deduplication.
- **`windows.globalization/windows.web`** — `ILanguageStatics`, JSON object/array serialization, and `HttpBaseProtocolFilter` stub.
- **`wininet/winhttp`** — OneAuth tuning options, in-flight socket I/O cancellation on handle close, and `receive_timeout` fallback.
- **`msado15/shcore/shell32`** — `ADODB.Stream` encodings, memstream `Commit`, and `BindData2` fallback.

### 3. Native Wayland Display & Desktop Integration
- **`dlls/winewayland.drv`**, **`server/window.c`** (`xdg-activation-v1.xml`, `xdg-foreign-unstable-v2.xml`) — Child `client_surface` and popup `wl_subsurface` Z-order restacking, pointer cursor restoration on pointer enter/leave, layered child clipping (`server/window.c`) & restacking, owned modal `xdg_toplevel_set_parent`, per-app desktop `app_id` mapping, `zxdg_exporter_v2` transient parent handle export, `xdg_activation_v1` focus activation, maximize/restore & fractional HiDPI geometry sync, `zwp_text_input_v3` IME HKL/cursor-rect handling, headless/DPMS output fallback, and multi-MIME clipboard support.
- **`dlls/win32u/dce.c`** — Cross-process remote window surface blit (`WM_WINE_REMOTE_BLIT`) for drivers without `pPutImage`.
- **`dlls/comdlg32/host_dialog.c`** — Native `xdg-desktop-portal` FileChooser parented via `wayland:<handle>` (`zxdg_exporter_v2`) or `x11:<xid>`.
- **`dlls/dwmapi/dwmapi_main.c`** — Outer Office frame border stripping (`office_frame_wndproc_outer` / `OFFICE_UNDECORATED=1`) with work-area clipping guard, and `DWMWA_USE_IMMERSIVE_DARK_MODE` (`19`/`20`) attribute read/write support.
- **`dlls/msctf`** — TSF caret spot bridge to Wayland `zwp_text_input_v3` / XIM.
- **`dlls/win32u/input.c`** — Non-blocking `WM_PALETTEISCHANGING` notification during window activation.
- **`programs/explorer/desktop.c`** — Default graphics driver order updated to `mac,wayland,x11`.

### 4. Dual Desktop UI Theme Engine (Light & Dark Modes) & Settings
- **`include/wine/modern_ui.h`** (registered in `include/Makefile.in`) — Shared theme tokens and style resolution (`MUI_STYLE_WIN10` vs `MUI_STYLE_GNOME`, Light and Dark palettes, controlled by `WINE_UI_STYLE`, `WINE_DARK_MODE`, `HKCU\Software\Wine\UI\Style`, or `AppsUseLightTheme`).
- **`dlls/uxtheme`, `dlls/win32u/{defwnd,menu,window}.c`** — Dark ordinals (`133`/`135`/`136`/`137`), `DarkMode_Explorer` / `__DarkMode` alias classes, dark scrollbars (`uxtheme/scrollbar.c`), dark non-client frames/titlebars/menus, owner-chain window icon lookup, and control theme painting.
- **`dlls/user32`, `dlls/comctl32`, `dlls/comctl32_v6`** — Light & Dark button, checkbox, radio, scrollbar (`SCROLL_DrawDarkBar`), combo, cursor/icon, message box, listview (`bCustomBk`), treeview, progress bar, trackbar, task dialog rendering, and dynamic tooltip text buffers (`tooltips.c`).
- **`dlls/credui`, `dlls/shell32`** — Updated credential dialogs, shell dialogs, file operation UI, and resources.
- **`programs/wineboot`, `programs/winecfg`, `programs/notepad`, `po/zh_CN.po`** — Restyled shutdown/boot UI, persistent display backend selector (`Wayland` / `Auto` / `X11`), UI style switcher (`Windows 10` / `GNOME`), live Light/Dark **Color mode** toggle (broadcasting `ImmersiveColorSet` & `WM_THEMECHANGED`), Direct2D AA selector, `notepad.exe` HiDPI font scaling & Dark Mode, and Chinese translations.

### 5. Typography, Direct2D/DXGI & PDF/GDI+/EMF Rendering
- **`dlls/dwrite`, `dlls/win32u/{font,freetype}.c`** — Quarter-pixel subpixel glyph origin caching and rasterization, `FT_Outline_EmboldenXY` stem darkening for small ppem, legacy `GASP_DOGRAY` table bypass so smoothed fonts do not drop to 1-bit bitmaps, and CR/LF control-character `.notdef` suppression (`font.c`).
- **`dlls/d2d1`, `dlls/dxgi`** — HiDPI clip transform order, pixel unit mode, SVG root element, command list/effect playback with custom effect vertex shader & constant-buffer support, configurable analytical/4× MSAA antialiasing, and flip swapchain backbuffer copy preservation.
- **`dlls/fontsub`** — HarfBuzz font subsetting for EMF-to-PDF export.
- **`dlls/gdi32/emfdc.c`** — Respect `TA_UPDATECP` current position when recording `EMREXTTEXTOUTW` bounds.
- **`dlls/gdiplus/{gdiplus_private.h,graphics.c,metafile.c}`** — Map `CoordinateSpaceDevice` <-> `WineCoordinateSpaceGdiDevice` in public `GdipTransformPoints` so `graphics->gdi_transform` is applied consistently with native Windows GDI+ (keeping internal callers on `gdip_transform_points` to avoid double-scaling), and accumulate `METAFILE_AdjustFrameRect` / `METAFILE_AdjustFramePath` bounds across EMF+ draw/fill records so `auto_frame` metafiles emit accurate `ENHMETAHEADER.rclFrame` bounds.

### 6. Offline-Clean Runtime Addon Policy
- **`dlls/appwiz.cpl`** (`addons.c` deleted; `Makefile.in`, `appwiz.c`, `appwiz.h`, `appwiz.rc`, `res.h` cleaned) — Removed all download URLs, download/SHA/install dialogs, and implicit `~/.cache/wine` MSI installation. `start_params()` logs a warning and returns `TRUE` for `install_gecko` / `install_mono` so `shell32/control.c` exits cleanly instead of opening Add/Remove Programs.
- **`dlls/mshtml/nsembed.c`** — Deleted `install_wine_gecko()` and its call; kept `find_wine_gecko_reg()`, `find_wine_gecko_datadir()`, and `find_wine_gecko_unix()` so explicit local `GeckoPath` loading continues to work, and added `xul.dll` `VirtualQuery` >32 MB stack clamp (`patch_xul_virtual_query`).
- **`dlls/mscoree/mscoree_main.c`** — Deleted `invoke_appwiz()`; kept local runtime lookup helpers.

## Runtime Architecture & Data Layout

### Launch Flow
1. **`bin/office2024`** resolves the display backend (`OFFICE_DISPLAY_BACKEND` -> `HKCU\Software\Wine\Drivers\DisplayBackend` -> `wayland`), detects the Wayland socket (or X11 fallback), and runs doctor/desktop/settings subcommands.
2. **`runtime/host-ui-bridge.py`** serves token-authenticated localhost IPC for native `xdg-desktop-portal` file dialogs and Nautilus.
3. **`runtime/sandbox.sh`** mounts `$OFFICE_DATA_DIR/wine`, the active Wayland (or X11) socket, selected GPU DRM node, `/dev/shm`, user fonts, and document paths into an isolated `bwrap` sandbox.
4. **`runtime/office-start.sh`** configures the active graphics driver (`wayland` with per-app `AppId`, or `x11`), DPI, grayscale fontconfig, VBA MSI registrations, and service startup order (`SamSs` -> `ClickToRunSvc`).
5. **`runtime/session.py`** reuses a single running Wine session over an `AF_UNIX` socket, forwarding document paths, `file://` URIs, and `XDG_ACTIVATION_TOKEN`.

### `$OFFICE_DATA_DIR` (default: `~/.local/share/office-for-linux`)
- `wine/` — Installed custom WoW64 Wine (`bin/`, `lib/wine/x86_64-windows/`, `lib/wine/i386-windows/`, `lib/wine/x86_64-unix/`).
- `cache/` — SHA-256 verified downloads (MSXML6 SP2, Gecko 2.47.4, WebView2 159, ODT, Office media).
- `base/` — Clean post-install Office Home 2024 prefix snapshot.
- `profile/` — Live interactive user prefix (account sign-in, recent docs, preferences).
- `desktop-state.json` — Saved previous MIME default handlers and GNOME Dock entries for lossless rollback.

## Verification Suites

- **`office2024 doctor`** — Verifies custom Wine binaries (including `winewayland.so`/`.drv`), prefix integrity, desktop icons, MIME defaults, Dock pinning, and display configuration.
- **`research/check-wayland-office.py` + `research/wayland-test-compositor.c`** — Headless pure-Wayland verification (`DISPLAY` unset): zero `winex11.so`, `app_id`, `zxdg_exporter_v2`, `xdg_activation_v1`, borderless maximize/restore, `zwp_text_input_v3` CJK IME + TSF caret tracking, `wl_data_device` clipboard, 200% fractional HiDPI, and OOXML edit/save persistence.
- **`research/macro-stress/`** — Heavy VBA/COM/ADODB/PDF stress suite.
