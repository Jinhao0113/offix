# Offix — Microsoft Office 2024 on Linux

Run **Microsoft Office Home 2024 / Microsoft 365 (Word, Excel, PowerPoint)** on Linux using the self-maintained **`offix-wine`** WoW64 branch (`wine/` submodule, branch `office-2024`, based on `wine-12.0-rc3`), complete with a one-click installer, native Wayland rendering, dual Windows 10 / GNOME UI theming, and seamless Linux desktop integration.

> **Licensing Notice:** Editing documents requires a genuine **Microsoft 365** subscription or **Microsoft Office Home 2024 Retail** license on your Microsoft account (redeem retail product keys first at <https://setup.office.com>). This project does **not** bypass licensing or redistribute proprietary Microsoft assets.

See [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) for the repository and `offix-wine` subsystem layout, [docs/BOUNDARIES.md](docs/BOUNDARIES.md) for full scope and limitations, and [RESEARCH.md](RESEARCH.md) for archived Chinese research notes and evidence.

## Key Capabilities

- **Self-maintained, offline-clean `offix-wine` branch (`wine/`)**:
  - Full `i386,x86_64` WoW64 source build where every fix lives directly as clean git commits on `office-2024` (no patch queues, no binary byte-patches, no external `officecompat.dll`).
  - **All automatic Gecko and Mono network downloads, download dialogs, and implicit `~/.cache/wine` MSI auto-installs removed** (`appwiz.cpl/addons.c` deleted, `mshtml` and `mscoree` auto-install hooks removed). Explicit local runtime lookup paths remain intact (such as Office 2024's pinned `GeckoPath = Z:\gecko`).
- **Native Wayland display (`winewayland.drv`) by default**:
  - Runs directly over Wayland without X11 or XWayland (`OFFICE_DISPLAY_BACKEND=wayland|auto|x11` remains configurable).
  - Win32 child `client_surface` and popup `wl_subsurface` restacking (fixing Excel grid, Ribbon dropdowns, and layered child clipping/stacking), pointer cursor restoration, owned modal `xdg_toplevel_set_parent`, borderless Office framing, and maximize/restore geometry synchronization.
  - Per-app desktop `app_id` mapping, `zxdg_exporter_v2` transient parent handles for native `xdg-desktop-portal` file dialogs, and `xdg_activation_v1` focus handoff across single-session launches.
  - Fractional & integer HiDPI scaling (`96–192` DPI via `wp_fractional_scale_v1` + `wp_viewporter`), native `zwp_text_input_v3` CJK IME with TSF caret tracking, and multi-MIME Wayland clipboard (`UTF-8` plain text and `RTF`).
- **Dual Desktop UI Theme Engine (Light & Dark Modes)**:
  - Switchable **Windows 10 Classic** and **Linux GNOME (Adwaita)** visual styles in both **Light** and **Dark** color modes across Win32 frames, titlebars (`DWMWA_USE_IMMERSIVE_DARK_MODE`), menus, scrollbars, common controls (`DarkMode_Explorer`), dialogs, `wineboot`, `winecfg`, and `notepad.exe` (`WINE_UI_STYLE=win10|gnome`, `WINE_DARK_MODE=1|0`, or live-toggleable via `office2024 winecfg`).
- **Typography, Direct2D/DXGI & Scientific Vector Rendering**:
  - DirectWrite quarter-pixel subpixel glyph positioning, FreeType stem darkening, and legacy `GASP_DOGRAY` table bypass so CJK and serif fonts stay smooth at desktop sizes.
  - Direct2D custom effect shader & constant-buffer playback, SVG/command-list rendering, and configurable analytical shader / 4× MSAA antialiasing, plus flip swapchain copy preservation in `dxgi`.
  - HarfBuzz font subsetting (`fontsub`) for EMF-to-PDF export.
  - Root-cause **GDI+/EMF+ fixes**: `GdipTransformPoints` device-space `gdi_transform` mapping, EMF+ `auto_frame` bounds accumulation across draw/fill records, and `TA_UPDATECP` text bounds handling — verified on Office 2024 EMF/PDF rendering and OriginPro 2027 `page.aa=1` anti-aliased live canvas & PNG export without native `GdiPlus.dll`.
- **Office 2024 OneAuth & Native Linux Desktop Integration**:
  - Edge WebView2 159 sign-in flow up to the Microsoft personal account verification page.
  - Multi-resolution official app and document icons extracted locally into `~/.local/share/icons/hicolor/`, with custom MIME `<icon name="..."/>` overrides under `~/.local/share/mime/packages/office-for-linux.xml`.
  - Freedesktop `.desktop` launchers pinned to GNOME Dock with accurate `StartupWMClass` / `app_id`, default file associations (backed up and restored on uninstall), Ubuntu `xdg-desktop-portal` file chooser, Nautilus file manager bridge, and `bwrap` sandboxing with single-session reuse (`file://` URIs and Chinese paths supported).

## Requirements

- `x86_64` Linux (tested on **Ubuntu 26.04 LTS**, GNOME Wayland)
- Local Wayland display (`WAYLAND_DISPLAY`; legacy X11/XWayland supported via `OFFICE_DISPLAY_BACKEND=x11` or `auto`)
- Genuine Microsoft 365 subscription or Microsoft Office Home 2024 Retail license (for document editing)
- Internet access for initial submodule clone, build dependencies, and pinned official downloads

## Quick Start (One-Click Install)

```bash
git clone https://github.com/Jinhao0113/offix.git
cd offix
./install.sh
```

> **Note:** You do **not** need `--recurse-submodules`, a compiler toolchain, an Office ISO, or a separate Office installer. `./install.sh` downloads a prebuilt, SHA-256 verified WoW64 `offix-wine` release from [Jinhao0113/offix-wine Releases](https://github.com/Jinhao0113/offix-wine/releases) and installs official Office Home 2024 media offline. To compile `offix-wine` from source instead, clone with `--recurse-submodules` and pass `--build-wine`. If the installer is interrupted, simply re-run `./install.sh` — it resumes idempotently and reuses cached downloads and existing prefixes.

`install.sh` runs 6 idempotent steps:
1. Installs required runtime packages (`scripts/install-deps.sh --runtime-only`; adds build toolchains only with `--build-wine`).
2. Downloads, SHA-256 verifies, and checks the pinned prebuilt WoW64 `offix-wine` release (`scripts/fetch-wine.sh` + `manifests/wine-release.env` + `scripts/verify-wine.py`), or compiles from `wine/` when `--build-wine` is passed (`scripts/build-wine.sh`).
3. Downloads and SHA-256 verifies MSXML6 SP2, Wine Gecko 2.47.4, Edge WebView2 159, Office Deployment Tool, and Office Home 2024 Current (`16.0.20625.20262`, zh-CN) (`scripts/fetch-media.sh`).
4. Installs Office Home 2024 offline into `~/.local/share/office-for-linux/` (or non-destructively migrates an existing `.local/home2024/` profile) (`scripts/setup-prefix.sh`).
5. Extracts official icons, installs `.desktop` files, registers MIME file icons, sets default handlers, and pins Word/Excel/PowerPoint to GNOME Dock (`scripts/desktop-integration.py`).
6. Runs `office2024 doctor` to verify the full stack.

Useful installer flags:
- `./install.sh --build-wine` — compile `offix-wine` from the `wine/` submodule instead of downloading the prebuilt release.
- `./install.sh --rebuild-wine` — force rebuilding `offix-wine` from source (implies `--build-wine`).
- `./install.sh --wine-tag TAG` — download a specific prebuilt `offix-wine` release tag (or `latest`).
- `./install.sh --wine-tarball PATH` — install prebuilt `offix-wine` from a local `.tar.xz` archive.
- `./install.sh --skip-deps` — skip `apt-get` (for non-Debian distributions with manually installed packages).
- `./install.sh --no-default` — keep existing default apps (still installs icons, MIME icons, and launchers).
- `./install.sh --no-dock` — do not pin launchers to GNOME Dock.
- `./install.sh --fresh-prefix` — force a fresh offline Office installation.
- `./install.sh --odt /path/to/setup.exe` — supply a local Office Deployment Tool binary.

### After `./install.sh`: First Launch & Activation

1. No additional Office installation is required — Word, Excel, and PowerPoint are already installed in `~/.local/share/office-for-linux/profile`.
2. Make sure your Microsoft account has an active **Microsoft 365** subscription or a genuine **Office Home 2024 Retail** license (if you have a retail product key, redeem it first in a web browser at <https://setup.office.com>).
3. Launch Word, Excel, or PowerPoint from the GNOME Dock / application menu, or run `office2024 word`.
4. Sign in with that Microsoft account when prompted (do **not** click "I have a product key").
5. *(Optional)* Run `office2024 winecfg` to adjust the display backend, Win10/GNOME UI style, Light/Dark mode, Direct2D antialiasing, or native file dialogs.

## Usage

Launch from the GNOME Dock, application menu, file manager (double-clicking `.docx`, `.xlsx`, `.pptx`), or terminal:

```bash
office2024 word [file ...]
office2024 excel [file ...]
office2024 powerpoint [file ...]
office2024 open <file ...>        # Dispatch by extension (supports file:// URIs)
office2024 winecfg                # Configure display backend, UI style, Light/Dark mode, Direct2D AA & file dialogs
office2024 explorer [path]        # Test Nautilus file manager bridge
office2024 doctor                 # Check Wine, prefix, icons, defaults, Dock & display
office2024 desktop status         # Inspect desktop integration status
office2024 desktop restore-default
office2024 desktop unpin-dock
```

Short CLI aliases `office-word`, `office-excel`, and `office-powerpoint` are symlinked into `~/.local/bin/`.

### Environment Variables

| Variable | Description |
|---|---|
| `OFFICE_DATA_DIR` | Data directory (default: `~/.local/share/office-for-linux`) |
| `OFFICE_DISPLAY_BACKEND` | Display backend override: `wayland` (default, pure Wayland without X11), `auto` (Wayland then X11), or `x11` (persisted via `office2024 winecfg`) |
| `WINE_UI_STYLE` | Wine dual UI theme override: `win10` (Windows 10 Classic) or `gnome` (Linux GNOME / Adwaita); also configurable in `office2024 winecfg` |
| `WINE_DARK_MODE` | Wine color mode override: `1`/`true`/`dark` (Dark Mode) or `0`/`false`/`light` (Light Mode); also live-toggleable in `office2024 winecfg` (`AppsUseLightTheme`) |
| `OFFICE_DPI` | Override DPI (`96`–`192`; auto-detected from Wayland/Mutter/GNOME) |
| `OFFICE_GPU` | `auto` (default), `amd`, `nvidia`, or `all` |
| `OFFICE_SWRAST=1` | Force Mesa software rendering |
| `OFFICE_RENDERER` | Override WineD3D renderer (e.g. `vulkan`) |
| `OFFICE_INPUT_STYLE` | `overthespot` (default), `onthespot`, `offthespot`, or `root` (X11 fallback only) |
| `OFFICE_FILE_DIALOG_MODE` | `native` (default), `auto`, or `wine` |
| `OFFICE_EXPLORER_MODE` | `native` (default) or `wine` |
| `OFFICE_KEEP_BORDER=1` | Keep Office's outer border strip |
| `OFFICE_DEBUG` | Override `WINEDEBUG` (default: `-all` for interactive launches) |

## Boundaries & Limitations

- **Genuine Microsoft 365 subscription or Home 2024 Retail license required** for editing — sign in with your Microsoft account (redeem retail keys at <https://setup.office.com> first; do not click "I have a product key").
- **LTSC KMS cannot unlock editing** due to Microsoft's `sppsvc.exe` RSA-2048 `SLSetAuthenticationData` authentication gate.
- **No implicit Gecko/Mono downloads** — `offix-wine` never fetches or auto-installs Gecko/Mono at runtime; Office 2024 explicitly loads its SHA-256 verified local Gecko 2.47.4 via `GeckoPath = Z:\gecko`.
- **Word, Excel, and PowerPoint only** — Outlook, Access, and OneNote are not targeted.
- See [docs/BOUNDARIES.md](docs/BOUNDARIES.md) for the complete list of supported environments and trade-offs.

## Standalone Prebuilt `offix-wine` & Source Maintenance

If you only want the improved WoW64 Wine (native Wayland, Win10/GNOME Light & Dark theming, DirectWrite/Direct2D/GDI+ fixes, offline-clean addons) **without** installing Office, download the relocatable tarball directly from <https://github.com/Jinhao0113/offix-wine/releases/latest>:

```bash
sha256sum -c SHA256SUMS.txt
mkdir -p ~/.local/opt
tar -xJf offix-wine-*-linux-x86_64.tar.xz -C ~/.local/opt
~/.local/opt/offix-wine/bin/wine --version
```

All Wine changes live on branch `office-2024` inside `wine/` (`origin` -> `https://github.com/Jinhao0113/offix-wine.git`, `upstream` -> `https://github.com/wine-mirror/wine.git`). Pushing an `offix-wine-*` tag automatically builds, verifies, and publishes a new prebuilt release via GitHub Actions:

```bash
git submodule update --init wine
cd wine
git log --oneline wine-12.0-rc3..HEAD
git push origin office-2024
```

Rebuild and verify locally from source after committing changes in `wine/`:

```bash
./scripts/build-wine.sh
```

## Uninstall & Restore

Remove launchers, icons, MIME overrides, restore previous default handlers, and unpin Dock items:

```bash
./uninstall.sh
```

To also delete `~/.local/share/office-for-linux` (custom Wine, cache, Office prefix, and sign-in state):

```bash
./uninstall.sh --purge
```

## License

Offix scripts and documentation are licensed under [MIT](LICENSE). The `wine/` (`offix-wine`) submodule remains under LGPL-2.1-or-later. Microsoft Office 2024 and runtime installers remain proprietary Microsoft software and are not redistributed here.
