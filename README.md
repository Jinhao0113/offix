# Office 2024 on Linux

Run **Microsoft Office Home 2024 (Word, Excel, PowerPoint)** on Linux using a self-maintained Wine branch (`wine/` submodule, branch `office-2024`, based on `wine-12.0-rc3`), complete with a one-click installer and native Linux desktop integration (Dock launchers, official app & document icons, default file associations, native file chooser & file manager bridge, HiDPI scaling, and CJK IME support).

> **Note:** Editing documents requires a genuine **Microsoft Office Home 2024 Retail** license bound to your personal Microsoft account at <https://setup.office.com>. This project does **not** bypass licensing or include proprietary Microsoft assets.

See [docs/BOUNDARIES.md](docs/BOUNDARIES.md) for full scope and limitations, [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) for the repo and Wine branch layout, and [RESEARCH.md](RESEARCH.md) for historical research notes and evidence.

## What Works

- **Self-maintained WoW64 Wine branch (`wine/`)**: Full `i386,x86_64` build from source with all fixes maintained directly as git commits on `office-2024` (no patch queue, no binary byte-patches, no external `officecompat.dll`).
- **OneAuth + Edge WebView2 159 sign-in**: Passes Word/Excel/PowerPoint sign-in flow up to the Microsoft personal account verification page.
- **Native Linux desktop integration**:
  - Multi-resolution official app and document icons extracted locally from your installed Office 2024 prefix into `~/.local/share/icons/hicolor/`.
  - Custom MIME `<icon name="..."/>` overrides (`~/.local/share/mime/packages/office-for-linux.xml`) so `.docx`, `.xlsx`, `.pptx`, and legacy formats show Office icons even under Ubuntu's `Yaru` theme.
  - Freedesktop `.desktop` launchers with accurate `StartupWMClass` (`winword.exe`, `excel.exe`, `powerpnt.exe`) pinned to GNOME Dock.
  - Default file handlers for Microsoft Office formats (with automatic backup & restore on uninstall).
- **Native UX inside Wine**:
  - Ubuntu `xdg-desktop-portal` native Open/Save file chooser and Nautilus file manager bridge.
  - Auto-detected HiDPI scaling (`96–192` DPI) and borderless Office window integration.
  - CJK IME (XIM / IBus) caret spot positioning.
  - Configurable Direct2D antialiasing and file dialog mode via `office2024 winecfg`.
  - Single-session reuse across Word, Excel, and PowerPoint launches (`file://` URIs and Chinese paths supported).

## Requirements

- `x86_64` Linux (tested on **Ubuntu 26.04 LTS**, GNOME Wayland/XWayland)
- Local X11 or XWayland display
- Genuine Microsoft Office Home 2024 Retail license (for edit mode)
- Internet access for initial Wine submodule clone, build dependencies, and pinned official downloads

## Quick Start (One-Click Install)

```bash
git clone --recurse-submodules https://github.com/Jinhao0113/office-for-linux.git
cd office-for-linux
./install.sh
```

`install.sh` performs 6 idempotent steps:
1. Installs required build and runtime packages (`scripts/install-deps.sh`).
2. Builds and verifies full WoW64 Wine from `wine/` (`scripts/build-wine.sh`).
3. Downloads and SHA-256 verifies MSXML6 SP2, Wine Gecko 2.47.4, Edge WebView2 159, Office Deployment Tool, and Office Home 2024 Current (`16.0.20625.20262`, zh-CN) (`scripts/fetch-media.sh`).
4. Installs Office Home 2024 offline into `~/.local/share/office-for-linux/` (or non-destructively migrates an existing `.local/home2024/` profile) (`scripts/setup-prefix.sh`).
5. Extracts official icons, installs `.desktop` files, registers MIME file icons, sets default handlers, and pins Word/Excel/PowerPoint to GNOME Dock (`scripts/desktop-integration.py`).
6. Runs `office2024 doctor` to verify the full stack.

Useful flags:
- `./install.sh --skip-deps` — skip `apt-get` (for non-Debian distros with manually installed packages).
- `./install.sh --no-default` — keep your existing default apps (still installs icons, MIME icons, and launchers).
- `./install.sh --no-dock` — do not pin launchers to GNOME Dock.
- `./install.sh --rebuild-wine` — force rebuilding Wine even if the submodule commit is unchanged.
- `./install.sh --fresh-prefix` — force a fresh offline Office installation.
- `./install.sh --odt /path/to/setup.exe` — supply a local Office Deployment Tool binary.

## Usage

Launch from the GNOME Dock, application menu, file manager (double-clicking `.docx`/`.xlsx`/`.pptx`), or terminal:

```bash
office2024 word [file ...]
office2024 excel [file ...]
office2024 powerpoint [file ...]
office2024 open <file ...>        # Dispatch by extension (supports file:// URIs)
office2024 winecfg                # Configure Direct2D AA & native file dialog mode
office2024 explorer [path]        # Test Nautilus file manager bridge
office2024 doctor                 # Check Wine, prefix, icons, defaults, Dock & display
office2024 desktop status         # Inspect desktop integration status
office2024 desktop restore-default
office2024 desktop unpin-dock
```

Short CLI aliases `office-word`, `office-excel`, and `office-powerpoint` are also symlinked into `~/.local/bin/`.

### Environment Variables

| Variable | Description |
|---|---|
| `OFFICE_DATA_DIR` | Data directory (default: `~/.local/share/office-for-linux`) |
| `OFFICE_DPI` | Override DPI (`96`–`192`; auto-detected from `Xft.dpi`/GNOME) |
| `OFFICE_GPU` | `auto` (default), `amd`, `nvidia`, or `all` |
| `OFFICE_SWRAST=1` | Force Mesa software rendering |
| `OFFICE_RENDERER` | Override WineD3D renderer (e.g. `vulkan`) |
| `OFFICE_INPUT_STYLE` | `overthespot` (default), `onthespot`, `offthespot`, or `root` |
| `OFFICE_FILE_DIALOG_MODE` | `native` (default), `auto`, or `wine` |
| `OFFICE_EXPLORER_MODE` | `native` (default) or `wine` |
| `OFFICE_KEEP_BORDER=1` | Keep Office's outer border strip |
| `OFFICE_DEBUG` | Override `WINEDEBUG` (default: `-all` for interactive launches) |

## Boundaries & Limitations

- **Genuine Home 2024 Retail license required** for editing documents; redeem at <https://setup.office.com> before signing in (do not click "I have a product key").
- **LTSC KMS cannot unlock editing** due to Microsoft's `sppsvc.exe` RSA-2048 `SLSetAuthenticationData` authentication gate.
- **Word, Excel, and PowerPoint only** — Outlook, Access, and OneNote are not targeted.
- **X11/XWayland required**, hardware acceleration is disabled (`FakeTerminalServer=1`), and external links (`xdg-open`) are sandboxed.
- See [docs/BOUNDARIES.md](docs/BOUNDARIES.md) for the complete list.

## Maintaining the Wine Branch

All Wine modifications live on the `office-2024` branch inside the `wine/` submodule (upstream remote `upstream` -> `https://github.com/wine-mirror/wine.git`, fork remote `origin` -> `https://github.com/Jinhao0113/wine.git`):

```bash
cd wine
git log --oneline wine-12.0-rc3..HEAD
# To publish your fork:
git push -u origin office-2024
```

To rebuild after committing changes in `wine/`:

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

Scripts and documentation are licensed under [MIT](LICENSE). The `wine/` submodule remains under LGPL-2.1-or-later. Microsoft Office 2024 and runtime installers remain proprietary Microsoft software and are not redistributed here.
