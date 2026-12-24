# Architecture

## Repository Layout

```text
office-for-linux/
├── wine/                          # Git submodule: self-maintained Wine fork (branch: office-2024)
├── bin/
│   └── office2024                 # Unified CLI & desktop launcher (symlinked to ~/.local/bin)
├── runtime/
│   ├── sandbox.sh                 # Bubblewrap (bwrap) isolation wrapper using $OFFICE_DATA_DIR/wine
│   ├── office-start.sh            # Inside-sandbox registry, locale, font, VBA MSI & service startup
│   ├── session.py                 # Single-session AF_UNIX launcher supporting paths & file:// URIs
│   ├── host-ui-bridge.py          # Host-side token-auth Portal FileChooser & Nautilus IPC bridge
│   ├── register-vba-msi.py        # Idempotent VBAFiles* MSI / FeatureListForC2RGimme registration
│   ├── home-config.sh             # One-time Gecko, WebView2 159, OneAuth & graphics setup
│   ├── fontconfig-grayscale.conf  # Grayscale AA fontconfig override
│   ├── xresources-grayscale       # Xft.rgba: none override
│   ├── sandbox-xdg-open           # Safe no-op xdg-open wrapper inside bwrap
│   └── odt/home-current.xml       # Offline ODT config for Home 2024 Current zh-CN
├── scripts/
│   ├── install-deps.sh            # Distro package installer (--check supported)
│   ├── build-wine.sh              # Full WoW64 Wine build & PE resource/export verification
│   ├── fetch-media.sh             # Official downloads with SHA-256 verification & cache reuse
│   ├── setup-prefix.sh            # Non-destructive profile migration or fresh offline ODT install
│   ├── extract-icons.py           # Pure-Python PE RT_GROUP_ICON -> hicolor PNG extractor
│   └── desktop-integration.py     # .desktop, MIME icon XML, default handlers, GNOME Dock pinning
├── manifests/
│   ├── home-current.sha256        # Pinned Office Home 2024 Current (16.0.20625.20262) media
│   └── runtimes.sha256            # Pinned MSXML6 SP2, Wine Gecko 2.47.4, Edge WebView2 159
├── docs/
│   ├── ARCHITECTURE.md
│   └── BOUNDARIES.md
├── research/                      # Archived LTSC/KMS/VM/regression experiments
├── evidence/                      # Historical screenshots and verification logs
├── install.sh                     # One-click reproducible installer
└── uninstall.sh                   # Clean uninstaller (restores MIME defaults & Dock)
```

## Self-Maintained Wine Branch (`wine/`, branch `office-2024`)

Instead of maintaining external `.patch` files, `lab/*.sha256` source excerpts, binary byte-patches (`combase.dll`), or forwarding shims (`officecompat.dll`), all changes live directly in git commits on top of upstream tag `wine-12.0-rc3`:

1. `sppc/slc` — License store, `pkeyconfig-office.xrm-ms` validation, KMS v6 client (honest `SL_E_NOT_SUPPORTED` for `SLSetAuthenticationData`).
2. `efswrt` — `Windows.Security.EnterpriseData.ProtectionPolicyManager` WinRT stub (registered in `configure.ac`).
3. `wbemprox/wbemdisp/wscript` — `SoftwareLicensingProduct`/`Service` WMI classes, `DISPATCH_METHOD`, `IServiceProvider`.
4. `combase` — `CoRegisterActivationFilter` returns `S_OK` in C source (replaces binary byte-patch).
5. `wintrust/virtdisk/xmllite` — `SoftpubCleanup` handle fix, `ERROR_VIRTDISK_NOT_VIRTUAL_DISK`, `IXmlWriter` `xmlns` deduplication.
6. `kernel32/kernelbase/user32` — `SetFileShortNameW/A`, `FindPackagesByPackageFamily`, `QueueUserAPC2` guard, `COREWEBVIEW2_FORCED_HOSTING_MODE` ignore, `VS_VERSION_INFO 10.0.19045.5796` (keeping `WINE_REGISTRY`), and native `user32` `CalculatePopupWindowPosition` / `InheritWindowMonitor` (replaces `officecompat.dll`).
7. `windows.globalization/windows.web` — `ILanguageStatics` and JSON object/array serialization.
8. `wininet/winhttp` — Accept OneAuth tuning options.
9. `d2d1/dxgi` — HiDPI clip transform order, pixel unit mode, SVG root element, command list/effect playback, configurable AA, flip swapchain distinct backbuffer copy.
10. `msctf/dwmapi` — TSF caret spot bridge to XIM and outer Office border stripping under `OFFICE_UNDECORATED=1`.
11. `comdlg32/explorer/winecfg` + `po/zh_CN.po` — Native `xdg-desktop-portal` FileChooser & Nautilus bridge, modernized fallback dialog, and Chinese `winecfg` options.
12. `build` — Regenerated `configure` for `dlls/efswrt`.

## Runtime Data Layout (`$OFFICE_DATA_DIR`, default `~/.local/share/office-for-linux`)

- `wine/` — Installed custom WoW64 Wine (`bin/`, `lib/wine/x86_64-windows/`, `lib/wine/i386-windows/`, `lib/wine/x86_64-unix/`).
- `cache/` — SHA-256 verified downloads (MSXML6 SP2, Gecko 2.47.4, WebView2 159, ODT, Office media).
- `base/` — Clean post-install Office Home 2024 prefix snapshot.
- `profile/` — Live interactive user prefix (account sign-in, recent docs, preferences).
- `desktop-state.json` — Saved previous MIME default handlers and GNOME Dock entries for lossless rollback.
