# Research & Verification Tooling

This directory holds both automated verification suites used during active development and archived experimental tooling from phases 1–4 of the project:

## Active Verification Suites
- `check-wayland-office.py` — End-to-end pure-Wayland verification (`DISPLAY` unset): verifies `winewayland.so` loading, `app_id` mapping, `zxdg_exporter_v2` portal export, `xdg_activation_v1` activation, borderless maximize/restore, `zwp_text_input_v3` CJK IME + TSF caret tracking, `wl_data_device` clipboard, 200% fractional HiDPI scaling, and OOXML edit/save persistence.
- `wayland-test-compositor.c` — Self-contained headless Wayland compositor backing `check-wayland-office.py` and UI verification workflows.
- `macro-stress/` — Heavy VBA/COM/ADODB/PDF stress test suite (`run-stress.sh`, `orchestrator.py`, `vba_sources.py`).
- `check-home-login.py`, `check-edit-save.py`, `fixtures/` — Automated Home 2024 OneAuth sign-in probe, edit/save persistence check, and Chinese OOXML test documents (`test.docx`, `test.xlsx`, `test.pptx`). Reused by `office2024 probe` and `office2024 edit` on isolated temporary copies.

## Archived Phase 1–4 Experiments
- `vm` — QEMU/KVM control helper for Windows 10 comparison VMs (`win10`, `ltsc`, `home`).
- `wine-test`, `replay`, `summary.py`, `media.sha256`, `odt/` — Offline ODT installation matrix scripts for Wine 11.0 / 12.0-rc3 comparisons.
- `activate-ltsc`, `test-ltsc-edit`, `build-probe`, `check-sppc`, `slprobe.c` — LTSC WMI / KMS v6 activation probes and `SLSetAuthenticationData` boundary experiments.
- `run-apps`, `check-apps.py` — Earlier Xvfb regression checks.

Historical findings and logs remain in [RESEARCH.md](../RESEARCH.md) and [evidence/](../evidence/).
