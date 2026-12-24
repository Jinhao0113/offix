# Research Archive

This directory preserves earlier experimental tooling from phases 1–4 of the project:

- `vm` — QEMU/KVM control helper for Windows 10 comparison VMs (`win10`, `ltsc`, `home`).
- `wine-test`, `replay`, `summary.py`, `media.sha256`, `odt/` — Offline ODT installation matrix scripts for Wine 11.0 / 12.0-rc3 comparisons.
- `activate-ltsc`, `test-ltsc-edit`, `build-probe`, `check-sppc`, `slprobe.c` — LTSC WMI / KMS v6 activation probes and `SLSetAuthenticationData` boundary experiments.
- `run-apps`, `check-apps.py`, `check-edit-save.py`, `check-home-login.py`, `fixtures/` — Automated Xvfb regression checks and Chinese test documents (`test.docx`, `test.xlsx`, `test.pptx`).

Historical findings and logs remain in [RESEARCH.md](../RESEARCH.md) and [evidence/](../evidence/).
Note: `office2024 probe` and `office2024 edit` reuse `research/check-home-login.py`, `research/check-edit-save.py`, and `research/fixtures/` on isolated temporary copies.
