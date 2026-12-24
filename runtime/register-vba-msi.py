#!/usr/bin/env python3
"""Idempotently register missing VBA MSI feature/component entries for Click-to-Run Office."""
import os
import subprocess
import sys
import uuid
import xml.etree.ElementTree as ET

ALPH = "!$%&'()*+,-.0123456789=?@ABCDEFGHIJKLMNOPQRSTUVWXYZ[]^_`abcdefghijklmnopqrstuvwxyz{}~"
PROD_GUID = "{9AC08E99-230B-47e8-9721-4577B7F124EA}"


def squash(guid: str) -> str:
    h = uuid.UUID(guid).hex.upper()
    return (
        h[0:8][::-1]
        + h[8:12][::-1]
        + h[12:16][::-1]
        + "".join(h[i : i + 2][::-1] for i in range(16, 32, 2))
    )


def b85(guid: str) -> str:
    b = uuid.UUID(guid).bytes_le
    out = []
    for i in range(0, 16, 4):
        v = int.from_bytes(b[i : i + 4], "little")
        for _ in range(5):
            out.append(ALPH[v % 85])
            v //= 85
    return "".join(out)


def reg_exists(key: str, value: str) -> bool:
    r = subprocess.run(
        ["wine", "reg", "query", key, "/v", value],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    return r.returncode == 0


def reg_add(key: str, value: str, reg_type: str, data: str) -> None:
    subprocess.run(
        ["wine", "reg", "add", key, "/v", value, "/t", reg_type, "/d", data, "/f"],
        check=True,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )


def main() -> int:
    wineprefix = os.environ.get("WINEPREFIX")
    if not wineprefix:
        return 0

    office_root = os.path.join(wineprefix, "drive_c", "Program Files", "Microsoft Office", "root")
    integ_dir = os.path.join(office_root, "Integration")
    vbe7_path = os.path.join(
        office_root, "vfs", "ProgramFilesCommonX64", "Microsoft Shared", "VBA", "VBA7.1", "VBE7.DLL"
    )
    if not os.path.isdir(integ_dir) or not os.path.isfile(vbe7_path):
        return 0

    prod_sq = squash(PROD_GUID)
    prod_b85 = b85(PROD_GUID)

    if (
        reg_exists(
            r"HKLM\Software\Classes\Installer\Components\029E403DA86A1D115B5B0006799C897E",
            "vbe.dll_7.1",
        )
        and reg_exists(
            r"HKLM\Software\Microsoft\Windows\CurrentVersion\Installer\UserData\S-1-5-18\Components\A022E749FB2D09D489BC901493B9A972",
            prod_sq,
        )
        and reg_exists(
            r"HKLM\Software\Microsoft\Office\FeatureListForC2RGimme",
            "VBAFiles",
        )
    ):
        return 0

    feats: dict[str, list[str]] = {}
    comps: dict[str, str] = {}
    pubs: list[tuple[str, str, str, str, str]] = []

    manifests = [
        "C2RManifest.shared.Office.x-none.msi.16.x-none.xml",
        "C2RManifest.officemui.msi.16.zh-cn.xml",
    ]
    replacements = {
        "%SFT_PROGRAM_FILES_COMMON_X64%": r"C:\Program Files\Microsoft Office\root\vfs\ProgramFilesCommonX64",
        "%SFT_PROGRAM_FILES_COMMON_X86%": r"C:\Program Files\Microsoft Office\root\vfs\ProgramFilesCommonX86",
        "%SFT_PROGRAM_FILES_X64%": r"C:\Program Files\Microsoft Office\root\vfs\ProgramFilesX64",
        "%SFT_SYSTEM32_X64%": r"C:\Program Files\Microsoft Office\root\vfs\System",
        "%CSIDL_PROGRAM_FILES_COMMON%": r"C:\Program Files\Microsoft Office\root\vfs\ProgramFilesCommonX64",
    }

    for fn in manifests:
        path = os.path.join(integ_dir, fn)
        if not os.path.isfile(path):
            continue
        root = ET.parse(path).getroot()
        vba_cids: set[str] = set()
        for feat in root.iter("Feature"):
            fid = feat.attrib.get("FeatureId", "")
            if "VBA" in fid:
                bucket = feats.setdefault(fid, [])
                for c in feat.findall("Component"):
                    cid = c.attrib["ComponentId"]
                    vba_cids.add(cid)
                    if cid not in bucket:
                        bucket.append(cid)
        for comp in root.iter("Component"):
            cid = comp.attrib.get("ComponentId", "")
            if cid in vba_cids and "KeyPath" in comp.attrib:
                kp = comp.attrib["KeyPath"]
                for token, target in replacements.items():
                    kp = kp.replace(token, target)
                comps[cid] = kp
                for p in comp.findall("PublishComponent"):
                    pubs.append(
                        (
                            p.attrib["PublishComponentId"],
                            p.attrib["Qualifier"],
                            p.attrib.get("Feature", "VBAFiles"),
                            cid,
                            p.attrib.get("AppData", ""),
                        )
                    )

    if not feats:
        return 0

    reg_feat_root = rf"HKLM\Software\Classes\Installer\Features\{prod_sq}"
    reg_ud_feat_root = rf"HKLM\Software\Microsoft\Windows\CurrentVersion\Installer\UserData\S-1-5-18\Products\{prod_sq}\Features"
    for fid, cids in feats.items():
        valid = [c for c in cids if c in comps and not comps[c].startswith("00:")]
        reg_add(reg_feat_root, fid, "REG_SZ", "")
        reg_add(reg_ud_feat_root, fid, "REG_SZ", "".join(b85(c) for c in valid))
        reg_add(
            r"HKLM\Software\Microsoft\Office\FeatureListForC2RGimme",
            fid,
            "REG_SZ",
            PROD_GUID,
        )

    for cid, kp in comps.items():
        if kp.startswith("00:"):
            continue
        csq = squash(cid)
        reg_add(
            rf"HKLM\Software\Microsoft\Windows\CurrentVersion\Installer\UserData\S-1-5-18\Components\{csq}",
            prod_sq,
            "REG_SZ",
            kp,
        )

    for pub_id, qual, feat, cid, appdata in pubs:
        if cid not in comps or comps[cid].startswith("00:"):
            continue
        psq = squash(pub_id)
        val = f"{prod_b85}{feat}>{b85(cid)}{appdata}"
        reg_add(rf"HKLM\Software\Classes\Installer\Components\{psq}", qual, "REG_MULTI_SZ", val)

    print(f"Registered VBA MSI entries: features={sorted(feats)}, components={len(comps)}, published={len(pubs)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
