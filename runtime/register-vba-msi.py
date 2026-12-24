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
    cmd = ["wine", "reg", "query", key, "/ve" if not value else "/v"]
    if value:
        cmd.append(value)
    r = subprocess.run(
        cmd,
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


def register_msforms_and_com(office_root: str) -> None:
    fm20_win = r"C:\Program Files\Microsoft Office\root\vfs\System\FM20.DLL"
    fm20_dir = r"C:\Program Files\Microsoft Office\root\vfs\System"
    fm20_unix = os.path.join(
        office_root, "vfs", "System", "FM20.DLL"
    )
    chart_dll_win = r"C:\Program Files\Microsoft Office\root\Office16\CHART.DLL"
    chart_dll_unix = os.path.join(office_root, "Office16", "CHART.DLL")

    if os.path.isfile(fm20_unix):
        typelib_key = r"HKLM\Software\Classes\TypeLib\{0D452EE1-E08F-101A-852E-02608C4D0BB4}\2.0\0\win64"
        dobj_key = r"HKLM\Software\Classes\CLSID\{1C3B4210-F441-11CE-B9EA-00AA006B1A69}\InprocServer32"
        progid_key = r"HKLM\Software\Classes\Forms.DataObject.1\CLSID"
        if not reg_exists(typelib_key, "") or not reg_value_equals(dobj_key, "", fm20_win) or not reg_exists(progid_key, ""):
            subprocess.run(
                ["wine", "regsvr32", "/s", fm20_win],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                check=False,
            )
            # Ensure MSForms 2.0 TypeLib entries exist for both win64 and win32
            tl_root = r"HKLM\Software\Classes\TypeLib\{0D452EE1-E08F-101A-852E-02608C4D0BB4}\2.0"
            reg_add_default(tl_root, "REG_SZ", "Microsoft Forms 2.0 Object Library")
            reg_add_default(tl_root + r"\0\win64", "REG_SZ", fm20_win)
            reg_add_default(tl_root + r"\0\win32", "REG_SZ", fm20_win)
            reg_add_default(tl_root + r"\FLAGS", "REG_SZ", "0")
            reg_add_default(tl_root + r"\HELPDIR", "REG_SZ", fm20_dir)
            # Ensure native DataObject CLSID points to FM20.DLL (not Assembly-only .NET CCW)
            for root in (
                r"HKLM\Software\Classes\CLSID\{1C3B4210-F441-11CE-B9EA-00AA006B1A69}",
                r"HKLM\Software\Classes\Wow6432Node\CLSID\{1C3B4210-F441-11CE-B9EA-00AA006B1A69}",
            ):
                reg_add_default(root + r"\InprocServer32", "REG_SZ", fm20_win)
                reg_add(root + r"\InprocServer32", "ThreadingModel", "REG_SZ", "Apartment")
                reg_add_default(root + r"\ProgID", "REG_SZ", "Forms.DataObject.1")
                reg_add_default(root + r"\TypeLib", "REG_SZ", "{0D452EE1-E08F-101A-852E-02608C4D0BB4}")
            # Ensure top-level ProgID keys exist so VBScript CreateObject("Forms.DataObject.1") resolves
            reg_add_default(r"HKLM\Software\Classes\Forms.DataObject.1", "REG_SZ", "Microsoft Forms 2.0 DataObject")
            reg_add_default(r"HKLM\Software\Classes\Forms.DataObject.1\CLSID", "REG_SZ", "{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")
            reg_add_default(r"HKLM\Software\Classes\Forms.DataObject", "REG_SZ", "Microsoft Forms 2.0 DataObject")
            reg_add_default(r"HKLM\Software\Classes\Forms.DataObject\CLSID", "REG_SZ", "{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")
            reg_add_default(r"HKLM\Software\Classes\Forms.DataObject\CurVer", "REG_SZ", "Forms.DataObject.1")
            print("Registered MSForms 2.0 TypeLib, ProgIDs, and native DataObject CLSID")

    if os.path.isfile(chart_dll_unix):
        chart_ps_key = r"HKLM\Software\Classes\Interface\{F07F61DB-0EE4-478D-8052-4C2E04BA33C5}\ProxyStubClsid32"
        if not reg_exists(chart_ps_key, ""):
            # CHART.DLL triggers __fastfail (c0000409) when loaded via regsvr32 outside an Office host,
            # so register its 16 MIDL ProxyStub interfaces directly.
            ps_clsid = "{FCB5F60C-BC75-4965-AC99-8B70FD508936}"
            chart_iids = (
                "{FCB5F60C-BC75-4965-AC99-8B70FD508936}",  # COMChartOMHost
                "{0A754C1B-B81A-489C-BE49-88A1FB297BE8}",  # COMChartSuggestionsHost
                "{2C99F81E-D1B8-434A-BC5F-C68703A80BB0}",  # COMChartFilterSink
                "{865BCA43-F253-468B-BCD7-3708DC10FEF7}",  # COMSeriesDimensionInfoProvider
                "{687B3145-6096-4653-A0D2-D5182DF2673A}",  # COMChartUISink
                "{1587AE47-FB18-4CCC-A858-0B82D91E190D}",  # COMChartUIHost
                "{1884A848-463A-425E-8AA0-75433DB0998F}",  # COMChartDataPointTrackerHost
                "{CB588855-0D8A-4D03-86F4-B7DD2D0B391E}",  # COMChartDataSink
                "{F92C2679-7D4E-4149-91DF-8730F0B6FCC7}",  # COMChartDataSource
                "{8DB254A1-D6D6-4FD8-9604-2611BF803675}",  # COMChartFilterHost
                "{C63837FD-46FB-461B-BCD8-6730F0E5A137}",  # COMChartDataHostFactory
                "{69D4B83B-A495-4C10-9F59-AAA5EF964B48}",  # ChDataSource
                "{22118F64-C6C9-4CF1-ACD5-9082B4725494}",  # ChDataSink
                "{5288F386-C6B5-4E99-BB0F-E7854808C7D9}",  # ChAutoPivot
                "{63FA9988-3004-4449-A54B-A6376492BF4A}",  # ChProjectDataQuery
                "{F07F61DB-0EE4-478D-8052-4C2E04BA33C5}",  # ChDataSourceFactory
            )
            clsid_root = rf"HKLM\Software\Classes\CLSID\{ps_clsid}"
            reg_add_default(clsid_root, "REG_SZ", "PSFactoryBuffer")
            reg_add_default(clsid_root + r"\InprocServer32", "REG_SZ", chart_dll_win)
            reg_add(clsid_root + r"\InprocServer32", "ThreadingModel", "REG_SZ", "Both")
            for iid in chart_iids:
                reg_add_default(rf"HKLM\Software\Classes\Interface\{iid}\ProxyStubClsid32", "REG_SZ", ps_clsid)
            print("Registered Office16 CHART.DLL 16-interface ProxyStub")

    for cls in (
        "Windows.Web.Http.Filters.HttpBaseProtocolFilter",
        "Windows.Web.Http.HttpClient",
        "Windows.Web.Http.HttpMethod",
        "Windows.Web.Http.HttpRequestMessage",
    ):
        winrt_key = rf"HKLM\Software\Microsoft\WindowsRuntime\ActivatableClassId\{cls}"
        if not reg_value_equals(winrt_key, "DllPath", r"C:\windows\system32\windows.web.dll"):
            reg_add(winrt_key, "DllPath", "REG_SZ", r"C:\windows\system32\windows.web.dll")
            reg_add(winrt_key, "ActivationType", "REG_DWORD", "0")
            reg_add(winrt_key, "Threading", "REG_DWORD", "0")
            reg_add(winrt_key, "TrustLevel", "REG_DWORD", "0")
            print(f"Registered WinRT ActivatableClassId {cls}")


def reg_add_default(key: str, reg_type: str, data: str) -> None:
    subprocess.run(
        ["wine", "reg", "add", key, "/ve", "/t", reg_type, "/d", data, "/f"],
        check=True,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )


def reg_value_equals(key: str, value: str, expected: str) -> bool:
    cmd = ["wine", "reg", "query", key, "/ve" if not value else "/v"]
    if value:
        cmd.append(value)
    r = subprocess.run(cmd, capture_output=True)
    out = r.stdout.decode("utf-8", errors="ignore") + r.stdout.decode("gbk", errors="ignore")
    return r.returncode == 0 and expected.lower() in out.lower()


def main() -> int:
    wineprefix = os.environ.get("WINEPREFIX")
    if not wineprefix:
        return 0

    office_root = os.path.join(wineprefix, "drive_c", "Program Files", "Microsoft Office", "root")
    register_msforms_and_com(office_root)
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
