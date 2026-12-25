#!/bin/bash
# Run once in a copy of the Chinese Home 2024 Current installation. Never request or store a key.
set -euo pipefail
wine reg query 'HKLM\Software\Microsoft\Office\ClickToRun\Configuration' /v ProductReleaseIds | grep -Fi Home2024Retail
wine reg add 'HKLM\Software\Wine\MSHTML\2.47.4' /v GeckoPath /d 'Z:\gecko' /f
wine reg add 'HKCU\Software\Microsoft\Office\16.0\Common\Licensing\LicensingNext' /v Home2024Retail /t REG_DWORD /d 2 /f
wine reg add 'HKLM\Software\Microsoft\Office\ClickToRun\Configuration' /v SharedComputerLicensing /t REG_SZ /d 0 /f
wine reg add 'HKLM\Software\Microsoft\Office\ClickToRun\Updates' /v UpdatesSkuToSkuBlocked /t REG_SZ /d 1 /f
wine reg add 'HKCU\Software\Microsoft\Office\16.0\Common\General' /v PreferCloudSaveLocations /t REG_DWORD /d 0 /f

# Browser-based OneAuth configuration adapted from Tombert/office365_flake, ms365.sh.
for hive in 'HKCU\Software' 'HKCU\Software\Policies' 'HKLM\Software\Policies'; do
  for value in DisableADALatopWAMOverride DisableAADWAM DisableMSAWAM EnableADAL; do
    wine reg add "$hive\Microsoft\Office\16.0\Common\Identity" /v "$value" /t REG_DWORD /d 1 /f
  done
done
wine reg add 'HKCU\Software\Microsoft\Office\16.0\Common\Identity' /v DisableOneAuth /t REG_DWORD /d 0 /f

for app in word excel powerpoint; do
  for value in TestGate.DisableBrokerForOneAuth FG.IsWebView2ForOneAuthEnabled; do
    wine reg add "HKCU\Software\Microsoft\Office\16.0\Common\ExperimentConfigs\ExternalFeatureOverrides\\$app" \
      /v "Microsoft.Office.Identity.$value" /d true /f
  done
done

timeout -k 10 240 wine /webview.exe /silent /install
runtime="$WINEPREFIX/drive_c/Program Files (x86)/Microsoft/EdgeWebView/Application"
ls "$runtime"/*/msedgewebview2.exe
wine reg add 'HKLM\System\CurrentControlSet\Services\edgeupdate' /v Start /t REG_DWORD /d 3 /f
wine reg add 'HKCU\Software\Wine\AppDefaults\msedgewebview2.exe' /v Version /d win7 /f
wine reg add 'HKCU\Control Panel\Desktop' /v FontSmoothing /t REG_SZ /d 2 /f
wine reg add 'HKCU\Control Panel\Desktop' /v FontSmoothingType /t REG_DWORD /d 2 /f
wine reg add 'HKCU\Control Panel\Desktop' /v FontSmoothingGamma /t REG_DWORD /d 1400 /f
wine reg add 'HKCU\Control Panel\Desktop' /v FontSmoothingOrientation /t REG_DWORD /d 1 /f
for exe in WINWORD.EXE EXCEL.EXE POWERPNT.EXE; do
  wine reg add "HKCU\Software\Wine\AppDefaults\\$exe\X11 Driver" /v Decorated /t REG_SZ /d N /f
  wine reg add "HKCU\Software\Wine\AppDefaults\\$exe\X11 Driver" /v Managed /t REG_SZ /d Y /f
done
wine reg add 'HKCU\Software\Wine\Drivers' /v Graphics /t REG_SZ /d wayland,x11 /f
wine reg add 'HKCU\Software\Wine\AppDefaults\winword.exe\Wayland Driver' /v AppId /t REG_SZ /d office-for-linux-word /f
wine reg add 'HKCU\Software\Wine\AppDefaults\excel.exe\Wayland Driver' /v AppId /t REG_SZ /d office-for-linux-excel /f
wine reg add 'HKCU\Software\Wine\AppDefaults\powerpnt.exe\Wayland Driver' /v AppId /t REG_SZ /d office-for-linux-powerpoint /f
wine reg add 'HKCU\Software\Wine\AppDefaults\winecfg.exe\Wayland Driver' /v AppId /t REG_SZ /d office-for-linux-settings /f
