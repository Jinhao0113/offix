#!/usr/bin/env bash
# Runs inside the Wine sandbox to initialize graphics, locale, services, and run the command.
set -eu
trap "wineserver -k && wineserver -w || true" EXIT

if [[ -n ${OFFICE_DPI:-} || ${OFFICE_INTERACTIVE_GRAPHICS:-0} == 1 ]]; then
  export FONTCONFIG_FILE=/runtime/fontconfig-grayscale.conf
  export XENVIRONMENT=/runtime/xresources-grayscale
fi

if [[ -n ${OFFICE_DPI:-} || ${OFFICE_UNDECORATED:-0} == 1 || -n ${OFFICE_WINED3D_RENDERER:-} || ${OFFICE_INTERACTIVE_GRAPHICS:-0} == 1 || -n ${OFFICE_INPUT_STYLE:-} || ${OFFICE_WAYLAND:-0} == 1 || -n ${WAYLAND_DISPLAY:-} || -n ${DISPLAY:-} ]]; then
  if [[ ${OFFICE_WAYLAND:-0} == 1 || ( -n ${WAYLAND_DISPLAY:-} && -z ${DISPLAY:-} ) ]]; then
    wine reg add 'HKCU\Software\Wine\Drivers' /v Graphics /t REG_SZ /d wayland /f >>service.log 2>&1
    wine reg add 'HKCU\Software\Wine\AppDefaults\winword.exe\Wayland Driver' /v AppId /t REG_SZ /d office-for-linux-word /f >>service.log 2>&1
    wine reg add 'HKCU\Software\Wine\AppDefaults\excel.exe\Wayland Driver' /v AppId /t REG_SZ /d office-for-linux-excel /f >>service.log 2>&1
    wine reg add 'HKCU\Software\Wine\AppDefaults\powerpnt.exe\Wayland Driver' /v AppId /t REG_SZ /d office-for-linux-powerpoint /f >>service.log 2>&1
    wine reg add 'HKCU\Software\Wine\AppDefaults\winecfg.exe\Wayland Driver' /v AppId /t REG_SZ /d office-for-linux-settings /f >>service.log 2>&1
  else
    wine reg add 'HKCU\Software\Wine\Drivers' /v Graphics /t REG_SZ /d x11 /f >>service.log 2>&1
  fi
  if [[ -n ${OFFICE_DPI:-} ]]; then
    wine reg add 'HKCU\Control Panel\Desktop' /v LogPixels /t REG_DWORD /d "$OFFICE_DPI" /f >>service.log 2>&1
    wine reg add 'HKCU\Software\Wine\Fonts' /v LogPixels /t REG_DWORD /d "$OFFICE_DPI" /f >>service.log 2>&1
    wine reg add 'HKCU\System\CurrentControlSet\Hardware Profiles\Current\Software\Fonts' /v LogPixels /t REG_DWORD /d "$OFFICE_DPI" /f >>service.log 2>&1
  fi
  if [[ -n ${OFFICE_DPI:-} || ${OFFICE_INTERACTIVE_GRAPHICS:-0} == 1 ]]; then
    wine reg add 'HKCU\Control Panel\Desktop' /v FontSmoothing /t REG_SZ /d 2 /f >>service.log 2>&1
    wine reg add 'HKCU\Control Panel\Desktop' /v FontSmoothingType /t REG_DWORD /d 1 /f >>service.log 2>&1
    wine reg add 'HKCU\Control Panel\Desktop' /v FontSmoothingGamma /t REG_DWORD /d 1400 /f >>service.log 2>&1
    wine reg add 'HKCU\Control Panel\Desktop' /v FontSmoothingOrientation /t REG_DWORD /d 2 /f >>service.log 2>&1
  fi
  if [[ ${OFFICE_UNDECORATED:-0} == 1 ]]; then
    for exe in WINWORD.EXE EXCEL.EXE POWERPNT.EXE; do
      wine reg add "HKCU\Software\Wine\AppDefaults\\$exe\X11 Driver" /v Decorated /t REG_SZ /d N /f >>service.log 2>&1
      wine reg add "HKCU\Software\Wine\AppDefaults\\$exe\X11 Driver" /v Managed /t REG_SZ /d Y /f >>service.log 2>&1
    done
  fi
  if [[ -n ${OFFICE_INPUT_STYLE:-} ]]; then
    wine reg add 'HKCU\Software\Wine\X11 Driver' /v UseXIM /t REG_SZ /d Y /f >>service.log 2>&1
    wine reg add 'HKCU\Software\Wine\X11 Driver' /v InputStyle /t REG_SZ /d "$OFFICE_INPUT_STYLE" /f >>service.log 2>&1
  fi
  if [[ -n ${OFFICE_WINED3D_RENDERER:-} ]]; then
    wine reg add 'HKCU\Software\Wine\Direct3D' /v renderer /t REG_SZ /d "$OFFICE_WINED3D_RENDERER" /f >>service.log 2>&1
  fi
  wineserver -w && wineserver -k || true
fi

wineserver -p
wineboot -u >>service.log 2>&1
wine reg add "HKLM\SYSTEM\CurrentControlSet\Control\Nls\Language" /v InstallLanguage /t REG_SZ /d 0804 /f >>service.log 2>&1
wine reg add "HKLM\SYSTEM\CurrentControlSet\Control\Nls\Language" /v Default /t REG_SZ /d 0804 /f >>service.log 2>&1
wine reg add "HKCU\Software\Microsoft\Office\16.0\Common\LanguageResources" /v InstallLanguage /t REG_DWORD /d 2052 /f >>service.log 2>&1
wine reg add "HKCU\Software\Microsoft\Office\16.0\Common\LanguageResources" /v UILanguageTag /t REG_SZ /d zh-CN /f >>service.log 2>&1
wine reg add "HKCU\Software\Microsoft\Office\16.0\Common\LanguageResources" /v LocaleName /t REG_SZ /d zh-CN /f >>service.log 2>&1
for gkey in "HKCU\Software\Microsoft\Office\16.0\Common\Graphics" \
            "HKCU\Software\Policies\Microsoft\Office\16.0\Common\Graphics"; do
  wine reg add "$gkey" /v DisableHardwareAcceleration /t REG_DWORD /d 1 /f >>service.log 2>&1
  wine reg add "$gkey" /v DisableAnimations /t REG_DWORD /d 1 /f >>service.log 2>&1
  if [[ ${OFFICE_FAKE_TERMINAL_SERVER:-${OFFICE_INTERACTIVE_GRAPHICS:-0}} == 1 ]]; then
    wine reg add "$gkey" /v FakeTerminalServer /t REG_DWORD /d 1 /f >>service.log 2>&1
  fi
done
wine reg add "HKCU\Software\Policies\Microsoft\Office\16.0\Common\Graphics" /v RenderTechnology /t REG_DWORD /d 1 /f >>service.log 2>&1

if [[ ${OFFICE_INTERACTIVE_GRAPHICS:-0} == 1 ]]; then
  rm -rf "$WINEPREFIX/drive_c/users"/*/AppData/Local/Microsoft/FontCache/4/PreviewFont
  python3 /runtime/register-vba-msi.py >>service.log 2>&1 || true
fi

if [[ ${OFFICE_KEEP_RECOVERY:-0} != 1 ]]; then
  for k in Word Excel PowerPoint; do
    wine reg delete "HKCU\Software\Microsoft\Office\16.0\\$k\Resiliency" /f >>service.log 2>&1 || true
  done
fi

for rootkey in "HKLM\Software\Microsoft\WindowsRuntime\ActivatableClassId\Windows.Security.EnterpriseData.ProtectionPolicyManager" \
               "HKLM\Software\Wow6432Node\Microsoft\WindowsRuntime\ActivatableClassId\Windows.Security.EnterpriseData.ProtectionPolicyManager"; do
  wine reg add "$rootkey" /v DllPath /t REG_SZ /d "C:\windows\system32\efswrt.dll" /f >>service.log 2>&1
  wine reg add "$rootkey" /v Threading /t REG_DWORD /d 0 /f >>service.log 2>&1
  wine reg add "$rootkey" /v TrustLevel /t REG_DWORD /d 0 /f >>service.log 2>&1
done

for service in SamSs ClickToRunSvc; do
  wine sc start "$service" >>service.log 2>&1 || true
  for i in $(seq 1 30); do
    if wine sc query "$service" 2>/dev/null | grep -q RUNNING; then
      echo "$service RUNNING at $i" >>service.log
      break
    fi
    if [[ $i == 30 ]]; then
      echo "$service failed to reach RUNNING" >&2
      exit 1
    fi
    sleep 1
  done
done

"$@"
