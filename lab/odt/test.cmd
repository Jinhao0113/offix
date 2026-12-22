@echo off
setlocal
set "sku=home"
if exist D:\Office\install.exe set "sku=ltsc"
ver >COM1
echo edition=%sku% >COM1
powershell -NoProfile -Command "$s=Get-AuthenticodeSignature E:\setup.exe; $s.Status; $s.SignerCertificate.Subject; if ($s.Status -ne 'Valid') {exit 1}" >COM1
if errorlevel 1 exit /b 1
E:\setup.exe /configure E:\%sku%.xml
echo odt=%errorlevel% >COM1
reg query HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration /v ProductReleaseIds >COM1
reg query HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration /v VersionToReport >COM1
for %%i in (WINWORD EXCEL POWERPNT) do if exist "C:\Program Files\Microsoft Office\root\Office16\%%i.EXE" echo %%i.EXE found >COM1
for %%i in (Office16 root\Office16) do if exist "C:\Program Files\Microsoft Office\%%i\ospp.vbs" echo %%i\ospp.vbs found >COM1
echo done >COM1
