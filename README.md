# Office 2024 on Linux

**Office 2024 Home 和 LTSC 均可在 Wine 下离线安装并只读打开中文文档。** 阶段 4 已在 Wine 下打通 LTSC WMI / KMS v6 激活（`OSPP.VBS /dstatus` 返回 `---LICENSED---`），但 LTSC 本体因 `Mso30win32client.dll!AuthenticateStorage` 要求微软 `sppsvc.exe` 私钥响应 `SLSetAuthenticationData` RSA-2048 双向认证而保持只读。**阶段 5 已打通 Home 2024 Current（`16.0.20625.20262`）的 OneAuth + Edge WebView2 159 登录链路**：通过补齐 Wine 12.0-rc3 的 `wintrust`、`kernel32`、`officecompat`、`kernelbase`（`VS_VERSION_INFO`）、`windows.globalization`（`ILanguageStatics`）和 `windows.web`（`IJsonObjectStatics`），自动化探针已能完整通过“登录以设置 Office”→ WebView2 登录窗 → 个人帐户选择 → 微软个人帐户验证页（无 `msedge_elf` 崩溃转储、无 `7q6ca`/`0x80040154`、无 `53u4r`/`12009`）。最终云端 vNext 许可下发与编辑态解锁需使用你本人已绑定 Home 2024 许可的微软帐户交互登录验证。

[Home Excel](evidence/phase3/home-EXCEL.png) · [LTSC Excel](evidence/phase3/ltsc-EXCEL.png) · [阶段 3 回归](evidence/phase3/results.txt) · [Windows KMS](evidence/phase4/windows-ltsc-kms.txt) · [Wine OSPP KMS](evidence/phase4/wine-ltsc-ospp.txt) · [认证边界证据](evidence/phase4/wine-ltsc-auth-gate.txt) · [阶段 5 登录](evidence/phase5/signin.png) · [实验矩阵与限制](RESEARCH.md)

## 直接启动 Windows 对照机

在项目根目录运行以下任意一条。默认离线，关机后保留改动。

| 命令 | 内容 | 关机快照 |
|---|---|---|
| `./lab/vm start win10` | 纯净 Windows 10 专业版 22H2 中文 x64 | `win10-clean` |
| `./lab/vm start ltsc` | 同一系统，Office LTSC 专业增强版 2024 | `ltsc-installed` |
| `./lab/vm start home` | 同一系统，Office 家庭版 2024 | `home-installed` |

三台均使用 QEMU 10.2 / KVM、6 vCPU、8 GiB 内存和独立的 96 GiB 稀疏磁盘，实际合计约 37 GiB。直接启动，无需 sudo。它们没有注册到系统 libvirt，原有的 win10、win11 保持不变。测试账户为本地管理员 `OfficeLab`，密码为空。首次登录已完成。Windows 与 Office 均未执行激活。

- 用 `./lab/vm trial ltsc` 临时试验。它基于磁盘**当前状态**启动，退出即丢弃本次写入。替换末尾的版本名即可测试另一台。
- 用 `./lab/vm list` 列出关机快照。关机后用 `./lab/vm restore ltsc --discard-current` 回到安装完成、首次打开 Word 之前。恢复会丢弃该盘快照之后的变更。可将 ltsc 替换为 home 或 win10。
- 用 `./lab/vm start home --network` 启用 QEMU 用户态网络。用 `./lab/vm start ltsc --campus` 启用同样的网络并将原始 UstcKms.bat 放在只读光盘中，不自动运行。阶段 4 已在隔离覆写盘上实测：`kms.ustc.edu.cn`（`222.195.70.156:1688`）仅提供 Windows KMS，对 Office 2024 返回 `0xC004F042`；`UstcKms.bat` 中的 `222.195.70.164:1688` 可在 Windows 10 和 Wine 下同时激活 Office 2024 LTSC（详见 [windows-ltsc-kms.txt](evidence/phase4/windows-ltsc-kms.txt)）。该选项仅用于 LTSC。三台来自同一 Windows 安装，不能当成三个独立的 KMS 客户端计数。

[快照检查](evidence/snapshots.txt)通过。已将每个快照导出，再用 qemu-img compare 与对应关机磁盘比对，三份内容一致。已用临时写层验证 Word 首次启动，参见 [Home](evidence/home-word.png) 和 [LTSC](evidence/ltsc-word.png)。

## 在本机复现 Wine 构建与运行

```bash
# 1. 构建补丁版 sppc.dll / slc.dll / efswrt.dll / wbemprox.dll / wbemdisp.dll / cscript.exe 及校验后的 combase.dll 副本
./lab/build-wine

# 2. 重新生成并校验全部 5 个补丁，跑 Windows 字节级对照测试
./lab/make-patch
./lab/check-sppc

# 3. 在只读黄金前缀的隔离副本上启动三个应用（或直接打开中文测试文档）
./lab/run-apps home
./lab/run-apps ltsc
./lab/run-apps home docs
./lab/run-apps ltsc docs

# 4. 可选：在隔离副本上通过校园网 KMS v6 激活 LTSC 并运行编辑/保存检测
./lab/activate-ltsc 222.195.70.164
./lab/test-ltsc-edit <activate-ltsc 输出目录>

# 5. Home 2024 Current（16.0.20625.20262）OneAuth + WebView2 准备、探针与交互登录
./lab/build-home-compat
./lab/home2024 setup
./lab/home2024 probe
# 在 X11 / XWayland 桌面下启动并登录（请先在 https://setup.office.com 将零售密钥绑定到微软帐户，不要点击“我有产品密钥”）
./lab/home2024 word
# 登录完成后校验 Word / Excel / PowerPoint 可编辑态与保存持久化
./lab/home2024 edit
```

Home 2024 Current 兼容构建与脚本：
- [lab/build-home-compat](lab/build-home-compat)：校验 Wine 12.0-rc3 上游源码摘录 SHA-256（`lab/*.sha256`）并将 15 个兼容 DLL、`winecfg.exe` 与 `explorer.exe` 编译至 `.local/build/home/`（`-Wall -Werror`）：
  - `wintrust.dll`（[patches/wine-home-wintrust.patch](patches/wine-home-wintrust.patch)）：修复 `SoftpubCleanup` 文件句柄归属，打通 Current 通道安装校验。
  - `kernel32.dll`（[patches/wine-home-kernel32.patch](patches/wine-home-kernel32.patch)）与 `officecompat.dll`（[lab/officecompat.c](lab/officecompat.c)）：补齐 `SetFileShortNameW/A`、`FindPackagesByPackageFamily` 以及 `user32.dll` 的 `CalculatePopupWindowPosition` / `InheritWindowMonitor` 回退查找，对 `QueueUserAPC2` 返回 `NULL`（`ERROR_PROC_NOT_FOUND`）以避免帮助/WebView2 触发 Wine `call_user_apc_dispatcher` `0xe0000002` 崩溃，并链接 `version.rc` 保留 `10.0.19045.5796` `VS_VERSION_INFO`。
  - `kernelbase.dll`（[patches/wine-home-kernelbase.patch](patches/wine-home-kernelbase.patch)）：无损保留原版 377,062 字节 `WINE_REGISTRY` 资源并补齐 `VS_VERSION_INFO 10.0.19045.5796`（修复 Edge WebView2 159 `msedge_elf.dll` 因缺失 `kernelbase.dll` 版本信息触发 `0x80000003` 崩溃），对 `QueueUserAPC2` 返回 `NULL`（`ERROR_PROC_NOT_FOUND`），并在 `SetEnvironmentVariableW` 中忽略 `COREWEBVIEW2_FORCED_HOSTING_MODE=COREWEBVIEW2_HOSTING_MODE_WINDOW_TO_VISUAL`，使帮助侧边栏回退至标准 `HWND` WebView2 宿主而非调用 Wine 未实现的 `DCompositionCreateDevice2` stub（修复 `0x80004001` /“无法启动此功能”）。
  - `windows.globalization.dll`（[patches/wine-home-globalization.patch](patches/wine-home-globalization.patch)）：实现 `ILanguageStatics`（`IsWellFormed`、`get_CurrentInputMethodLanguageTag`）。
  - `windows.web.dll`（[patches/wine-home-web.patch](patches/wine-home-web.patch)）：实现 `IJsonObjectStatics`（`Parse`、`TryParse`，复用 `json_value_factory`），并补齐 `JsonArray`（`IVector`/`IVectorView`/`IIterable`/`IIterator`/`IJsonValue`/`IStringable`）、`JsonObject`（`IMap`/`IJsonValue`/`IStringable`）与 `JsonValue` 的序列化（`Stringify`），消除点击“帮助”按钮时触发的 `0xe0000002` 崩溃。
  - `wininet.dll`（[patches/wine-home-wininet.patch](patches/wine-home-wininet.patch)）与 `winhttp.dll`（[patches/wine-home-winhttp.patch](patches/wine-home-winhttp.patch)）：接受 OneAuth 登录换票阶段调用的未实现选项（含 WinINet `Option 11` / stub 选项及 WinHTTP `>= 128` 调优选项，链接仓库内置 `source/wine/libs/zlib/` 编译的静态 `libz.a`），修复实名登录确认后的 `Tag: 53u4r / Code: 12009`。
  - `d2d1.dll`（[patches/wine-home-d2d1.patch](patches/wine-home-d2d1.patch)）：修复 `PushAxisAlignedClip` 在高 DPI 下的变换顺序（先变换后乘 DPI）、`D2D1_UNIT_MODE_PIXELS` 下的 DPI 缩放（保留 `GetDpi`/`SetDpi` 原值），在 `svg.c` 中补充最小 `ID2D1SvgElement` 根元素以消除 `0x1e3c3840` 崩溃（Excel 180 DPI 与 Word/PowerPoint 空启动），补齐 `ID2D1CommandList`（`EndDraw`/`Close`/`begin_draw`/`DrawImage` `ID2D1CommandSink` 回放）与 `ID2D1Effect`（`DrawImage` 中处理 `2DAffineTransform`、`Scale`、`Crop`、`Composite`/`Blend`/`ArithmeticComposite`、色彩透传并干净跳过 `Shadow`），修复 PowerPoint SVG 渲染管线缺陷（`d2d_cl_sink_Clear`、`CLSID_D2D1ColorMatrix`、`CLSID_D2D1GaussianBlur` 17 点双环高斯光晕、`DrawImage`/`DrawBitmap` 嵌套不透明度透传、`PushLayer`/`PopLayer`、`geometry.c` 三次贝塞尔自适应细分与共线毛刺消除、`shape_vs_code_outline` 斜接钳制），新增可切换抗锯齿模式（`shader` 解析 AA 覆盖曲线填充/曲线描边/直线描边、`msaa` 4× MSAA 离屏目标与自动 Seed/Resolve、`both` 组合模式、`off` 原始行为；默认 `shader`，通过 `HKCU\Software\Wine\[AppDefaults\<app>\]Direct2D\AntialiasMode` 或环境变量 `WINE_D2D_AA_MODE` 控制），并改进文字渲染（1× 256 级灰度掩码、3→1 盒式降采样、≤320 eff_ppem 位图光栅化）。
  - `dxgi.dll`（[patches/wine-home-dxgi.patch](patches/wine-home-dxgi.patch)）：保留 `FLIP_SEQUENTIAL` / `FLIP_DISCARD` / `SEQUENTIAL` 交换链的双真实后缓冲（`b0 != b1`、`BufferCount=2`），并在 `Present` 后同步拷贝 `back_buffers[count-1]` → `back_buffers[0]`，在兼容双缓冲调用方的同时修复 Wine `Present1` 忽略脏矩形导致的光标/文字交替闪烁、悬停顶栏错乱与“文件”页闪回旧画面。
  - `virtdisk.dll`（[patches/wine-home-virtdisk.patch](patches/wine-home-virtdisk.patch)、[lab/virtdisk.sha256](lab/virtdisk.sha256)）：`GetStorageDependencyInformation` 返回 `ERROR_VIRTDISK_NOT_VIRTUAL_DISK`（`0xC03A0015`）而非 `ERROR_SUCCESS`（`NumberEntries=0`），修复下载模板时触发的 `0xFFFFFFFFFFFFFFFF` 页故障。
  - `msctf.dll`（[patches/wine-home-msctf.patch](patches/wine-home-msctf.patch)、[lab/msctf.sha256](lab/msctf.sha256)）：将 TSF 的 `OnSelectionChange` / `OnLayoutChange` / `OnTextChange`（`ITextStoreACP`/`ITextStoreACP2` `GetSelection` + `GetTextExt`）与隐藏 Win32 光标（`GetGUIThreadInfo` `rcCaret`）桥接至 `NtUserCallTwoParam_SetIMECompositionRect` 更新 XIM `XNSpotLocation`，并通过 50ms 合并定时器异步触发、对相同 `(hwnd, x, y)` 去重及在 `Context_Uninitialize`/`Destructor` 清理定时器，修复中文输入法候选窗固定在左下角以及快速方向键/编辑时同步 `RequestLock` + XIM 往返导致的按键偶发卡死。
  - `xmllite.dll`（[patches/wine-home-xmllite.patch](patches/wine-home-xmllite.patch)、[lab/xmllite.sha256](lab/xmllite.sha256)）：修复 Wine 12.0-rc3 `IXmlWriter::WriteAttributeString` 在检查当前命名空间去重时错传前缀 `L"xmlns"` 而非 `local` 名导致的重复 `xmlns:s` 声明（同时补齐 `ns->prefix` 空指针检查与默认 `xmlns` 去重），解决 OneDrive `CellStorageService` SOAP 请求返回 `503 OriginConnectionAborted` 导致无法下载/打开文件的问题。
  - `winecfg.exe`（[patches/wine-home-winecfg.patch](patches/wine-home-winecfg.patch)、[lab/winecfg.sha256](lab/winecfg.sha256)）：在“显示”选项卡增加中文化 **Direct2D 抗锯齿** 下拉选项（`着色器抗锯齿 (推荐)` / `4x MSAA 多重采样` / `着色器 + 4x MSAA` / `关闭 (Wine 默认)`），在“桌面整合”选项卡增加 **文件对话框** 模式选择（`Ubuntu 原生文件管理器 (推荐)` / `智能切换 (仅无扩展控件时用原生)` / `Wine 内置窗口 (经典兼容)`，写入 `HKCU\Software\Wine\FileDialog\Mode`）；可通过 `./lab/home2024 winecfg` 直接启动设置。
  - `comdlg32.dll`（[patches/wine-home-comdlg32.patch](patches/wine-home-comdlg32.patch)、[lab/comdlg32.sha256](lab/comdlg32.sha256)）：默认优先通过宿主桥接（[lab/host-ui-bridge.py](lab/host-ui-bridge.py)）调用 Ubuntu 原生 `xdg-desktop-portal` `FileChooser`（覆盖 `IFileOpenDialog` / `IFileSaveDialog` 及 `GetOpenFileNameW` / `GetSaveFileNameW`，即使存在 `IFileDialogCustomize` 控件也默认使用原生选择器，并在弹窗关闭后恢复原前台窗口与键盘焦点，弹窗内提供“对话框模式 / 高级选项”下拉一键切回 Windows 高级对话框）；回退内置 `itemdlg` 同步升级为 `560×360` DLU、顶部可输入地址栏（支持回车跳转）、详细信息视图、上下 1px 分隔线、DPI 自适应叠行布局，并在 CJK 环境下保留 `MS Shell Dlg` 避免单行编辑框中文方块。完整保留 `VS_VERSION_INFO` 与 `COMDLG32_CLASSES_R_RES`。
  - `explorer.exe`（[patches/wine-home-explorer.patch](patches/wine-home-explorer.patch)、[lab/explorer.sha256](lab/explorer.sha256)）：保留 Wine 后台桌面/系统托盘服务（`/desktop`、`desktop.c`、`systray.c` 不变），将独立目录打开及 `/select,` 请求转发给宿主 Ubuntu 文件管理器（`org.freedesktop.FileManager1` / `nautilus`），并将回退窗口默认尺寸提升至 `960×640`。
  - `dwmapi.dll`（[patches/wine-home-dwmapi.patch](patches/wine-home-dwmapi.patch)、[lab/dwmapi.sha256](lab/dwmapi.sha256)）：仅在 `OFFICE_UNDECORATED=1`（且未设 `HOME2024_KEEP_BORDER=1`）下的 Word / Excel / PowerPoint 进程中，通过线程级 `WH_CBT` 钩子以 `SWP_NOACTIVATE | SWP_NOZORDER` 无焦点干扰地隐藏 `MSO_BORDEREFFECT_WINDOW_CLASS` 8px 不透明外框条，并将 `OpusApp` / `XLMAIN` / `PPTFrameClass` 的 `WM_NCCALCSIZE` 内边距归零（最大化时按工作区裁剪）、跳过默认 `WM_NCPAINT`，同时屏蔽 `Alt+Shift` / `Alt+Ctrl` 切输入法时误触发的 `SC_KEYMENU` 功能区菜单捕获，消除窗口最外圈白框。
- [lab/home2024](lab/home2024)、[lab/home-config](lab/home-config)、[lab/home-deps](lab/home-deps)、[lab/check-home-login.py](lab/check-home-login.py)：准备独立于黄金前缀的 `.local/home2024-ready`（含 `LicensingNext=2`、`DisableOneAuth=0`、`ExternalFeatureOverrides` 与 Edge WebView2 159 运行时），并在每次运行前自动同步 `.local/build/home/` 的 15 个 DLL、`winecfg.exe` 与 `explorer.exe`（同时写入 `windows/` 与 `windows/system32/`）到对应前缀，不会覆盖已有登录状态。支持 `./lab/home2024 explorer [path]` 直接测试文件管理器桥接；交互模式（`word|excel|powerpoint|winecfg|explorer`，不影响 `setup|probe|edit` 隔离）额外读写挂载宿主 `$HOME` 以及 `$HOME` 下子挂载点、`/run/media/$USER/*`、`/media/$USER/*`、`/mnt/*` 和 `$HOME` / `user-dirs.dirs` 中指向外部目录的符号链接（例如独立分区的 `~/下载`；同时保持 `--setenv HOME /work` 隔离 Wine 配置），并启动 `/usr/bin/python3` 运行的令牌认证桥接 [lab/host-ui-bridge.py](lab/host-ui-bridge.py)（默认目录自动识别中文 XDG 目录，可用 `HOME2024_FILE_DIALOG_MODE=native|auto|wine` 与 `HOME2024_EXPLORER_MODE=wine` 覆盖）。三个应用入口（`word|excel|powerpoint`）统一使用空参数（`args=()`）打开各自的开始/欢迎页，并额外启用：
  - 真实 GPU 自动选择与直通（检测 `/sys/class/drm/card*` 中已连接的显示器，默认仅绑定当前显示的 AMD/Intel 核显节点与 Mesa/RADV，避免无关 NVIDIA 节点触发 `10de:2c05` 警告；可用 `HOME2024_GPU=amd|nvidia|all`、`HOME2024_SWRAST=1`、`HOME2024_RENDERER=vulkan` 覆盖）。
  - 顶栏与定位修复：按应用设置 `X11 Driver` `Decorated=N` / `Managed=Y`，消除 WM 标题栏与 Office 自绘顶栏的坐标偏移。
  - 编辑闪烁与大块黑屏修复：启用 `FakeTerminalServer=1`（配合 `DisableHardwareAcceleration=1`、`RenderTechnology=1`），消除 Word 画布全黑及 `swapchain_blit_gdi` 失败（保持 `run-apps` 离线基线不变）。
  - 高分辨率屏幕优化：在 `wineboot -u` 启动 `explorer.exe` 前写入自动检测的 `LogPixels`（上限放宽至原生 `192 DPI` 整数倍缩放，可用 `HOME2024_DPI` 覆盖）、灰度字体平滑并透传 `XCURSOR_SIZE` / `XCURSOR_THEME`。
  - 中文输入法（XIM / IBus）透传：交互模式透传宿主 `XMODIFIERS`（若未设置则自动通过 `xprop -root XIM_SERVERS` 读取 `@server=<name>` 并合成 `@im=<name>`）及 `GTK_IM_MODULE` / `QT_IM_MODULE` / `QT_IM_MODULES`，并在 `HKCU\Software\Wine\X11 Driver` 写入 `UseXIM=Y` 与 `InputStyle=overthespot`（可用 `HOME2024_INPUT_STYLE=onthespot|overthespot|offthespot|root` 覆盖），避免 `bwrap --clearenv` 屏蔽输入法以及 `ibus-x11` 在 `onthespot` 模式下抑制预编辑窗。
  - 沙箱 `xdg-open`（[lab/sandbox-xdg-open](lab/sandbox-xdg-open)）：覆盖绑定 `/usr/bin/xdg-open`，避免沙箱内点击“帮助”时拉起 Linux Chrome 触发 AppArmor `zygote_host_impl_linux.cc:145` 核心转储（外部 URL 仅记录到 stderr）。
  - 字体下拉与数学公式修复（[lab/office-start](lab/office-start)、[lab/fontconfig-grayscale.conf](lab/fontconfig-grayscale.conf)、[lab/xresources-grayscale](lab/xresources-grayscale)、[lab/register-vba-msi](lab/register-vba-msi)）：启动前清理会引发 Wine `win32u` `font_lock` 死锁的 `FontCache\4\PreviewFont` 云端预览缓存（回退至随包 `Office16\flat_officeFontsPreview.ttf`）；通过 `FONTCONFIG_FILE=/lab/fontconfig-grayscale.conf`（同时强制 `antialias=true`、`hinting=true`、`hintstyle=hintslight`、`embeddedbitmap=false` 避免内嵌点阵毛边）、`XENVIRONMENT=/lab/xresources-grayscale` 及注册表 `FontSmoothingType=1` / `FontSmoothingOrientation=2` 全面关闭子像素 LCD（`WINE_GGO_HRGB_BITMAP`），防止滚动字体下拉框时进入 `win32u.so!get_subpixel_glyph_bitmap` 空缓冲 `SIGSEGV` 并泄漏 `font_lock` 导致无响应；幂等补齐 `VBAFiles*` 的 MSI 特性/组件/发布项及 `HKLM\Software\Microsoft\Office\FeatureListForC2RGimme` 注册表键，并以只读方式挂载 `$HOME/.local/share/fonts`（`Cambria Math` 等），修复数学公式输入运算符时的空白 `7r404` 弹窗。

关键补丁与脚本：
- [patches/wine-sppc.patch](patches/wine-sppc.patch)：许可文件存储、基于 `pkeyconfig-office.xrm-ms` 的 PID4/Win8+ 密钥校验、DCE-RPC 5.0 + KMS v6 客户端（含 3 字节轮密钥异或 AES-128-CBC 与 HMAC-SHA256 校验）、PPD 策略加载与 `SLConsumeRight`/`SLGetPolicyInformation`/`SLGetLicensingStatusInformation`；`SLSetAuthenticationData` 与 `SLGetAuthenticationResult` 保持诚实返回 `SL_E_NOT_SUPPORTED`，不伪造微软私钥认证或授权。
- [patches/wine-efswrt.patch](patches/wine-efswrt.patch)：`Windows.Security.EnterpriseData.ProtectionPolicyManager`（`IProtectionPolicyManagerStatics2`）诚实 WinRT stub。
- [patches/wine-wmi.patch](patches/wine-wmi.patch)：`wbemprox.dll` 暴露 `SoftwareLicensingProduct`/`SoftwareLicensingService` 实时属性及 WMI 方法（`sl.c`）。
- [patches/wine-wbemdisp.patch](patches/wine-wbemdisp.patch)：为 `wbemdisp.dll` 的 `object_Invoke` 补齐 `DISPATCH_METHOD` 调用、`__CLASS.ID='...'` 投影路径回退与 `HRESULT` 透传。
- [patches/wine-wscript.patch](patches/wine-wscript.patch)：为 `cscript.exe`/`wscript.exe` 补充 `IServiceProvider` 支持以兼容 MSXML / `slerror.xml`。
- [lab/build-wine](lab/build-wine)：构建上述 x86_64/i386 DLL 与 x86_64 `cscript.exe`，同时对 Wine 12.0-rc3 `x86_64` `combase.dll` 副本中 `CoRegisterActivationFilter` 两处 `E_NOTIMPL` 返回执行严格字节校验与补丁（不修改 `.local/tools/`）。
- [lab/run-apps](lab/run-apps)：封装 `LANG=zh_CN.UTF-8`、`SamSs` → `ClickToRunSvc` 启动顺序、`vcruntime140`/`riched20` 覆盖、`efswrt` WinRT 注册、`DisableHardwareAcceleration=1` 与 `RenderTechnology=1`。
- [lab/activate-ltsc](lab/activate-ltsc)、[lab/test-ltsc-edit](lab/test-ltsc-edit)、[lab/check-edit-save.py](lab/check-edit-save.py)：在隔离副本上执行 `OSPP.VBS` KMS v6 激活并自动验证 Word/Excel/PowerPoint 编辑、保存与重开持久化。

### 应用回归

`lab/run-apps` 使用下列已有的本机安装前缀。每次会创建一个隔离副本，在本机 ext4 上占用约 6 GiB。首行打印的目录中保留日志、窗口树和截图。运行环境需提供 Xvfb、xwininfo、libXtst 和支持 XCB 的 Python Pillow。

- 默认 `apps` 模式检查三个主窗口和正常退出。加 `docs` 后会打开 [三个测试文档](lab/fixtures/)，并在私有 Xvfb 内完成中文首次向导，选择不发送可选诊断数据。
- [检查脚本](lab/check-apps.py) 在 1280×1024 下对照 [参考截图](evidence/phase3/)。Excel 选中 D4，核对网格、中文行名、三处计算结果和公式栏。Word 检查标题、正文、表格。PowerPoint 检查标题、副标题及缩略图。
- 服务未就绪、文档区域不匹配、应用提前结束或无法正常退出时，命令返回非零。窗口检查失败时查看运行目录中的 `*-failure.png` 和 `*-failure.txt`。

### 基线安装复现与校验

```bash
./lab/wine-test home stable builtin
./lab/wine-test ltsc devel msxml6
python3 lab/summary.py .local/home-devel-patched.ECjfg1
python3 lab/summary.py .local/ltsc-devel-patched.uxsyGx
sha256sum -c lab/media.sha256
sha256sum -c lab/dependencies.sha256
```

`vm/`、`.local/` 和 `source/` 是本机资产，未纳入版本控制。两个已完成的黄金安装前缀保留在 `.local/home-devel-patched.ECjfg1` 与 `.local/ltsc-devel-patched.uxsyGx`，实验脚本始终在 `--reflink=auto` 副本上运行，不会改动黄金前缀或 `.local/tools/`。早期基线原始日志保留在 [evidence/runs](evidence/runs)，Windows 与 Wine 的 ODT 配置在 [lab/odt](lab/odt)。
