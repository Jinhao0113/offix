# 在 Linux 上运行 Office 2024 的可行性与实测

2026-12-22 · Ubuntu 26.04.1 x86-64 · 本机离线实验

**阶段 3 已恢复 Excel 网格、公式结果及 PowerPoint 缩略图显示。** 在 Wine 12.0-rc3 + MSXML 6 SP2 上补齐 `sppc.dll` 许可文件存储及诚实 stub（不伪造许可授权）、新增 `efswrt.dll` WinRT stub、处理 `CoRegisterActivationFilter` 与禁用硬件加速后，Home 2024（`Home2024Retail`）和 LTSC 2024（`ProPlus2024Volume`）均已通过离线安装（`odt_shell_exit=0`、`Main: returned: 0`），且 Word、Excel、PowerPoint 六个组合全部可稳定启动、完成隐私向导并零崩溃打开中文 `.docx` / `.xlsx` / `.pptx`。当前仍处于未激活/只读状态，LTSC 的 `OSPP.VBS /dstatus` 因 Wine WMI 缺少 `SoftwareLicensingProduct` 无法查询密钥。

## 1. 本机测试结果

| 环境 | Home 2024 | LTSC 2024 | 最有价值的诊断信号 |
|---|---|---|---|
| Windows 10 Pro 19045.2728 | 安装成功，Word 显示产品密钥页 | 安装成功，Word 显示隐私页 | 签名有效，ODT 返回 0，注册表产品及版本匹配 |
| Wine 11.0，内置 XML | 17002 | 17002 | 30088，合并 AppX 清单时 removeChild 返回 0x80070057 |
| Wine 12.0-rc3，内置 XML | 17002 | 17002 | 30175，OISVAPI::ConfigurePackage 在 xmlutils.cpp 第 624 行返回 0x80070057 |
| Wine 11.0，MSXML 6 SP2 | 17001 | 17001 | 服务端进程加载 XML 组件失败，出现访问异常，排队时 CoCreateInstance 返回 0x80070005 |
| Wine 12.0-rc3，MSXML 6 SP2 | 17002 | 17002 | integrator.exe 安装许可文件时报 0x80000100，Wine 记录未实现 SLInstallLicense |
| 上一组加两项 Bottles 配置 | 17002 | 17002 | 同一调用中止，启动测试也未见可编辑窗口 |
| **Wine 12.0-rc3，MSXML 6 SP2 + 补丁 `sppc`/`slc`** | **0（安装完成）** | **0（安装完成）** | `odt_shell_exit=0`，`Main: returned: 0`，`ProductReleaseIds` 与版本匹配 Windows，重启后可查回 18/30 个许可 |
| **上一组 + `efswrt` + `CoRegisterActivationFilter` + 软件渲染** | **三应用打开中文文档无崩溃** | **三应用打开中文文档无崩溃** | 未激活/只读态；Word/PPT 正常渲染中文内容，Excel 网格与部分重绘区域存在黑块 |
| **再设置 `RenderTechnology=1`** | **三个应用通过文档回归** | **三个应用通过文档回归** | Excel 单元格和公式栏、PPT 缩略图可见，Word 重绘仍有缺陷 |

表中安装数字取自 Click-to-Run 的 `Main: returned`。外层 ODT 的 shell 退出状态单独保留。详见[汇总](evidence/wine.txt)、[Home 对照日志](evidence/windows-home.txt)、[LTSC 对照日志](evidence/windows-ltsc.txt)及[阶段 1/2 归档证据](evidence/phase2/)。每个格子代表一次独立实验，未估算成功率。

## 2. 阶段 1 验收与阶段 2 阻塞定位

### 阶段 1（已完成）
- **许可文件存储**（[patches/wine-sppc.patch](patches/wine-sppc.patch)）：在 `source/wine/dlls/sppc/license.c` 实现 `SLOpen`、`SLClose`、`SLInstallLicense`、`SLGetLicense`、`SLGetLicenseFileId`、`SLUninstallLicense`、`SLGetSLIDList` 与 `SLGetLicenseInformation`，与 Windows 10 探针字节级一致（`./lab/check-sppc` 输出 `probe matches Windows` 与 `probe32 matches Windows`）。
- **离线安装与持久化**：Home（`.local/home-devel-patched.ECjfg1`）写入 18 条许可（`Home2024Retail` / `16.0.17928.20148`），LTSC（`.local/ltsc-devel-patched.uxsyGx`）写入 30 条许可（`ProPlus2024Volume` / `16.0.17932.20162`）。重启前缀后经只读探针 `roprobe.exe` 核对均返回 `errors=0`、`roprobe_exit=0`。
- **服务冷启动与重启**：定位到 Wine 12.0-rc3 中 `ClickToRunSvc` 冷启动报 `0x6d3`/`1747` 是因为 `secur32.dll!load_auth_packages()` 在 `services.exe` 启动锁内无法拉起 `SamSs`。将 `ClickToRunSvc` 设为 `Start=3`、先启动 `SamSs` 至 `RUNNING` 再启动 `ClickToRunSvc` 后，两端服务均可干净启动/停止/重启。见[服务与持久化记录](evidence/phase2/phase1-persistence-and-service.txt)。

### 阶段 2（按出现顺序排查并打通的 7 个阻塞点）
1. **`ClickToRunSvc` 冷启动 `0x6d3`**：按 `SamSs` → `ClickToRunSvc` 顺序启动。
2. **`vcruntime140.dll.__C_specific_handler_noexcept` 无限递归与 `0x207d720e`**：在 `WINEDLLOVERRIDES` 中启用 Office 自带的 `vcruntime140,vcruntime140_1,msvcp140=n,b`，并清理残留 `HKCU\Software\Microsoft\Office\16.0\{Word,Excel,PowerPoint}\Resiliency`。
3. **语言不匹配导致静默退出**：将沙箱环境设为 `LANG=zh_CN.UTF-8 LC_ALL=zh_CN.UTF-8`，并设置 NLS/Office 语言键为 `0804`/`2052`/`zh-CN`（中文安装包仅含 `Office16\2052\` 资源）。
4. **`Mso30win32client.dll` 崩溃标签 `0x02322522`（`CoRegisterActivationFilter` 返回 `E_NOTIMPL`）**：在 `lab/build-wine` 中对 `.local/build/x86_64-windows/combase.dll` 副本做可复现的字节校验与 5 字节补丁，将两处 `E_NOTIMPL` 改为 `S_OK`（不改动 `.local/tools/` 原始二进制）。注意：Wine 12.0-rc3 完整源码包尚未取得，因此该项暂以构建期确定性二进制补丁复现，后续需转为源码补丁。
5. **`sppc.dll` 缺失策略、认证与权利消耗接口 + `riched20`**：在 [patches/wine-sppc.patch](patches/wine-sppc.patch) 中添加诚实 stub（不伪造授权）：`SLLoadApplicationPolicies` → `SL_E_RIGHT_NOT_CONSUMED`、`SLGetApplicationPolicy` → `SL_E_VALUE_NOT_FOUND`、`SLUnloadApplicationPolicies` → `context ? E_INVALIDARG : S_OK`、`SLSetAuthenticationData` / `SLGetAuthenticationResult` → `SL_E_NOT_SUPPORTED`、`SLConsumeRight` → `SL_E_RIGHT_NOT_GRANTED`；同时在 `WINEDLLOVERRIDES` 中启用 Office 自带的 `riched20=n,b`（消除 PowerPoint“内存或系统资源不足”提示）。[Home PowerPoint 启动画面](evidence/phase2/home-POWERPNT-splash.png)。
6. **WinRT `Windows.Security.EnterpriseData.ProtectionPolicyManager` 缺失导致 `0x01483052`**：反汇编 `Mso30win32client.dll` 确认其在 `RoGetActivationFactory` 失败时主动崩溃。新增诚实 WinRT stub [patches/wine-efswrt.patch](patches/wine-efswrt.patch)（实现 `IProtectionPolicyManagerStatics2`，`get_IsProtectionEnabled` 槽位 14 经 `_Static_assert` 校验并返回 `FALSE` / `S_OK`）。
7. **隐私对话框与界面正文空白（`dxgi_resource_GetSharedHandle` stub）**：在 `HKCU\Software\Microsoft\Office\16.0\Common\Graphics` 与 `Policies` 下设置 `DisableHardwareAcceleration=1`、`DisableAnimations=1` 后，`dxgi_resource_GetSharedHandle` 调用从 148 次降为 **0**，中文 UI 文本、图标、链接与按钮全部清晰渲染。[Word 隐私页](evidence/phase2/home-WINWORD-privacy.png)、[Word 开始页](evidence/phase2/home-WINWORD-start.png)。

### 阶段 2 文档打开与 OSPP/WMI 实测
- **六应用打开中文 OOXML 文件无崩溃**：使用自制并通过 XML 校验的 `.local/test-docs/test.{docx,xlsx,pptx}` 走完 3 步隐私向导后，Home 与 LTSC 六个应用均无 WineDbg 崩溃，并干净触发 `SLConsumeRight` stub：
  - Word：[Home](evidence/phase2/home-WINWORD-doc.png) / [LTSC](evidence/phase2/ltsc-WINWORD-doc.png) — 清晰渲染标题、正文与 2×2 表格。
  - PowerPoint：[Home](evidence/phase2/home-POWERPNT-doc.png) / [LTSC](evidence/phase2/ltsc-POWERPNT-doc.png) — 清晰渲染中文标题与副标题幻灯片。
  - Excel：[Home](evidence/phase2/home-EXCEL-doc.png) / [LTSC](evidence/phase2/ltsc-EXCEL-doc.png) — 顶部功能区及“试用期已过……Excel 中的编辑已被禁用”提示（符合未授权状态）正常显示。
- **阶段 2 渲染缺陷**：在 `Xvfb` + `llvmpipe` + `d2d1`（日志含 `d2d_device_context_DrawImage Unhandled image`、`DiscardView1` stub）下，Excel 工作表网格与“选择主题”对话框内部、功能区字体/字号下拉框、PowerPoint 左侧缩略图以及 Word 按 `Escape` 重绘后的页面外围出现黑块。
- **LTSC 离线只读 OSPP / WMI 状态**：`cscript //nologo "C:\Program Files\Microsoft Office\Office16\OSPP.VBS" /dstatus` 可跑完并输出 `<No installed product keys detected>`（[ltsc-ospp-dstatus.txt](evidence/phase2/ltsc-ospp-dstatus.txt)）；`wmic path SoftwareLicensingProduct` 与 `SoftwareLicensingService` 均返回无效查询（`exit=255`，[ltsc-wmi.txt](evidence/phase2/ltsc-wmi.txt)）。这表明 Wine WMI 尚未暴露 `SoftwareLicensingProduct`/`SoftwareLicensingService`，因此现阶段无法通过 `OSPP.VBS` 查询或配置 KMS。

### 阶段 3 渲染与自动化回归

在相同的 Wine 12.0-rc3、Xvfb、llvmpipe 和禁用 Office 硬件加速的配置下，Excel 在默认 OpenGL、关闭 EGL、WineD3D Vulkan 软件渲染、单独设置 `GdiRendering=1` 时都出现网格黑屏。注册表跟踪显示 Office 会查询 `HKCU\Software\Policies\Microsoft\Office\16.0\Common\Graphics` 下的 `RenderTechnology`。在阶段 2 设置上增加这个 DWORD 并赋值 1 后，两版均显示网格。当前证据能验证这个配置的效果，尚未定位 Wine 内部的具体绘制错误。

| 验收项 | Home | LTSC | 核对内容 |
|---|---|---|---|
| Excel | [截图](evidence/phase3/home-EXCEL.png) | [截图](evidence/phase3/ltsc-EXCEL.png) | D2 至 D4 分别显示 37.5、40、77.5。选中 D4 后公式栏显示 `=SUM(D2:D3)` |
| Word | [截图](evidence/phase3/home-WINWORD.png) | [截图](evidence/phase3/ltsc-WINWORD.png) | 标题、中文正文、2×2 表格。按 Escape 等操作触发重绘后页面外围仍可能变黑 |
| PowerPoint | [截图](evidence/phase3/home-POWERPNT.png) | [截图](evidence/phase3/ltsc-POWERPNT.png) | 标题、副标题和左侧缩略图可见，窗口边缘偶有黑条 |

[运行脚本](lab/run-apps) 先在隔离副本的 `system.reg` 中将 ClickToRunSvc 设为手动，再执行 `wineboot`。原先在启动之后才改注册表，服务可能在 SamSs 就绪前抢先启动。现逐个等待 SamSs 和 ClickToRunSvc 进入 RUNNING，超时即失败。

[回归记录](evidence/phase3/results.txt) 覆盖两版的空启动和文档模式。脚本在私有显示器上按窗口标题和尺寸处理向导，使用 Alt+F4 退出并核对退出码。文档模式用经过人工检查的 Home 截图作为两版共同参考，对指定区域进行二值化，差异像素超过参考前景像素数的 6% 即失败。此项只覆盖固定样例、字体和分辨率下的可见内容。更换环境后需重新检查参考区域。

## 3. 可借鉴的项目

以下是各项目公布的结果。本机仅复用了部分配置，未对完整第三方发行版做横评。

| 路线 | 现有证据 | 建议怎么用 |
|---|---|---|
| [Tombert/office365_flake](https://github.com/Tombert/office365_flake) | 使用 GE-Proton 等运行环境，作者报告已验证 Home2024Retail 的账号激活，明确列出 LTSC 限制 | 与本项目 Home SKU 最接近。先核对产品、版本、运行库、许可存储和登录窗口依赖，单独验证账号登录 |
| [Bottles 的 Microsoft 365 Business 配方](https://github.com/bottlesdevs/programs/blob/main/Software/microsoft365business.yml) | Soda 11 实验版，列出 msxml6、gdiplus、riched20、字体和 Office runtime，配置服务及应用目录 DLL | 本机已验证 msxml6、riched20、vcruntime140 与服务顺序。它的目标 SKU 是 O365BusinessRetail |
| [Wine4Office](https://github.com/ttv20/wine4office) | 项目以 Microsoft 365 ProPlus 订阅测试，报告 Word、Excel 进度较好，PowerPoint 只确认打开，Outlook 未通过 | 重点审阅 DirectComposition、图形呈现和输入处理。将 VBA、放映、Outlook 单列验收 |
| [CrossOver 的 Office 2024 数据库](https://www.codeweavers.com/compatibility/crossover/microsoft-office-2024) | Linux 条目标注无法安装，页面所列测试为 26.0.0，只有一条 | 作为产品级风险信号，不能外推到全部版本或两个具体 SKU |
| [WinApps](https://github.com/winapps-org/winapps/blob/main/docs/libvirt.md)、[WinBoat](https://github.com/TibixDev/winboat)、[LinOffice](https://github.com/eylenburg/linoffice) | 都依赖 Windows 虚拟机，通过远程应用或桌面集成提供 Linux 窗口 | 适合近期交付和功能比对。可借鉴文件路径映射、桌面菜单、剪贴板和窗口恢复。现有 QEMU 测试机尚未接入 RDP |

## 4. 测试边界与后续路线

- 两台 Windows 10 对照虚拟机（index 3，19045.2728）与 ODT 16.0.17830.20162 均保持离线纯净快照。配置见 [LTSC](lab/odt/ltsc.xml) 与 [Home](lab/odt/home.xml)。
- 介质和依赖校验值分别见 [media.sha256](lab/media.sha256) 与 [dependencies.sha256](lab/dependencies.sha256)。
- 当前测试全部在 `bwrap` 隔离网络、`Xvfb` 与 `llvmpipe` 软件渲染下完成，未测试联网激活、真实 GPU、Wayland、中文输入法或剪贴板。

下一阶段优先级：
1. **重绘缺陷定位**：对比真实 GPU 下的窗口重绘，优先复现 Word 按 Escape 后页面外围变黑和 PowerPoint 窗口边缘黑条。
2. **源码化补丁**：获取完整 Wine 12.0-rc3 源码后，将 `combase.dll` 的 `CoRegisterActivationFilter` 与 `services.exe`/`secur32` 启动时序整理为正式源码补丁。
3. **激活与许可路径**：独立验证 Home 账号登录窗口依赖（WebView/mshtml/mscoree）与 LTSC 的 WMI `SoftwareLicensingProduct` / `SoftwareLicensingService` 缺口。
4. **文档保真度**：在可用编辑态下对比 Windows 与 Wine 的打开、修改、另存、重新打开、导出 PDF（重点核对分页、字体、Excel 公式 `=B2*C2` / `=SUM(D2:D3)` 与 PPT 布局）。
