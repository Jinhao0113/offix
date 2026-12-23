# 在 Linux 上运行 Office 2024 的可行性与实测

2026-12-23 · Ubuntu 26.04.1 x86-64 · 本机实验（阶段 1–3 离线，阶段 4 含授权校园网 KMS 实测）

**阶段 4 已在 Wine 下打通 LTSC WMI 与真实 KMS v6 激活，并定位了编辑态的加密认证边界。** 在阶段 3 恢复 Excel 网格、公式结果及 PowerPoint 缩略图的基础上，阶段 4 补齐了 `wbemprox` `SoftwareLicensing*`、`wbemdisp` `DISPATCH_METHOD`、`cscript` `IServiceProvider` 以及 `sppc.dll` 的真实 `pkeyconfig-office.xrm-ms` 密钥校验与 KMS v6 握手，使 `OSPP.VBS /dstatus` 对中科大 Office KMS（`222.195.70.164:1688`）返回 `---LICENSED---`（180 天，`count=10`）。但 Office 2024 LTSC 本体（`WINWORD`、`EXCEL`、`POWERPNT`）仍处于只读状态：反汇编证实 `Mso30win32client.dll!SppBridge::EnsureOpenStore` 无条件调用 `AuthenticateStorage`，向 `SLSetAuthenticationData` 发送使用微软硬编码 RSA-2048 公钥加密的 288 字节质询。诚实的 Wine `sppc.dll` 不持有微软 `sppsvc.exe` 私钥，必须返回 `SL_E_NOT_SUPPORTED`（`0xC004F016`），因此在不篡改 Office 二进制的前提下无法在 Wine 下解锁 LTSC 编辑态。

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
| **阶段 4：KMS v6 激活对照** | 未测 | **Win10 与 Wine `OSPP.VBS` 均 `---LICENSED---`；Wine 应用本体仍只读** | `222.195.70.164:1688` 返回 `count=10`（180 天）；Wine `Mso30win32client.dll` 卡在 `SLSetAuthenticationData` RSA-2048 认证（`0xC004F016`） |
| **阶段 5：Home 2024 Current 在线登录** | **`16.0.20625.20262` 安装成功；WebView2 159 OneAuth 直达个人帐户验证页** | — | 旧版 `16.0.17928.20148` 缺 OneAuth 开关报 `7q6ca`/`0x80040154`；Current 通道补齐 `kernelbase` `VS_VERSION_INFO` 与 `ILanguageStatics` 后 0 崩溃转储直达验证页 |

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

### 阶段 4：LTSC WMI 兼容、KMS v6 激活与编辑态加密边界

#### Windows 10 对照机 KMS 验证
在基于 `vm/ltsc.qcow2` 的隔离覆写盘上启用网络并运行 `OSPP.VBS`（原始记录见 [windows-ltsc-kms.txt](evidence/phase4/windows-ltsc-kms.txt)）：
- **`kms.ustc.edu.cn`（`222.195.70.156:1688`）**：TCP 可达，但返回 `0xC004F074`，事件日志 12288 错误为 `0xC004F042`（`SL_E_VL_KEY_MANAGEMENT_SERVICE_ID_MISMATCH`）。该地址仅托管 Windows KMS，无 Office 2024 CSVLK。
- **`222.195.70.164:1688`**（仓库 `UstcKms.bat` 中配置的中科大 Office KMS）：成功激活 SKU `8d368fc1-9470-4be2-8d66-90e836cbb051`（GVLK `XJ2XN-FW8RK-P4HMP-DKDBV-GCVGB`）。事件日志 12289 记录 `0x00000000, 0x00000000, 1, 0, 10, 120, 10080`（`count=10 >= 5`），`/dstatus` 输出 `LICENSE STATUS: ---LICENSED---`、`REMAINING GRACE: 180 days (259200 minute(s) before expiring)`。

#### Wine 补齐 WMI、脚本宿主与真实 KMS v6 客户端
- **`wbemprox.dll`**（[patches/wine-wmi.patch](patches/wine-wmi.patch)）：在 `builtin.c` 中修复 `SoftwareLicensingProduct` 去重（优先保留含 `"channel"` 的描述），补齐 `ClientMachineID` 与 `KeyManagementServiceHostCaching`（`-1` 即 `VARIANT_TRUE`）；在 `sl.c` 实现 `SoftwareLicensingService`（`InstallProductKey`、`RefreshLicenseStatus`、`DisableKeyManagementServiceHostCaching`、`Set/ClearKeyManagementServiceMachine/Port`）与 `SoftwareLicensingProduct`（`Set/ClearKeyManagementServiceMachine/Port`、`Activate`、`UninstallProductKey`）方法，链接 `sppc`。
- **`wbemdisp.dll`**（[patches/wine-wbemdisp.patch](patches/wine-wbemdisp.patch)）：在 `locator.c` 的 `object_Invoke` 中补齐 `DISPATCH_METHOD` 分发（逆序 `DISPPARAMS` 映射至 `PARAM_IN`），在投影查询 `__PATH` 为 `VT_NULL` 时回退到 `__CLASS.ID='...'`，并将失败 `HRESULT` 直接透传至 VBScript `Err.Number`。
- **`cscript.exe` / `wscript.exe`**（[patches/wine-wscript.patch](patches/wine-wscript.patch)）：保留 `IServiceProvider` 修复以兼容 MSXML / `slerror.xml`。
- **`sppc.dll` / `slc.dll`**（[patches/wine-sppc.patch](patches/wine-sppc.patch)，主要在 `kms.c`）：
  - **密钥校验**：实现 Base-24 PID4/Win8+ `'N'` 密钥解码，对照已安装 `pkeyconfig-office.xrm-ms`（`RefGroupId` + `KeyRange` `Start..End` + `IsValid`）校验并持久化至 `HKLM\Software\Wine\Sppc\Keys\{SkuId}`，未完成 KMS 握手前保持未授权。
  - **DCE-RPC 5.0 + KMS v6**：从 `-ul.xrm-ms` 的 `vl:policy` 读取 `applicationId`、最小计数（5）、有效期（259200 分钟）与 `kms_id`；实现带 3 字节轮密钥异或（`rk[4*16]^=0x73`、`rk[6*16]^=0x09`、`rk[8*16]^=0xE4`）的 AES-128-CBC 加解密与 `BCrypt` SHA-256 / HMAC-SHA256 校验（版本、CMID、时间戳、`count>=5`、`XoredIVs`、`timeSlot` 容差 `{-1,0,+1}`），校验通过后才写入 `HKLM\Software\Wine\Sppc\Activation\{SkuId}`。
  - **策略与状态查询**：按 `<title>` 匹配已激活 SKU 从 `-ppd.xrm-ms` 加载全部 81 条策略，实现 `SLLoadApplicationPolicies`、`SLGetApplicationPolicy`（含 `L"*"` `SL_DATA_MULTI_SZ`）、`SLConsumeRight`、`SLGetPolicyInformation`（含 `L"*"`）、`SLGetPolicyInformationDWORD`、`SLGetLicensingStatusInformation`、`SLGetProductSkuInformation`、`SLGetServiceInformation`。

#### Wine `OSPP.VBS` 端到端实测
在隔离前缀上完成离线负面测试与在线激活（原始记录见 [wine-ltsc-ospp.txt](evidence/phase4/wine-ltsc-ospp.txt)）：
- 离线负例：安装前 `/dstatus` 输出 `<No installed product keys detected>`；无效密钥返回 `0xC004F050`；有效 GVLK 安装成功；离线 `/act` 返回 `0xC004F074` 并保持 `---UNLICENSED---`。
- 在线 KMS v6（`222.195.70.164:1688`）：输出 `<Product activation successful>`（`count=10`），`/dstatus` 显示 `LICENSE STATUS: ---LICENSED---`、`REMAINING GRACE: 179 days (259199 minute(s) before expiring)`、`KMS host caching: Enabled`。
- 网络备注：`bwrap` 沙箱内 `GetAddrInfoW("kms.ustc.edu.cn")` 返回 `11002`（`WSATRY_AGAIN`），直接使用 IP 字面量 `222.195.70.164` 即可正常完成 KMS v6 通信。

#### 编辑态实测与加密边界（`SLSetAuthenticationData`）
在已完成真实 KMS v6 激活的隔离前缀上运行 `./lab/test-ltsc-edit`，结果见 [wine-ltsc-edit-save.txt](evidence/phase4/wine-ltsc-edit-save.txt) 及截图 [Word](evidence/phase4/wine-ltsc-kms-WINWORD.png) / [Excel](evidence/phase4/wine-ltsc-kms-EXCEL.png) / [PowerPoint](evidence/phase4/wine-ltsc-kms-POWERPNT.png)：三个应用均因“未经授权产品 / 编辑已被禁用”导致 `PASS=False`。

跟踪与反汇编（完整摘录见 [wine-ltsc-auth-gate.txt](evidence/phase4/wine-ltsc-auth-gate.txt)）证实了唯一且不可诚实绕过的根因：
1. 尽管 `WINWORD` / `EXCEL` / `POWERPNT` 日志显示 `SLLoadApplicationPolicies`（81 条策略）、约 48 次 `SLGetApplicationPolicy("office-*")`、`SLConsumeRight`（`S_OK`）、`SLGetPolicyInformation(L"*")`（6240 字节）和 `SLGetLicensingStatusInformation` 全部成功，后台线程仍调用了 `SLSetAuthenticationData(0x1, 288, ...)` 并收到 `SL_E_NOT_SUPPORTED`（`0xC004F016`）。
2. Office 2024 LTSC 安装目录中不存在旧版 `osppc.dll` / `osppsvc.exe`，完全依赖 Windows `sppc.dll` / `sppsvc.exe`。
3. `Mso30win32client.dll!SppBridge::EnsureOpenStore`（`0x1800d8e15..0x1800d8e92`）无条件调用 `vtable[0x130]`（`0x18010c3e0` = `AuthenticateStorage`），记录 `"SppBridge::EnsureOpenStore - AuthenticateStorage returned"` 后直接返回该 `HRESULT`（`0x1800d8ce2`）。
4. `AuthenticateStorage`（`0x18010c410..0x18010c580`）使用 `PROV_RSA_AES` 生成随机会话密钥（`CALG_AES_256`），导入硬编码于 `0x180d8f3a0` 的 276 字节微软 RSA-2048 `PUBLICKEYBLOB`（`magic=RSA1`, `bitlen=2048`, `pubexp=65537`），导出 288 字节 `SIMPLEBLOB` 并交给 `SLSetAuthenticationData` 进行双向认证。诚实的 Wine 实现不持有微软 `sppsvc.exe` 私钥，亦不应通过补丁或 hook Office 二进制（如 Ohook 类方式）绕过防篡改检查。

#### 阶段 4 回归验证
- `./lab/build-wine && ./lab/make-patch`：零警告构建，全部 5 个补丁通过 `patch -p1 --dry-run`。
- `./lab/check-sppc`：`probe matches Windows` 与 `probe32 matches Windows`。
- `./lab/run-apps {home,ltsc} {apps,docs}`：全部通过（注：`home apps` 首次运行在 `WINWORD` 启动期间遇到一次瞬时 `xwininfo` `BadWindow` 竞态，单独重跑通过）。

### 阶段 5：Home 2024 Current（`16.0.20625.20262`）OneAuth + WebView2 登录链路

#### 为什么放弃旧版镜像 `16.0.17928.20148`
旧版离线镜像（`.local/home-devel-patched.ECjfg1`）的 `Mso30win32client.dll` 不含 `TestGate.DisableBrokerForOneAuth` 与 `FG.IsWebView2ForOneAuthEnabled` 实验门控：
- 保留 OneAuth 时，选择“个人帐户”后必然落入 Wine 缺失的 WAM（`WebAuthenticationCoreManager`），报错 `7q6ca / 0x80040154`。
- 设置 `DisableOneAuth=1` 回退至 Wine Gecko/jscript 时，登录页面空白。

#### Current 通道安装与 Wine 12.0-rc3 兼容 DLL（`./lab/build-home-compat`）
切换到含上述 OneAuth 门控的零售 Current 通道 `16.0.20625.20262`（[lab/odt/home-current.xml](lab/odt/home-current.xml)、[lab/home-current.sha256](lab/home-current.sha256)，黄金前缀 `.local/home-devel-patched.Rpl0ac`）后，按顺序解决安装与 WebView2 登录阻塞：
1. **`wintrust.dll`**（[patches/wine-home-wintrust.patch](patches/wine-home-wintrust.patch)）：修复 `SoftpubCleanup` 在 `WTD_STATEACTION_CLOSE` 时对已释放 `WINTRUST_FILE_INFO` 的访问故障；配合 [lab/wine-test](lab/wine-test) 中仅针对 `OfficeClickToRun.exe` 的 `appxdeploymentclient=""` 覆盖（保留 `setup.exe` 的 builtin `appxdeploymentclient`），ODT 与 Click-to-Run 均返回 `0`（[current-install.txt](evidence/phase5/current-install.txt)）。
2. **`kernel32.dll` + `officecompat.dll`**（[patches/wine-home-kernel32.patch](patches/wine-home-kernel32.patch)、[lab/officecompat.c](lab/officecompat.c)）：补齐 `SetFileShortNameW/A`、`FindPackagesByPackageFamily` 以及 `user32.dll` `CalculatePopupWindowPosition` / `InheritWindowMonitor` 的 `GetProcAddress` 回退查找（避免用 `lief` 改写 `user32.dll` 导出表破坏序号），并编译链接 `version.rc`（`10.0.19045.5796` `VS_VERSION_INFO`）。
3. **`kernelbase.dll`**（[patches/wine-home-kernelbase.patch](patches/wine-home-kernelbase.patch)）：实测发现 Edge WebView2 `159.0.4402.78` 启动后 4 个进程均在 `msedge_elf.dll+0x1ae7a8` 触发 `0x80000003`（`int3`），反汇编确认其调用 `CreateFileVersionInfoWin(L"kernelbase.dll")` 且 Wine 12.0-rc3 原版 `kernelbase.dll` 缺少 `VS_VERSION_INFO` 资源。构建脚本无损提取原版 377,062 字节 `WINE_REGISTRY` 资源并加入 `VS_VERSION_INFO 10.0.19045.5796`（使用 `-Dsnprintf=_snprintf -Dswprintf=_snwprintf -Dvswprintf=_vsnwprintf` 匹配 C99 三参数签名）。补齐后 **全部 7 个 `msedgewebview2.exe` 进程无需 `--no-sandbox` 或 `--disable-gpu` 即可稳定运行且 0 崩溃转储**。
4. **`windows.globalization.dll`**（[patches/wine-home-globalization.patch](patches/wine-home-globalization.patch)）：实现 `ILanguageStatics`（`{b23cd557-0865-46d4-89b8-d59be8990f0d}` 的 `IsWellFormed` 与 `get_CurrentInputMethodLanguageTag`），消除日志中 9 次 `E_NOINTERFACE`。
5. **`windows.web.dll`**（[patches/wine-home-web.patch](patches/wine-home-web.patch)）：实现 `IJsonObjectStatics`（`{2289f159-54de-45d8-abcc-22603fa066a0}` 的 `Parse` 与 `TryParse`，委托 `json_value_factory`），并补齐 `JsonArray`（`IVector`/`IVectorView`/`IIterable`/`IIterator`/`IJsonValue`/`IStringable`）、`JsonObject`（`IMap`/`IJsonValue`/`IStringable`）与 `JsonValue` 的序列化（`Stringify`）。
6. **`wininet.dll` / `winhttp.dll`（修复实名登录确认后的 `53u4r / 12009`）与 `/dev/shm`**：实测用户完成手机批准登录后，OneAuth 换票阶段返回 `Tag: 53u4r / Code: 12009`（`ERROR_INTERNET_INVALID_OPTION` / `ERROR_WINHTTP_INVALID_OPTION`）。使用仓库内置 `source/wine/libs/zlib/` 编译静态 PE `libz.a`（`-DZ_SOLO`），并基于 pinned `wine-12.0-rc3` 源码构建补丁版：
   - [patches/wine-home-wininet.patch](patches/wine-home-wininet.patch)：`InternetSetOptionW` 对 `Option 11`（`INTERNET_OPTION_LISTEN_TIMEOUT`）及其他未实现 stub 选项返回 `TRUE` 而非 `12009`。
   - [patches/wine-home-winhttp.patch](patches/wine-home-winhttp.patch)：`session_set_option` / `request_set_option` / `set_option` 对 `option >= 128` 调优选项及 `WINHTTP_OPTION_AUTOLOGON_POLICY`（77）返回 `TRUE` 而非 `12009`/`12018`。
   - 在 [lab/office-runtime](lab/office-runtime) 中补充 `--tmpfs /dev/shm` 以支持 Chromium 共享内存；[lab/home2024](lab/home2024) 在启动前自动同步全部 11 个 DLL 到前缀 `system32/`，无需清空用户登录目录 `.local/home2024`。
7. **`d2d1.dll`（HiDPI 与 SVG 根元素）、`dxgi.dll`（单后缓冲 `COPY`）、顶栏定位与编辑黑块闪烁修复**：
   - [patches/wine-home-d2d1.patch](patches/wine-home-d2d1.patch)：修正 `device.c` 中 `PushAxisAlignedClip` 的变换顺序（先应用 `drawing_state.transform` 再乘 DPI 缩放）与 `D2D1_UNIT_MODE_PIXELS` 下的 10 处渲染缩放计算（保留 `GetDpi`/`SetDpi`/`GetSize` 报告原始 DPI）；在 `svg.c` 中补充最小 `ID2D1SvgElement` 根元素实现，修复 `d2d_svg_doc_GetRoot` 留空导致 Excel 180 DPI 触发 `0x1e3c3840` 崩溃。
   - [patches/wine-home-dxgi.patch](patches/wine-home-dxgi.patch)：Wine 12.0-rc3 的 `dxgi!d3d11_swapchain_Present1` 忽略 `pDirtyRects` 并在 `wined3d_swapchain_gl_present` 中对双缓冲 `FLIP_SEQUENTIAL`（`0x3`）交换链轮转 `back_buffers[0] <-> back_buffers[1]`，导致光标每次闪烁或鼠标悬停时只重绘脏矩形到旧帧缓冲，引发文字随光标闪现/消失、编辑区晃动、顶栏按钮错乱以及“文件”页闪回旧页面。补丁升级为保留 2 个真实后缓冲（`b0 != b1`，`BufferCount=2`）并在 `d3d11_swapchain_present` 成功后通过 `wined3d_device_context_copy_resource` 将 `back_buffers[count-1]` 同步回 `back_buffers[0]`。独立 C 测试通过三帧脏矩形保留与 `ResizeBuffers(2, ...)` 验证，180 DPI 画布黑色像素占比 `0.09%`。
   - **DPI 生效时机**：[lab/office-start](lab/office-start) 将 `OFFICE_DPI`（自动读取宿主 `Xft.dpi`/GNOME 缩放并钳制在 `[96, 180]`，避免 Word 在 `192 DPI` 栈溢出）、ClearType 与 `Decorated=N` 移至 `wineserver -p && wineboot -u` 之前写入并重启 `wineserver`，确保 `explorer.exe` 不再缓存 `96 DPI`（实测 2880×1800 下功能区高度从 `158px` 正确缩放至 `300px`）。
   - **GPU 自动选择与直通**：[lab/home2024](lab/home2024) 默认按 `/sys/class/drm/card*/status` 选择当前已连接的显示器 GPU（本机主板输出为 AMD 核显 `card2`/`renderD129`），仅绑定对应渲染节点与 Mesa/RADV，彻底消除未连接 NVIDIA `card1` 引起的 `10de:2c05` 与 `card1: Permission denied` 警告（`HOME2024_GPU=amd|nvidia|all` 可覆盖；实测沙盒内 EGL 1.5 与 Vulkan 均直接识别 AMD Radeon）。
   - **Word 黑色画布根因**：2880×1800 A/B 对比确认 `DisableHardwareAcceleration=1` + `RenderTechnology=1` 下 Word 画布仍为 `88.5%` 纯黑（`swapchain_blit_gdi Failed to blit`），而 `DisableHardwareAcceleration=0` 虽使画布恢复浅灰（`1.2%`）却因 `dxgi_resource_GetSharedHandle` stub（约 6.5 万次）导致功能区空白。在 `Graphics` 与 `Policies\Graphics` 下增设 **`FakeTerminalServer=1`** 后，Word/Excel/PowerPoint 在 2880×1800 / 180 DPI 下全部实现 `black<=1.2%`、`blit_fail=0`、`shared_handle=0`、`svg_crash=False` 且 `winedbg=False`（功能区、公式栏、缩略图与弹窗均清晰完整）。
   - **保存实测与关闭超时**：用户实测已确认可保存文件（`.local/home2024/test.docx` 已写入 `WineOffice2024WordEdit`）；[lab/check-edit-save.py](lab/check-edit-save.py) 在主文档窗口已关闭、仅后台线程滞留时自动结束残留进程。

#### 阶段 5 后续：交互式 Word 崩溃、卡死、帮助与欢迎页修复
在真实桌面交互测试基础上，进一步定位并修复以下问题（均保持 `.local/home2024` 完好，不绕过 AppArmor / 不使用 `--no-sandbox`）：
1. **点击或滚动字体下拉框卡死并触发强杀（`426 已杀死`）**：
   - **打开卡死**：云端字体预览缓存 `FontCache\4\PreviewFont\flat_officeFontsPreview_4_43.ttf`（`msofp_4_43`）会在第 5 次 `font_SelectFont` 时触发 Wine `win32u/font.c` 的 `font_lock` 死锁。[lab/office-start](lab/office-start) 在交互模式下启动前清理该目录，Office 自动回退至随包 `Office16\flat_officeFontsPreview.ttf`。
   - **滚动无响应**：在 180 DPI 下滚动字体下拉列表触发 `win32u.so!get_subpixel_glyph_bitmap`（`win32u.so+0xeec03`）空缓冲 `SIGSEGV`；Wine 的 `handle_syscall_fault` 捕获异常并返回 `0xc0000005`，但未释放 `font_lock`，导致主线程自死锁。追踪确认 `WINE_GGO_HRGB_BITMAP` 来自三条独立路径：桌面注册表（`sysparams.c` 默认 `FontSmoothingOrientation=1`）、fontconfig（系统 `10-sub-pixel-rgb.conf` 返回 `FC_RGBA_RGB`）以及 `winex11.drv/xrender.c`（宿主 `Xft.rgba: rgb`）。通过 [lab/fontconfig-grayscale.conf](lab/fontconfig-grayscale.conf)、[lab/xresources-grayscale](lab/xresources-grayscale) 以及 [lab/office-start](lab/office-start) 中 `FontSmoothingType=1` + `FontSmoothingOrientation=2` 全面强制灰度抗锯齿（`GGO_GRAY4_BITMAP`）。在模拟宿主 `Xft.rgba: rgb` 的 `180 DPI / 2880×1800` 测试中，向下滚动 20 步 + 向上 10 步流畅渲染不同字体，`Escape` 在 `0.28s` 内关闭，且 `handle_syscall_fault` / `SIGSEGV` 为 **0**。
2. **下载模板崩溃（`Unhandled page fault on read access to FFFFFFFFFFFFFFFF`）**：新增第 11 个兼容 DLL `virtdisk.dll`（[patches/wine-home-virtdisk.patch](patches/wine-home-virtdisk.patch)、[lab/virtdisk.sha256](lab/virtdisk.sha256)），使 `GetStorageDependencyInformation` 返回 `ERROR_VIRTDISK_NOT_VIRTUAL_DISK`（`0xC03A0015`）而非 `ERROR_SUCCESS`（`NumberEntries=0`）。实测点击 `Welcome to Word` → `创建` 后 Word 保持存活且无页故障崩溃（注：沙箱测试中线上模板下载本身仍提示“下载您的模板时出错。Welcome to Word”）。
3. **点击“帮助”崩溃（`0xe0000002`）、侧边栏报错（`0x80004001`）与 Linux Chrome 核心转储**：
   - 在 [patches/wine-home-kernel32.patch](patches/wine-home-kernel32.patch) 与 [patches/wine-home-kernelbase.patch](patches/wine-home-kernelbase.patch) 的 `get_proc_address` 中隐藏 `QueueUserAPC2`（返回 `NULL` + `ERROR_PROC_NOT_FOUND`），避免触发 Wine `call_user_apc_dispatcher` 异常；同时将 [lab/sandbox-xdg-open](lab/sandbox-xdg-open) 覆盖绑定至 `/usr/bin/xdg-open`，防止沙箱内拉起 Linux Chrome 触发 AppArmor `zygote_host_impl_linux.cc:145` 核心转储（外部 URL 仅记录至 stderr，不绕过沙箱）。
   - 在 [patches/wine-home-web.patch](patches/wine-home-web.patch) 中补齐 `JsonArray`、`JsonObject` 与 `JsonValue` 的 WinRT 集合与 `Stringify` 接口，消除点击“帮助”按钮时 `mso20win32client.dll` 触发的 `0xe0000002` 崩溃。
   - 崩溃消除后侧边栏仍提示“无法启动此功能”（`+eventlog` 解码为 `0x80004001`）：跟踪确认 `OSF.DLL` 设置了 `COREWEBVIEW2_FORCED_HOSTING_MODE=COREWEBVIEW2_HOSTING_MODE_WINDOW_TO_VISUAL`，导致 `EmbeddedBrowserWebView.dll` 调用 Wine 未实现的 `dcomp!DCompositionCreateDevice2` stub 后中止。在 [patches/wine-home-kernelbase.patch](patches/wine-home-kernelbase.patch) 的 `SetEnvironmentVariableW` 中忽略该强制变量后，WebView2 自动回退至标准 `HWND` 窗口宿主。`180 DPI / 2880×1800` 实测：6 个 `msedgewebview2.exe` 进程稳定运行，0 崩溃、0 `DCompositionCreateDevice2` fixme、0 `0x80004001` 警报，15s 时右侧“帮助”面板完整清晰渲染中文帮助界面（“搜索帮助”、“入门”、“推荐主题”及配图）。
4. **数学公式（`Alt+=`）输入非字母数字出现空白弹窗（`7r404`）**：`+eventlog` 解码确认该提示（事件 `201120`）为缺少 `VBAFiles` 宏/公式组件支持。新增幂等脚本 [lab/register-vba-msi](lab/register-vba-msi)，解析 `C2RManifest.shared.Office.x-none.msi.16.x-none.xml` 与 `C2RManifest.officemui.msi.16.zh-cn.xml` 注册 `VBAFiles` / `VBAFilesIntl_2052` / `VBAHelpFilesIntl_2052` 的 11 个组件与 10 个发布项，并补齐 `HKLM\Software\Microsoft\Office\FeatureListForC2RGimme`（解决连续操作如打开字体下拉后 `Mso98win32client.dll!FGimmeFeatureCore` 传入空 `szProduct` 导致 `MsiQueryFeatureStateW` 仍弹 `7r404` 的边界问题）；同时在 [lab/office-runtime](lab/office-runtime) 增加 `post_options` 以便在 `--bind "$run" /work` 之后只读挂载 `$HOME/.local/share/fonts`（`Cambria Math`）。实测在既有测试副本与全新克隆副本上连续执行 `FONT96 -> Escape -> MATH96 (a + b(x) = c)` 均加载 `VBE7.DLL`/`VBEUI.DLL`/`VBE7INTL.DLL`、无弹窗且公式渲染清晰。
5. **统一三个应用的启动欢迎页**：[lab/home2024](lab/home2024) 中将 `word`、`excel`、`powerpoint` 全部设为 `args=()`，不再为 Word 单独传 `/q /w`，三个命令均直接打开各自的开始/欢迎页。
6. **PowerPoint 主幻灯片编辑区内容缺失（仅缩略图正常）**：`+d2d` 跟踪证实 PowerPoint 将主编辑区中的图片/形状/分组图层录制到 `ID2D1CommandList` 后再通过 `DrawImage` 绘制，而 Wine 12.0-rc3 的 `d2d_device_context_EndDraw()` 对 `ID2D1CommandList` 目标直接返回 `E_NOTIMPL`，`DrawImage()` 也未处理 `ID2D1CommandList` 和 `ID2D1Effect`（如 `CLSID_D2D1Shadow` → `CLSID_D2D12DAffineTransform`），导致整个命令列表被丢弃。在 [patches/wine-home-d2d1.patch](patches/wine-home-d2d1.patch) 中补齐 `command_list.c` 的 `Close`/`begin_draw` 状态兼容、`device.c` 的 `EndDraw` 命令列表目标返回以及基于 `ID2D1CommandSink` 的 `DrawImage` 回放（支持嵌套 `ID2D1CommandList` 与 `2DAffineTransform`、`Scale`、`Crop`、`Composite`/`Blend`/`ArithmeticComposite`、色彩透传效果并干净跳过 `Shadow`）。在 `180 DPI / 2880×1800` + AMD 核显直通下实测 `rich2.pptx` 与 4 页 `pacific_test.pptx`（第 1 页、切换至第 4 页、点击文本框选中）：边框、分组文字、圆角裁剪图片与选框均完整清晰渲染，`command list / image / effect` fixme 为 **0**。
7. **字体渲染毛边（ClearType 混叠、无 MSAA 轮廓、内嵌点阵与非整数 DPI）**：
   - **DirectWrite / Direct2D 文本掩码与大标题**（[patches/wine-home-d2d1.patch](patches/wine-home-d2d1.patch)）：`d2d_device_context_get_text_rendering_mode()` 对 `DEFAULT`/`CLEARTYPE` 统一改用 `DWRITE_TEXT_ANTIALIAS_MODE_GRAYSCALE`（1× 256 级平滑灰度），同时在 `d2d_device_context_draw_glyph_run_bitmap()` 中为任何 `DWRITE_TEXTURE_CLEARTYPE_3x1` 返回增加 3→1 盒式降采样兜底（移除原本失真的 `dpiX *= 3.0f` 双线性硬缩放）；对 `eff_ppem <= 320` 的大号标题改用 `DWRITE_RENDERING_MODE_NATURAL_SYMMETRIC` FreeType 位图光栅化替代无 MSAA 的矢量 `OUTLINE` 填充。
   - **Fontconfig 策略**（[lab/fontconfig-grayscale.conf](lab/fontconfig-grayscale.conf)）：在保留 `rgba=none`（规避 `win32u.so` `font_lock` 死锁）基础上强制 `antialias=true`、`hinting=true`、`hintstyle=hintslight`、`embeddedbitmap=false`，防止宋体等字体退回 1-bit 内嵌点阵。
   - **恢复原生 `192 DPI` 整数倍缩放**（[lab/home2024](lab/home2024)）：实测三款应用（含欢迎页、`test.docx`、`/q /w`、`test.xlsx`、`test.pptx`）在原生 `192 DPI` 下均无栈溢出崩溃，已将上限由 `180` 放宽至 `192`（消除 `1.875×` 非整数缩放模糊/锯齿）。
   - `192 DPI / 2880×1800` + AMD 核显 + 模拟 `Xft.rgba: rgb` 实测：三款应用 0 崩溃/0 故障，2× 放大检查 Word 样式栏、正文与 PowerPoint 44pt 标题边缘均平滑锐利。
8. **Wine 内无法使用中文输入法（`bwrap --clearenv` 屏蔽 `XMODIFIERS` 与 `ibus-x11` `InputStyle` 冲突）**：
   - **根因 1**：[lab/office-runtime](lab/office-runtime) 使用 `bwrap --clearenv`，而 [lab/home2024](lab/home2024) 未透传宿主 `XMODIFIERS`（以及 `GTK_IM_MODULE` / `QT_IM_MODULE` / `QT_IM_MODULES`）。缺失 `XMODIFIERS=@im=ibus` 时，Wine `winex11.drv` 调用 `XSetLocaleModifiers("")` 返回空串，`XOpenIM` 仅回退至 Xlib 内置死键 Compose（支持样式 `0x810, 0x408`），无法连接宿主 `ibus-x11`（`XIM_SERVERS=@server=ibus`，支持样式 `0x404, 0x402, 0x408, 0x204, 0x202, 0x208`）。
   - **根因 2**：Wine 默认 `InputStyle` 为 `onthespot`（`XIMPreeditCallbacks | XIMStatusCallbacks`, `0x202`）。反汇编 `/usr/libexec/ibus-x11`（`0x607b`）确认其在 `XIMPreeditCallbacks`（`0x2`）下设置 `IBUS_CAP_PREEDIT_TEXT` 并抑制 IBus 自绘预编辑串，而 Wine `X11DRV_SetIMECompositionRect`（`winex11.drv/xim.c:538`）仅在 `XIMPreeditPosition`（`0x4`）下更新光标位置。改为 `overthespot`（`0x404`）后，IBus 负责预编辑与候选窗绘制、Wine 持续同步 `XNSpotLocation`，提交文本经 `XmbLookupString`（`XLookupChars`）→ `WM_IME_COMPOSITION(GCS_RESULTSTR)` 进入应用。
   - **修复**：在 [lab/home2024](lab/home2024) 交互模式透传 `XMODIFIERS`（空值时自动通过 `xprop -root XIM_SERVERS` 回退合成）、`GTK_IM_MODULE` / `QT_IM_MODULE` / `QT_IM_MODULES` 及 `OFFICE_INPUT_STYLE`（默认 `overthespot`，可由 `HOME2024_INPUT_STYLE` 覆盖）；在 [lab/office-start](lab/office-start) 中写入 `HKCU\Software\Wine\X11 Driver` 的 `UseXIM=Y` 与 `InputStyle`。
   - **验证**：`bash -n` 与 `XMODIFIERS` 探测（`preset=''` → `@im=ibus`）通过；沙箱内对宿主 `:0` 的非可视化（未映射窗口）`bwrap` 探测确认 `XSetLocaleModifiers("") == b'@im=ibus'`、`XOpenIM` 及 `XCreateIC(0x404)` 均成功；在临时副本上通过 Wine `+xim,+imm` 无窗口 `ime_probe.exe` 直连宿主 `:0` `ibus-x11` 确认 `XLocaleOfIM "zh_CN.UTF-8"`、`input styles count 6`、`selected style 0x404 preedit position, status nothing`、`ImmLoadIME hkl 08040804`、`ImmSetOpenStatus(TRUE)` 与 `ImmSetCompositionWindow` 均返回 `1`（因未映射窗口未获焦点，`X11DRV_NotifyIMEStatus` 收到 `hwnd (nil)` 而未触发惰性 `xic_create`）；`./lab/home2024 probe` 通过（`Home2024Retail PASS`，0 崩溃转储、0 `7q6ca`/`53u4r`）。
   - **候选窗固定在左下角根因与 `msctf.dll` 修复**：
     - 反汇编 `/usr/libexec/ibus-x11`（`0x5288..0x537e`）确认 `XNSpotLocation` 为 `(0, 0)` 时回退至 `XTranslateCoordinates(..., 0, win_attrs.height)`（窗口左下角）；非零坐标经 `ibus_input_context_set_cursor_location` 交由 GNOME Shell `ibusCandidatePopup.js`（`focusWindow.protocol_to_stage_rect`）缩放定位。
     - 实测 Word/Excel/PowerPoint（`+win,+imm,+msctf`）均 **0 次**调用 `ImmSetCompositionWindow` / `ImmSetCandidateWindow` / `NtUserShowCaret`；Word/Excel 的 Win32 光标始终隐藏（`hidden == 1`），Wine `win32u/input.c:2630` 因此跳过 `set_ime_composition_rect()`；三款应用均通过 **TSF（`msctf.dll`）** 报告选区/布局变更，而原版 `msctf/context.c` 的 `OnSelectionChange` / `OnLayoutChange` / `OnTextChange` 为空 stub（且 `onthespot` 下 Wine `xim.c:538` 直接返回 `FALSE`）。
     - 新增第 12 个兼容 DLL `msctf.dll`（[patches/wine-home-msctf.patch](patches/wine-home-msctf.patch)、[lab/msctf.sha256](lab/msctf.sha256)）：在 `OnSelectionChange` / `OnLayoutChange` / `OnTextChange` 中立即读取 `GetGUIThreadInfo` 隐藏光标，并异步发起 `TS_LF_READ` 锁请求，在 `OnLockGranted` 中通过 `ITextStoreACP_GetWnd`（仅当 `IID_ITextStoreACP` 成功）+ `GetSelection` + `GetTextExt` 计算基线坐标，经 `NtUserCallTwoParam(..., 6)`（`NtUserCallTwoParam_SetIMECompositionRect`）同步至 `XNSpotLocation`。
     - 隔离 Xvfb 追踪（`trace+msctf,err+all`）验证三款应用全部存活且 0 页故障/0 `winedbg`：Word 产出 **11 次** `-> spot`（如 `TSF (331, 154)` 与 `caret (331, 159)` 吻合）、Excel 产出 **6 次**（`caret (34, 51)`、`TSF (16, 13)`）、PowerPoint 产出 **3 次**（`TSF (16, 28)` / `(16, 13)`）。
9. **OneDrive 文件下载失败（`503 OriginConnectionAborted` / `xmllite.dll` 重复 `xmlns`）**：
   - 在隔离/脱敏 WinHTTP 报文转储（`HOME2024_WINHTTP_DUMP=1`）中定位到发送至 `_vti_bin/cellstorage.svc/CellStorageService` 的 SOAP 请求存在非法 XML 1.0 重复属性 `<s:Envelope xmlns:s="..." xmlns:s="...">`。
   - 根因：Wine 12.0-rc3 `dlls/xmllite/writer.c` 第 1098 行调用 `writer_find_ns_current(writer, prefix, value)` 时传入了 `prefix = L"xmlns"` 而非 `local`（`L"s"`），且 `writer_find_ns_current` 缺少 `ns->prefix` 空指针检查及默认 `xmlns` 去重。
   - 新增第 13 个兼容 DLL `xmllite.dll`（[patches/wine-home-xmllite.patch](patches/wine-home-xmllite.patch)、[lab/xmllite.sha256](lab/xmllite.sha256)），经独立 `IXmlWriter` 单元测试（5/5 通过）与 `./lab/home2024 probe` 验证，用户实测确认 OneDrive 下载/打开正常。
10. **PowerPoint 幻灯片 SVG 渲染异常（黑框、白色挖空、不透明度失效、模糊光晕丢失）**：
    - PowerPoint 通过自身 SVG 解析器将幻灯片内 `.svg` 转为 Direct2D `ID2D1CommandList` + `ID2D1Effect`（`CLSID_D2D1ColorMatrix`、`CLSID_D2D12DAffineTransform`、`CLSID_D2D1GaussianBlur`）+ `PushLayer`/`PopLayer` 回放（`DrawSvgDocument` 仅用于 UI 图标）。
    - 在 [patches/wine-home-d2d1.patch](patches/wine-home-d2d1.patch) 中修复四处缺陷：
      1. `d2d_cl_sink_Clear` 原先直接调用 `d2d_device_context_Clear`；每段元素命令列表开头的 `Clear({0,0,0,0})` 在 `ALPHA_MODE_IGNORE` 缩略图上会被强制 `a=1` 画成纯黑矩形，在 `ALPHA_MODE_PREMULTIPLIED` 主画布上会擦除下层图形形成白色挖空。现对透明清屏直接忽略，非透明清屏改为受裁剪与不透明度缩放约束的画刷填充。
      2. `CLSID_D2D1ColorMatrix` 原先直通未读取 `D2D1_COLORMATRIX_PROP_COLOR_MATRIX`（`D2D1_MATRIX_5X4_F._44`），导致所有带 `opacity` 属性的 SVG 元素按 100% 不透明绘制。现沿 `d2d_device_context_draw_image_internal` 与 `d2d_command_list_playback_sink` 传递 `opacity_scale`（覆盖画刷绘制、`DrawBitmap`、`DrawImage` 及嵌套 `ID2D1CommandList`）。
      3. `CLSID_D2D1GaussianBlur` 原先落入 `Unhandled effect` 被丢弃；现读取 `D2D1_GAUSSIANBLUR_PROP_STANDARD_DEVIATION` 并以 17 点双环高斯偏移光晕近似（覆盖 `stdDeviation="8"` 的 `softGlow` 滤镜）。
      4. `d2d_cl_sink_PushLayer`/`PopLayer` 原先透传至 Wine stub；现使用栈保存/恢复 `opacity_scale` 并对有限 `contentBounds` 执行轴对齐裁剪。
      5. **几何描边毛刺与圆弧尖顶**（对照用户参考图与 Wine 截图逐像素排查确认）：
         - `geometry.c!d2d_geometry_outline_add_join` 在 `ccw == 0.0f` 时无条件发出 25 DIP 长矩形（未区分共线直连与 180° 折返），导致正弦波与散射波纹曲线上出现大量尖刺毛刺；现对 `dot < -0.9999f || fabsf(ccw) < 1e-6f` 直接返回跳过连接，并在 `device.c!shape_vs_code_outline` 中保护 `1 + dot` 除零并将斜接比例钳制在 `[-10, 10]`。
         - `geometry.c!d2d_figure_add_beziers` 原先用单条二次贝塞尔近似整段 90° 三次贝塞尔，在 `R=345` 的 `Atmosphere` 大圆弧上产生 8.05 px 偏差并形成可见尖顶；现按误差阈值（`<= 0.1 DIP`）递归自适应细分三次贝塞尔（首段 `D2D_VERTEX_TYPE_BEZIER`，后续 `D2D_VERTEX_TYPE_SPLIT_BEZIER`），使 `Atmosphere` 外/内环与 `Earth` 圆弧同参考图一致平滑。
    - 基于用户保存的 `Why_Is_the_Sky_Blue.pptx`（在隔离 Xvfb 副本中分别打开第 2 页、第 3 页与隐藏 `image7.png` 遮挡层后的第 3 页，均不改动 `.local/home2024`）实测：主画布与左侧缩略图黑框、白色挖空、波形毛刺与圆弧尖顶均完全消失，`r=26`（`0.16`）半透明圆内双蓝点清晰可见，`r=46`（`0.1` + `softGlow`）双环光晕与 `image6.svg` 半透明大气层环（`0.28`）及 `N₂`/`O₂` 分子均与参考图吻合；`fixme+d2d` 日志中 `Unhandled effect / image` 为 **0**。
11. **Direct2D 形状抗锯齿（着色器解析 AA + 4× MSAA）与 `winecfg` 配置界面**：
    - 原版 Wine 12.0-rc3 `d2d1/device.c` 的 `shape_ps_code` 对填充曲线与曲线描边均使用二值 `clip(...)`，直线描边与多边形边缘在 `SampleDesc.Count=1` 目标上无抗锯齿。
    - 在 [patches/wine-home-d2d1.patch](patches/wine-home-d2d1.patch) 中同时实现两种抗锯齿路径（支持全局/按应用注册表 `HKCU\Software\Wine\[AppDefaults\<exe>\]Direct2D\AntialiasMode` 及环境变量 `WINE_D2D_AA_MODE` 切换）：
      - **`shader`（默认）**：基于 `ddx/ddy` 的曲线填充/描边解析 AA 与扩展 1px 软边的直线/折线描边 AA（`d2d_outline_vertex.side`）。
      - **`msaa`**：按需创建与目标 `rtv_desc.Format` 匹配的 4× MSAA 离屏纹理与 `rs_msaa`，首次绘制前自动 Seed（全屏 `Clear` 时跳过），并在 `EndDraw`/`Flush`/`SetTarget`/`GetDC`/`CopyFromRenderTarget`/自采样边界自动 `ResolveSubresource`。
      - **`both`**：同时启用着色器 AA 与 4× MSAA（额外平滑小箭头三角形等直线多边形斜边）。
      - **`off`**：保持 Wine 原始无抗锯齿裁剪行为（`shape_vs_code_outline` 在 `pad_px == 0` 时输出 `o.b = 0` 以避免曲线分支误裁上升线段）。
    - 基于 pinned Wine 12.0-rc3 `programs/winecfg` 新增 [patches/wine-home-winecfg.patch](patches/wine-home-winecfg.patch) 与 [lab/winecfg.sha256](lab/winecfg.sha256)，在“显示”选项卡添加中文化 **Direct2D 抗锯齿** 下拉框并接入 `./lab/home2024 winecfg`（`winecfg.exe` 编译开启 `-D__WINESRC__ -Wall -Werror` 零警告，实测界面无截断并正确写入 `[Software\\Wine\\Direct2D] "AntialiasMode"="both"`）。

#### 阶段 5 自动化验证与边界
- `./lab/home2024 probe`（[check-home-login.py](lab/check-home-login.py)）在全新隔离副本中完成全链路验证：
  - Word `/q /w` 正常启动并显示 [“登录以设置 Office”](evidence/phase5/setup.png)。
  - 点击“登录或创建帐户”（必要时先完成 3 步隐私向导，选择不发送可选数据）后，WebView2 159 居中清晰渲染 [微软登录窗](evidence/phase5/account.png)。
  - 输入 `office@example.com` 提交后进入 [“我们需要更多帮助”](evidence/phase5/personal.png)，选择“个人帐户”后成功到达微软个人帐户验证页 [“获取用于登录的代码 / 发送验证码”](evidence/phase5/signin.png)。
  - 全程 0 个 Crashpad `.dmp` 文件、0 个 `ILanguageStatics` `E_NOINTERFACE`、0 个 `7q6ca` / `53u4r` / `0x80040154`。
- **验证边界与已知问题**：
  - 受限于无真实已购 Home 2024 许可的微软帐户，自动化测试仅验证到微软个人帐户登录验证页。最终云端 vNext 令牌签发与三应用可编辑态解锁需用户在 X11/XWayland 桌面上先于 <https://setup.office.com> 兑换密钥，再执行 `./lab/home2024 word` 完成交互登录，最后用 `./lab/home2024 edit` 检验编辑与保存持久化。
  - 在未登录的 Home 2024 Current 副本中，Word（`/q /w`）、Excel（`/e`）及带文档启动的 PowerPoint（`test.pptx`）均通过启动冒烟测试且正常退出；PowerPoint **空启动**（含 `/b`）会因 Wine 12.0-rc3 的 `d2d1.dll!d2d_svg_doc_GetRoot` stub 触发 `mso20win32client.dll` 空指针异常（断言标签 `0x1e3c3840`），与未带 `/w` 的 Word 空启动属同一类 `d2d1` SVG 缺失问题。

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
- 当前阶段 1–3 在 `bwrap` 隔离网络、`Xvfb` 与 `llvmpipe` 软件渲染下完成；阶段 4 仅在校园网授权范围测试了 LTSC 的 KMS v6 激活，未测试真实 GPU、Wayland、中文输入法或剪贴板。

下一阶段优先级：
1. **Home 2024 实名帐户端到端验证**：阶段 5 已打通 `16.0.20625.20262` + WebView2 159 的 OneAuth 个人帐户登录链路；下一步使用已绑定 Home 2024 许可的真实微软帐户运行 `./lab/home2024 word` 登录，并以 `./lab/home2024 edit` 检验云端 vNext 许可下发、Word/Excel/PowerPoint 解锁编辑与保存持久化（同时检查登录后可能出现的 `Windows.Internal.Security.WebAuthentication` 或 DComp 提示）。
2. **Windows VM + RDP/RemoteApp 集成**：若需近期在不篡改 Office 二进制的前提下获得完整可编辑、高保真的 Office 2024 LTSC，建议基于已验证激活的 Windows 10 对照机接入 WinApps/WinBoat 风格的 RDP/RemoteApp 桌面集成。
3. **重绘缺陷定位**：对比真实 GPU 下的窗口重绘，优先复现 Word 按 Escape 后页面外围变黑和 PowerPoint 窗口边缘黑条。
4. **源码化补丁**：获取完整 Wine 12.0-rc3 源码后，将 `combase.dll` 的 `CoRegisterActivationFilter` 与 `services.exe`/`secur32` 启动时序整理为正式源码补丁。
5. **沙箱 DNS 解析排查**：排查 `bwrap` 内 `GetAddrInfoW("kms.ustc.edu.cn")` 返回 `11002`（`WSATRY_AGAIN`）的原因（目前使用 IP 字面量绕过）。
