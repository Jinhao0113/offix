# Office 2024 on Linux

**Office 2024 Home 和 LTSC 均可在 Wine 下离线安装并只读打开中文文档。** Excel 网格、中文单元格和公式结果已经可见。Word 正文、表格及 PowerPoint 幻灯片、缩略图均通过截图对照。Word 重绘和 PowerPoint 窗口边缘仍可能出现黑块。两版均未激活，尚未验证编辑、保存和导出。

[Home Excel](evidence/phase3/home-EXCEL.png) · [LTSC Excel](evidence/phase3/ltsc-EXCEL.png) · [回归记录](evidence/phase3/results.txt) · [实验矩阵与限制](RESEARCH.md)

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
- 用 `./lab/vm start home --network` 启用 QEMU 用户态网络。用 `./lab/vm start ltsc --campus` 启用同样的网络并将原始 UstcKms.bat 放在只读光盘中，不自动运行。校园网与 KMS 可达性未测。该选项仅用于 LTSC。三台来自同一 Windows 安装，不能当成三个独立的 KMS 客户端计数。

[快照检查](evidence/snapshots.txt)通过。已将每个快照导出，再用 qemu-img compare 与对应关机磁盘比对，三份内容一致。已用临时写层验证 Word 首次启动，参见 [Home](evidence/home-word.png) 和 [LTSC](evidence/ltsc-word.png)。

## 在本机复现 Wine 构建与运行

```bash
# 1. 构建补丁版 sppc.dll / slc.dll / efswrt.dll 及校验后的 combase.dll 副本
./lab/build-wine

# 2. 重新生成并校验 patches/wine-sppc.patch，跑 Windows 字节级对照测试
./lab/make-patch
./lab/check-sppc

# 3. 在只读黄金前缀的隔离副本上启动三个应用（或直接打开中文测试文档）
./lab/run-apps home
./lab/run-apps ltsc
./lab/run-apps home docs
./lab/run-apps ltsc docs
```

关键补丁与脚本：
- [patches/wine-sppc.patch](patches/wine-sppc.patch)：许可文件存储实现及诚实 stub（`SLLoadApplicationPolicies`、`SLGetApplicationPolicy`、`SLUnloadApplicationPolicies`、`SLSetAuthenticationData`、`SLGetAuthenticationResult`、`SLConsumeRight`），不伪造许可授权。
- [patches/wine-efswrt.patch](patches/wine-efswrt.patch)：`Windows.Security.EnterpriseData.ProtectionPolicyManager`（`IProtectionPolicyManagerStatics2`）诚实 WinRT stub。
- [lab/build-wine](lab/build-wine)：同时执行对 Wine 12.0-rc3 `x86_64` `combase.dll` 副本中 `CoRegisterActivationFilter` 两处 `E_NOTIMPL` 返回的严格字节校验与补丁（不修改 `.local/tools/`）。
- [lab/run-apps](lab/run-apps)：封装 `LANG=zh_CN.UTF-8`、`SamSs` → `ClickToRunSvc` 启动顺序、`vcruntime140`/`riched20` 覆盖、`efswrt` WinRT 注册、`DisableHardwareAcceleration=1` 与 `RenderTechnology=1`。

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
