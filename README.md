# Office 2024 on Linux

**阶段 1 已完成，阶段 2/3 已打通应用启动与文档打开。** 在 Wine 12.0-rc3 + MSXML 6 SP2 上应用 `sppc`/`slc` 与 `efswrt` 补丁并禁用硬件加速后，Office 2024 Home（`Home2024Retail`）与 LTSC（`ProPlus2024Volume`）均已完成离线安装（`odt_shell_exit=0`、`Main: returned: 0`），且 Word、Excel、PowerPoint 六个组合均可零崩溃启动并打开中文 `.docx` / `.xlsx` / `.pptx`（当前处于未激活/只读态，部分重绘区域存在黑块）。详见[调研报告与实验矩阵](RESEARCH.md)、[Wine 运行摘要](evidence/wine.txt)与[阶段 1/2 截图及日志](evidence/phase2/)。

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
- [lab/run-apps](lab/run-apps)：封装 `LANG=zh_CN.UTF-8`、`SamSs` → `ClickToRunSvc` 启动顺序、`vcruntime140`/`riched20` 覆盖、`efswrt` WinRT 注册与 `DisableHardwareAcceleration=1`。

基线安装复现与校验：

```bash
./lab/wine-test home stable builtin
./lab/wine-test ltsc devel msxml6
python3 lab/summary.py .local/home-devel-patched.ECjfg1
python3 lab/summary.py .local/ltsc-devel-patched.uxsyGx
sha256sum -c lab/media.sha256
sha256sum -c lab/dependencies.sha256
```

`vm/`、`.local/` 和 `source/` 是本机资产，未纳入版本控制。两个已完成的黄金安装前缀保留在 `.local/home-devel-patched.ECjfg1` 与 `.local/ltsc-devel-patched.uxsyGx`，实验脚本始终在 `--reflink=auto` 副本上运行，不会改动黄金前缀或 `.local/tools/`。早期基线原始日志保留在 [evidence/runs](evidence/runs)，Windows 与 Wine 的 ODT 配置在 [lab/odt](lab/odt)。
