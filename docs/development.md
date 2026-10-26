# 开发与构建

所有命令从仓库根目录使用 PowerShell 7 执行。功能见[功能与支持范围](spec.md)，模块与实现约束见[技术设计](design.md)，终端用户操作见[安装说明](../installer/Installation.md)。

## 环境与开发构建

需要 Windows 11 x64、64 位桌面 Word、VSTO Runtime、.NET Framework 4.8 targeting pack、.NET SDK，以及带 Office/SharePoint 开发工具的 Visual Studio。

```powershell
.\scripts\Check-Environment.ps1
.\scripts\Initialize-Environment.ps1
.\scripts\Build-AddIn.ps1
```

`Initialize-Environment.ps1` 会创建或复用签名证书，自动探测 Visual Studio、Office targets 和 Office PIA，并使用 Visual Studio 完整 MSBuild 还原整个解决方案的包。支持 `-CertificateThumbprint` 指定证书，以及 `-Configuration Debug|Release` 指定还原配置，默认 Debug。

开发构建使用 Visual Studio 完整 MSBuild 还原和构建 Debug 加载项，生成签名清单，并注册到 `HKCU\Software\Microsoft\Office\Word\Addins\WordLens.AddIn`。构建后正常启动桌面 Word；修改加载项后关闭并重新启动 Word。VSTO 宿主固定 x64，修改宿主配置时需同时检查 Visual Studio 项目加载与命令行编译。

### 签名证书

开发构建与安装包共用当前用户个人证书库中的 `WordLens Local Development` 自签名 RSA 代码签名证书。脚本优先复用有效、带私钥且剩余有效期超过七天的证书，多个候选选择到期最晚者；没有候选时创建 RSA 3072、SHA-256、一年有效期且私钥不可导出的证书。两个构建脚本均支持 `-CertificateThumbprint` 指定符合相同条件的证书。

需要显式创建证书时：

```powershell
.\scripts\New-SigningCertificate.ps1
# 已有同名证书时，创建另一张证书并指定有效期
.\scripts\New-SigningCertificate.ps1 -Force -ValidDays 730
```

脚本保留已有证书，不导出私钥、不添加根证书或修改全局 Office 信任策略。选用的指纹写入被 Git 忽略的 `artifacts/WordLens.Signing.props`。更换签名身份后，已安装的 WordLens 须先卸载再安装。

## 测试

全部自动测试入口：

```powershell
.\scripts\Test.ps1
```

该入口在独立 PowerShell 进程中执行构建工具、证书、应用、安装及卸载测试，任一组失败返回非零。安装测试会构建签名安装包，可能下载依赖、创建或复用证书；注册及卸载测试使用隔离路径，运行库卸载使用模拟操作。

执行前关闭 Word，使用可访问交互桌面、剪贴板、Word COM 及当前用户注册表的会话。查看器和 Word 测试会覆盖剪贴板；应用测试退出时清理其临时文档和目录。

按需运行部分测试：

```powershell
# 基础应用测试；可组合 -Viewer 和 -Word
.\scripts\Test-Application.ps1
.\scripts\Test-Application.ps1 -Viewer -Word
# 安装辅助程序及安装包测试
.\scripts\Test-Installer.ps1
# 仅配置测试，不构建完整安装包
.\scripts\Test-Installer.ps1 -ConfigurationOnly
# 依赖下载与缓存测试
.\scripts\Test-DependencyDownload.ps1
.\scripts\Test-InnoSetup.ps1
.\scripts\Test-VstoRuntime.ps1
```

应用测试支持 `-OutputDirectory` 指定测试程序输出目录。进程外 Word 集成测试不能代替真实 VSTO 双击接入验证；该行为需在正常启动的桌面 Word 中检查。

应用测试的每组进程默认等待 300 秒，只有实际退出且退出码为 0 才算通过；输出 `PASS` 后卡在退出清理也算超时。超时后终止该测试进程，最多等待 5 秒确认退出，再间隔 2 秒重试当前组一次。断言失败、非零退出、启动失败和构建失败不重试；重试成功仍保留首次超时警告。Word 测试超时后若仍有 Word 实例运行，会报告 PID 并停止重试，须先关闭残留实例。

可用 `-TimeoutSeconds`、`-RetryCount`、`-RetryDelaySeconds` 调整等待秒数、额外尝试次数和重试间隔；`-RetryCount 0` 禁用重试，超时必须为正数。完整测试入口使用同样的默认值。例如：

```powershell
.\scripts\Test-Application.ps1 -Viewer -Word -TimeoutSeconds 600 -RetryCount 1 -RetryDelaySeconds 2
```

卸载向导可用隔离预览检查页面，不操作真实 WordLens 或运行库：

```powershell
.\scripts\Test-UninstallWizard.ps1 -Preview -Language zh -RuntimeRecord true
```

`Language` 支持 `en`、`zh`，`RuntimeRecord` 支持 `true`、`false`、`missing`，预览产物与操作记录保存在输出目录。

## 安装包构建

```powershell
.\scripts\Build-Installer.ps1
# 自定义输出根目录，必须不存在或为空
.\scripts\Build-Installer.ps1 -OutputDirectory 'C:\Builds\WordLens'
```

安装包独立构建 Release，隔离开发加载项注册和信任写入，不替换 Debug 注册。构建验证 VSTO 清单签名和发布依赖摘要；产物为 `WordLens-<版本>-win-x64-setup.exe` 及 `.sha256`，版本来自 `Directory.Build.props`。

| 默认目录 | 用途 |
| --- | --- |
| artifacts/installer | 打包中间文件，每次构建前清空 |
| artifacts/installer-tools | Inno Setup 与 VSTO Runtime 公共依赖缓存 |
| artifacts/releases | 安装 EXE 和 SHA-256 校验文件 |

安装包构建须串行执行。指定 `OutputDirectory` 后，中间文件和产物写入其 `installer`、`releases` 子目录，相对路径按调用者当前目录解析；公共缓存仍使用仓库的 `artifacts/installer-tools`。

固定依赖版本、下载地址和摘要由 `installer/Dependencies.json` 管理。构建自动准备 Inno Setup x64 便携版和微软 VSTO Runtime 离线包，校验摘要、发布者及版本，有效缓存可离线复用；构建时不运行 VSTO Runtime 安装程序。已有安装程序缓存验证失败时终止，需删除对应缓存后重试；Inno Setup 部署文件损坏时从已验证安装程序重新部署。

构建脚本还支持 `-CertificateThumbprint` 和 `-ChineseMessagesPath`，不提供 `IsccPath` 或 `RuntimePath` 参数。简体中文安装器翻译保留来源署名；Inno Setup 许可见[官方说明](https://jrsoftware.org/isorder.php)。安装包的权限、签名提示及运行库行为见[安装说明](../installer/Installation.md#安装与升级)。

## 清理与诊断

移除开发注册，保留构建产物和证书：

```powershell
.\scripts\Unregister-AddIn.ps1 -WhatIf
.\scripts\Unregister-AddIn.ps1 -CleanCertificate:$false
```

未指定 `CleanCertificate` 时询问是否删除项目证书，默认保留；指定 `-CleanCertificate` 则清理匹配证书及私钥。

完整开发清理：

```powershell
.\scripts\Clean-Development.ps1 -WhatIf
.\scripts\Clean-Development.ps1
# 逐项确认
.\scripts\Clean-Development.ps1 -Confirm
```

正式清理前关闭 Word 和 WordLens.Tests。脚本删除固定开发注册、项目证书及私钥、解决方案项目的 bin/obj、本机配置、已识别的测试临时文件、artifacts 顶层日志及应用调试日志。删除前检查路径边界和目录链接，保留 `.vs`、语言配置、调试文档及导出图片，不清空整个 artifacts 或系统临时目录。

完整清理也影响共享证书或注册项的其他工作副本。重新构建可恢复开发配置和注册；签名身份变化后，已安装的 WordLens 须先卸载再安装。

强制停止所有 Word 进程会丢弃未保存内容，可先预览：

```powershell
.\scripts\Stop-Word.ps1 -WhatIf
.\scripts\Stop-Word.ps1
```

应用及安装日志位置见[安装说明](../installer/Installation.md#配置与日志)。
