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

本地开发构建与本地安装包默认共用当前用户个人证书库中的 `WordLens Local Development` 自签名 RSA 代码签名证书。脚本优先复用有效、带私钥且剩余有效期超过七天的证书，多个候选选择到期最晚者；没有候选时创建 RSA 3072、SHA-256、一年有效期且私钥不可导出的证书。两个构建脚本均支持 `-CertificateThumbprint` 指定符合相同条件的证书。GitHub Actions 使用单独生成并保存在仓库 Secrets 中的发布证书，准备方式见下文“GitHub Actions 发布”。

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

托管 Runner 使用独立 CI 测试入口，也可在本地运行：

```powershell
.\scripts\Test-CI.ps1
# 仅验证发布证书生成、导入及失败处理
.\scripts\Test-ReleaseSigning.ps1
```

`Test-CI.ps1` 在独立 PowerShell 进程中执行构建工具、开发及发布证书、基础应用和安装配置测试，任一组失败即停止。基础应用测试不传 `-Word` 或 `-Viewer`，安装测试使用 `-ConfigurationOnly`；不启动 Word、查看器交互测试或真实安装。它仍需要 .NET SDK、.NET Framework 4.8 targeting pack、Visual Studio Office 开发工具和 PIA；本地运行前也须关闭 Word，安装配置测试会拒绝在 Word 运行时清理数据。应用测试初始化会准备本地开发证书和 Office 配置，工作流在这些测试通过后再导入独立发布证书。

`Test-ReleaseSigning.ps1` 使用一次性测试证书验证内存生成、手动密码确认、空输入自动生成密码及其 PFX 解密、有效期、签名用途、私钥匹配、导入、重复导入拒绝及错误输入。它不读取正式发布 Secrets；测试期间临时写入当前用户证书库，结束时清理测试证书及私钥。

按需运行部分测试：

```powershell
# 基础应用测试；可组合 -Viewer 和 -Word
.\scripts\Test-Application.ps1
.\scripts\Test-Application.ps1 -Viewer -Word
# 已构建应用测试后，单独运行定位的大文档性能比较（50/150/450 个显式分页，含图片与表格）
.\tests\WordLens.Tests\bin\Debug\net48\WordLens.Tests.exe --word-locate-performance
# 首次定位与 150% 缩放的冷文档补充检查
.\tests\WordLens.Tests\bin\Debug\net48\WordLens.Tests.exe --word-locate-performance-cold
# 双击打开性能：普通图、大图及同段多图，每组首次打开和 8 次连续打开
.\tests\WordLens.Tests\bin\Debug\net48\WordLens.Tests.exe --preview-startup-performance
# 按需比较指定夹具的连续打开：省略 --no-warmup 即启用预热
.\tests\WordLens.Tests\bin\Debug\net48\WordLens.Tests.exe --preview-startup-performance --scenario large --no-warmup
# 共享预览 STA：线程复用、异常隔离、旧会话收尾及无 Word 回调停机
.\tests\WordLens.Tests\bin\Debug\net48\WordLens.Tests.exe --viewer-runtime
# 显示器往返：同一 Word 窗口与控制器，嵌入式/浮动图片、重复双击及文字双击
.\tests\WordLens.Tests\bin\Debug\net48\WordLens.Tests.exe --word-monitors
# 预热完成后的相同双屏检查
.\tests\WordLens.Tests\bin\Debug\net48\WordLens.Tests.exe --word-monitors-warm
# 预览保持打开时触发真实 DPI 变化，检查固定比例和适应模式
.\tests\WordLens.Tests\bin\Debug\net48\WordLens.Tests.exe --viewer-dpi
# 单图并行启动、慢解码期间响应、关闭及运行时故障恢复检查
.\tests\WordLens.Tests\bin\Debug\net48\WordLens.Tests.exe --preview-startup
# 无显示预热：无 HWND/焦点变化、临时窗口释放、取消与失败恢复
.\tests\WordLens.Tests\bin\Debug\net48\WordLens.Tests.exe --viewer-warmup
# 真实冷进程对比；每种方式、每种夹具各 5 个独立进程样本，执行前关闭 Word
.\scripts\Test-PreviewColdStart.ps1 -Samples 5
# 单个冷进程样本（baseline / ready / immediate；ordinary / large / paragraph）
.\tests\WordLens.Tests\bin\Debug\net48\WordLens.Tests.exe --preview-cold-sample ready ordinary
# 安装辅助程序及安装包测试
.\scripts\Test-Installer.ps1
# 仅配置测试，不构建完整安装包
.\scripts\Test-Installer.ps1 -ConfigurationOnly
# 依赖下载与缓存测试
.\scripts\Test-DependencyDownload.ps1
.\scripts\Test-InnoSetup.ps1
```

应用测试支持 `-OutputDirectory` 指定测试程序输出目录。进程外 Word 集成测试不能代替真实 VSTO 双击接入验证；该行为需在正常启动的桌面 Word 中检查。

`--word-monitors` 和 `--word-monitors-warm`（包含在 `Test-Application.ps1 -Word` 中）枚举当前显示器，将测试专用 Word 窗口依次移到各屏并返回首屏，以系统 DPI 上下文调用双击入口，检查命中、上下文恢复、动画边界、预览所在屏幕与关闭后的选区。两者分别覆盖立即打开与预热完成后打开，并核对 PMv2 HWND、当前原生/WPF DPI、按钮物理尺寸和命中区域，以及已知 200×120 图片的100%、120%旋转和适应窗口尺寸与中心。`--viewer-dpi`（包含在 `-Viewer` 中）使用测试专用原生来源窗口，让同一预览 HWND 在显示器间往返，验证真实 DPI 消息后的固定物理比例与适应模式重算。仅有一屏时不能覆盖跨屏 DPI 变化；混合缩放、相同缩放和左侧/上方副屏需分别在对应显示配置下运行。测试进程固定自身 DPI 模式以稳定合成鼠标输入，生产代码不修改 Word 进程的 DPI 设置。

`Test-PreviewColdStart.ps1` 交错运行关闭预热、等待预热完成、控制器创建后立即触发三种方式，每个样本启动独立测试进程和 Word 实例，使用 GDI+ 生成夹具，避免提前执行 WPF 编码/渲染。输出首次/再次打开耗时、控制器构造及预热提前量、预热阶段耗时和进程私有内存变化；原始日志、samples.json 和含中位数/P95 的 summary.csv 默认写入 artifacts/warmup-cold。内存快照包含 CLR/WPF 缓存和堆保留，不代表临时窗口的存活内存。测量不包含 Word 启动到插件加载的真实 VSTO 时间，也不是冷机器或显示器扫描输出测量。

冷进程测试仅在自己的测试进程中固定系统 DPI 感知模式，避免 WPF 初始化改变合成鼠标坐标的解释；生产代码不修改 Word 的 DPI 模式。运行基准时避免外部鼠标输入。仅合成图片命中被拒绝的夹具允许以全新进程补样（默认最多两次，原始失败日志保留）；实际代码异常和超时直接终止。`-Resume` 可接续相同构建和样本数的中断批次，构建指纹包含测试程序、DLL 和配置文件；其他条件应保持一致。

定位性能测试离线生成 DOCX，再在测试专用 Word 实例中打开；不通过 COM 批量编辑或强制全文分页。报告输出至 `artifacts/locate-performance.md`，区分原生首次布局、热定位、远距离、重复与近距离定位，并采样完成后两秒的窗口响应和 Word CPU。首次打开与原生分页耗时不能视为动画耗时；合成样本不代表所有真实文档。每个场景设有超时保护，只会终止该测试新建的 Word 进程。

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

安装包构建会在仓库根目录存在 `.git`（目录或 worktree 文件）且 Git 可读取 HEAD 时，将完整 commit ID 写入 Viewer 程序集元数据。仓库按钮 tooltip 保留第一行应用名与版本号，第二行显示 `Commit: ` 和前 7 位小写 commit ID；未提交修改不添加额外标记。普通 Debug、Release 开发构建保持原 tooltip。源码包没有 `.git`、未安装 Git、没有提交或读取失败时，省略 commit 信息，不阻断打包；运行时不依赖 Git。

| 默认目录 | 用途 |
| --- | --- |
| artifacts/installer | 打包中间文件，每次构建前清空 |
| artifacts/installer-tools | Inno Setup 构建工具缓存 |
| artifacts/releases | 安装 EXE 和 SHA-256 校验文件 |

安装包构建须串行执行。指定 `OutputDirectory` 后，中间文件和产物写入其 `installer`、`releases` 子目录，相对路径按调用者当前目录解析；公共缓存仍使用仓库的 `artifacts/installer-tools`。

固定依赖由 installer/Dependencies.json 管理。构建只准备 Inno Setup 工具。安装器在缺失 VSTO Runtime 时才下载运行库。更新清单前，从微软官方下载并核对有效的 Microsoft Corporation Authenticode 签名和文件版本，再记录 HTTPS 地址和 SHA-256。

构建脚本还支持 `-CertificateThumbprint` 和 `-ChineseMessagesPath`，不提供 `IsccPath` 或 `RuntimePath` 参数。简体中文安装器翻译保留来源署名；Inno Setup 许可见[官方说明](https://jrsoftware.org/isorder.php)。安装包的权限、签名提示及运行库行为见[安装说明](../installer/Installation.md#安装与升级)。

### GitHub Actions 发布

工作流位于 [`.github/workflows/release.yml`](../.github/workflows/release.yml)，使用 `windows-2022` 和 PowerShell 7。先将工作流及相关脚本提交到默认分支 `master`，在仓库 `Settings → Actions → General` 启用 Actions，并允许工作流引用的 GitHub 官方 Actions。发布任务通过 `GITHUB_TOKEN` 的 `contents: write` 权限创建 Release，无需额外 PAT 或 GitHub CLI。

首次配置时，在本地普通 PowerShell 7 终端生成独立发布证书：

```powershell
.\scripts\New-ReleaseSigningSecret.ps1
# 可选：指定有效期，默认 1095 天，允许 8–36500 天
.\scripts\New-ReleaseSigningSecret.ps1 -ValidDays 1825
```

上面两条命令按需选择一条执行。密码提示处可直接回车：脚本使用加密安全随机数生成器生成 32 字节随机数据，将其 Base64 作为 PFX 密码，无需再次确认，并在终端打印 `WORDLENS_SIGNING_PFX_PASSWORD=...`。也可手动输入非空密码，此时需要再次输入确认，手动密码不会打印。

脚本在内存中生成 RSA 3072、SHA-256、自签名代码签名证书，并以 `WORDLENS_SIGNING_PFX_BASE64=...` 格式输出加密 PFX 的 Base64。自动生成密码时，两项连续打印如下；手动输入密码时只打印 PFX 一项：

```text
WORDLENS_SIGNING_PFX_PASSWORD=xxx
WORDLENS_SIGNING_PFX_BASE64=xxx
```

证书保持现有校验所需的 `CN=WordLens Local Development` 身份，但使用独立密钥，不复用本地开发证书。

在仓库 `Settings → Secrets and variables → Actions` 手工新增两个 Repository Secrets：`WORDLENS_SIGNING_PFX_BASE64`, `WORDLENS_SIGNING_PFX_PASSWORD`

只在首次配置或主动轮换时生成证书，多次发布复用这两个 Secrets。

`Import-ReleaseCertificate.ps1` 由工作流调用，从同名环境变量读取 Secrets，在内存中解码并验证 PFX，再将证书及私钥导入 Runner 的 `CurrentUser\My`，输出证书指纹。它要求单张符合项目身份及用途的自签名 RSA 证书、匹配私钥且剩余有效期超过七天；缺失、损坏、密码错误或同指纹证书已存在时失败，不生成替代证书。工作流将指纹传给 `Build-Installer.ps1 -CertificateThumbprint`，并在构建成功或失败后清理导入的证书及私钥。

触发方式与结果：

| 方式 | 行为 |
| --- | --- |
| 推送 `v*` 标签 | 校验、测试、构建并发布对应 GitHub Release |
| Actions → Release → Run workflow，选择 `master`，`tag` 留空 | 构建本次选中的 master 提交，仅保存 Actions Artifact |
| 同上，`tag` 填写已存在的标签 | 构建并发布指定标签，可用于补发 |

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
