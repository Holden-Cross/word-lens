# WordLens 安装说明 / Installation

Repository：[Holden-Cross/word-lens](https://github.com/Holden-Cross/word-lens)

## 简体中文

### 安装与升级

支持 Windows 11 x64、64 位 Microsoft 365 桌面版 Word 或 Word 2024。保存文档并关闭 Word，双击安装包。已有 VSTO Runtime 时可离线安装。

- 程序固定安装到当前用户的 `%LOCALAPPDATA%\Programs\WordLens`，不影响其他账户。
- 仅在缺少 VSTO Runtime 时，安装器才提示从微软下载并校验运行库，只有安装该组件需要管理员权限。下载失败可重试，也可在其他设备访问[微软官方下载页](https://www.microsoft.com/zh-cn/download/details.aspx?id=105522)，将文件转移到本机手动安装，再重跑 WordLens 安装器。若提示重启，重启后重新运行安装器。
- 默认使用 `WordLens Local Development` 自签名证书，安装器添加限定于部署清单位置及签名公钥的当前用户 VSTO 信任，不安装根证书。组织策略仍可能禁止加载。安装 EXE 未使用公开受信任的代码签名证书，VSTO 清单签名不能消除 EXE 的 Windows 安全提示。
- 安装后启动 Word，双击正文图片打开查看器，可在 Word 的 COM 加载项设置中启用或禁用 WordLens。
- 升级时关闭 Word，运行安装包，保留语言偏好和用户数据；同版本可重装，不支持降级。签名身份改变时须先卸载再安装。
- 提示已有开发注册时，先运行仓库的 `scripts/Unregister-AddIn.ps1` 再安装；安装器不会覆盖开发注册。

### 卸载

关闭 Word，从 Windows“已安装的应用”或控制面板卸载。确认页点击“卸载”后原窗口显示进度；取消、Esc 或关闭确认页均不执行清理。直接运行 `unins000.exe` 会先显示系统默认卸载确认。

确认页提供以下选项：

| 选项 | 默认与行为 |
| --- | --- |
| 清理用户数据 | 默认勾选，删除当前账户的 `%LOCALAPPDATA%\WordLens`；取消勾选可保留 |
| 卸载 VSTO Runtime | 仅配置记录由 WordLens 安装过运行库时显示，默认勾选；取消勾选可保留 |

运行库是系统共享组件，卸载需管理员权限，可能影响其他 Office 加载项。取消授权或运行库卸载失败不阻止 WordLens 卸载；可稍后通过 Windows 设置卸载运行库。需要重启时仅提示，不自动重启。

卸载只移除本安装器创建且仍匹配的注册和信任。用户数据清理失败会记录日志并提示，程序继续卸载。静默卸载保留运行库及用户数据。原始 Word 文档、已导出的图片及其他账户数据不受影响。

### 配置与日志

| 位置 | 内容 |
| --- | --- |
| `%LOCALAPPDATA%\WordLens\config.ini` | 语言偏好及运行库安装记录 |
| `%LOCALAPPDATA%\WordLens\ExportRecovery` | 导出临时文件恢复记录 |
| `%LOCALAPPDATA%\WordLens\SetupTransaction` | 安装事务备份；自动恢复失败时保留供排查 |
| 用户临时目录 | 安装日志，退出后改名为 `WordLens Setup Log … .txt`，运行期间为 `Setup Log … .txt`；改名失败则保留原名 |

配置在安装环境检查通过后自动创建。`[General]` 中 `language` 默认为 `auto`，支持 `zh-CN`、`en`。`[Installation]` 中 `vsto_runtime_installed_by_wordlens` 默认为 `false`。由 WordLens 补装成功后设为 `true`，记录与卸载所用的安装程序在重启重试和升级时保留。

安装时显式指定 `/LOG="路径"` 可保留指定日志名称。通过 Windows“已安装的应用”卸载时自动生成日志；手动运行卸载程序可使用同一参数指定日志。

## English

### Installation and upgrades

Requires Windows 11 x64 and 64-bit desktop Microsoft 365 Word or Word 2024. Save documents, close Word, and double-click the installer. Setup works offline when VSTO Runtime is already installed.

- Installs to `%LOCALAPPDATA%\Programs\WordLens` for the current user only.
- If VSTO Runtime is missing, setup offers to download and verify it. Only the Microsoft installer requires administrator approval. If the download fails, retry or use the [Microsoft download page](https://www.microsoft.com/en-us/download/details.aspx?id=105522) on another device, transfer the file, install it manually and rerun WordLens setup. If prompted to restart, reboot and rerun setup.
- Uses a self-signed `WordLens Local Development` certificate by default. Current-user VSTO trust is restricted to the manifest location and signing public key; no root certificate is installed. Organizational policies may block loading. The EXE lacks publicly trusted code signing; VSTO manifest signatures do not remove Windows warnings for it.
- Start Word and double-click a body image to preview it. Enable or disable WordLens in Word’s COM Add-ins settings.
- Upgrades retain language preferences and user data. Close Word before running setup. Same-version reinstalls are supported; downgrades are rejected. A signing identity change requires uninstalling first.
- Development registrations are not overwritten. If detected, run the repository’s `scripts/Unregister-AddIn.ps1` before installing.

### Uninstallation

Close Word and uninstall through Windows “Installed apps” or Control Panel. Confirm to show progress in the same window; Cancel, Esc, or closing the confirmation page performs no cleanup. Running `unins000.exe` directly adds the default system confirmation first.

The confirmation page offers these options:

| Option | Default and behavior |
| --- | --- |
| Clean up user data | Selected by default; removes this account’s `%LOCALAPPDATA%\WordLens`. Clear to keep data. |
| Uninstall VSTO Runtime | Shown only when configuration records runtime installation by WordLens; selected by default. Clear to keep it. |

The shared runtime requires elevation to remove and may affect other Office add-ins. Canceled elevation or runtime removal failure does not stop WordLens removal; remove the runtime later in Windows Settings. Restarts are reported, never automatic.

Only matching registrations and trust entries owned by setup are removed. Data cleanup failures are logged and reported without stopping removal. Silent uninstall keeps the runtime and user data. Word documents, exported images, and other accounts’ data are unaffected.

### Configuration and logs

| Location | Contents |
| --- | --- |
| `%LOCALAPPDATA%\WordLens\config.ini` | Language preference and runtime installation record |
| `%LOCALAPPDATA%\WordLens\ExportRecovery` | Recovery records for temporary export files |
| `%LOCALAPPDATA%\WordLens\SetupTransaction` | Setup backups, retained if recovery fails |
| User temporary directory | `Setup Log … .txt`, renamed to `WordLens Setup Log … .txt` after exit; original name retained on failure |

Setup creates configuration after environment checks. `[General]` → `language` accepts `auto` (default), `zh-CN`, or `en`. `[Installation]` → `vsto_runtime_installed_by_wordlens` defaults to `false`. When WordLens installs the runtime, it records `true` and retains the verified installer for removal across restarts and upgrades.

`/LOG="path"` preserves a specified setup log name. “Installed apps” uninstall logs automatically; manual uninstall accepts the same parameter.
