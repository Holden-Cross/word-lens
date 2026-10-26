<div align="center">

![WordLens](docs/assets/wordlens.png)

# WordLens

**一款 Windows Word 图片查看插件，支持通过双击预览图片**

</div>

## 开发

### 文档

- [功能与支持范围](docs/spec.md)
- [技术设计](docs/design.md)
- [开发与构建](docs/development.md)

### 环境要求

- Windows 11 x64
- .NET Framework 4.8 targeting pack
- PowerShell 7
- 64 位桌面 Word
- VSTO Runtime
- .NET SDK
- Office PIA
- Visual Studio 的 Office/SharePoint 开发工具

### 准备

- 检查本机开发环境 ``.\scripts\Check-Environment.ps1``
- 初始化开发环境 ``.\scripts\Initialize-Environment.ps1``

### 构建

- 构建 VSTO 加载项并注册到当前用户的开发加载项 ``.\scripts\Build-AddIn.ps1``
- 构建安装包 ``.\scripts\Build-Installer.ps1``
    - 指定输出目录 ``-OutputDirectory``

### 测试

- 运行全部测试 ``.\scripts\Test.ps1``

### 清理

- 代码格式化 ``.\scripts\Format-Code.ps1``
- 停止当前所有 Word 实例 ``.\scripts\Stop-Word.ps1``
    - 预览 ``-WhatIf``
- 移除当前用户已注册的 WordLens 加载项 ``.\scripts\Unregister-AddIn.ps1``
    - 预览 ``-WhatIf``
    - 跳过交互并保留证书 ``-CleanCertificate:$false``
- 开发环境清理 ``.\scripts\Clean-Development.ps1``
    - 预览 ``-WhatIf``
    - 逐项执行 ``-Confirm``

## AI 使用情况

### AI 参与程度

- [ ] **无**：未使用 AI 辅助开发。
- [ ] **辅助编写**：主要使用 AI 自动补全、代码解释或局部修改。
- [ ] **协作开发**：AI 参与函数、模块或复杂逻辑的实现，由开发者主导设计与集成。
- [x] **AI 主导**：AI 参与主要架构或大量核心代码的生成，开发者主要负责需求、引导与调整。

### 代码验证状态

- [ ] 已经过系统性人工 Code Review
- [x] 已通过自动化测试
- [ ] 尚未完成全面审查或验证
