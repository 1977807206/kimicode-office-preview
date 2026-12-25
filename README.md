# Kimi Code Office 预览

在 Windows 版 Kimi Code Desktop（搭配 kimicode-plus 增强核心）的右侧面板直接预览 Word、Excel、PowerPoint 文件，也支持一键点开 AI 聊天输出里的 Office 文件链接，全程本机离线转换、只读预览，不修改原文件。

![预览效果](docs/preview.png)

## 安装与升级

### 环境要求

- Windows 10 或 11，已安装 Kimi Code Desktop 与 kimicode-plus 增强核心（核心版本 0.2.30 及以上）。
- 本机已安装 Microsoft Office（Word 预览依赖 Microsoft Word，PPT 预览依赖 PowerPoint）。
- 本机已安装 Python 3.10 或更高版本（安装时建议勾选 Add python.exe to PATH）。

### 普通用户安装（Releases 安装包）

1. 安装本地预览服务。到 Releases 页面下载 `office-preview-service-1.0.0.zip` 并解压到任意目录，在解压目录打开 PowerShell 运行：

   ```powershell
   powershell -ExecutionPolicy Bypass -File .\install-service.ps1
   ```

   脚本会自动安装所需 Python 依赖（pywin32、PyMuPDF、openpyxl、matplotlib），把服务部署到 `%APPDATA%\EnhancedKimiDesktop\office-preview-service`，注册登录自启计划任务 `OfficePreviewService` 并立即启动。Word 内核会在检测到 kimicode-plus 核心后自动在后台静默预热。

2. 安装侧边栏插件。到 Releases 页面下载 `kimicode-office-preview-1.0.0.zip`（保持 zip 不解压），在 Kimi Code 的「设置 → 插件」中选择从本地安装，选中这个 zip 并启用。

   也可以只运行一次服务安装脚本并把插件 zip 一起装好：

   ```powershell
   powershell -ExecutionPolicy Bypass -File .\install-service.ps1 -PluginZip "C:\你的路径\kimicode-office-preview-1.0.0.zip"
   ```

> `kimicode-office-preview-1.0.0.zip` 只包含插件运行必需的 `plugin.json`、`renderer.js` 与 `LICENSE`，可直接作为插件包安装。`office-preview-service-1.0.0.zip` 是独立后台服务的安装包，两者分工不同，需要配合使用。

### 源码目录安装

克隆本仓库后，执行以下命令通过 kimicode-plus 核心安装 `plugin/` 目录（需要本机有 Node.js 且 kimicode-plus 正在运行）：

```powershell
node scripts/cplus.mjs install .\plugin
```

后台服务同样在仓库内执行 `service/install-service.ps1` 完成安装与启动。

### 升级与卸载

- 升级：下载新版插件 zip 重新本地安装并启用即可，插件存储的最近打开列表和端口记忆会保留。升级后如果右侧还开着旧面板，建议点外层 `Office 预览 ×` 关掉再重开。
- 卸载：插件在「设置 → 插件」里卸载。后台服务运行安装目录下的 `uninstall-autostart.ps1` 可移除开机自启并停止服务，手动删除 `%APPDATA%\EnhancedKimiDesktop\office-preview-service` 与 `%APPDATA%\EnhancedKimiDesktop\office-preview` 即可清理残留脚本和缓存。

**完整安装参数、权限清单、各格式渲染口径、配置项与常见问题排查见 [详细说明书 docs/manual.md](docs/manual.md)。**

## 使用入口

- 点击侧边栏插件入口「Office 预览」，或在面板里点「选择 Office 文件…」、粘贴文件路径回车、直接把 Office 文件拖进面板。
- 直接点击 AI 聊天输出里的 Office 文件链接或行内代码路径（例如指向 `.docx` 的链接），会自动唤出右侧预览面板并打开对应标签。

## 核心功能

| 模块 | 说明 |
| --- | --- |
| Word 预览 | 独立后台 Word 实例把文档副本导出为 PDF 再分页渲染，保留原版排版、表格、图片与字体，宏执行强制关闭 |
| Word 静默预热 | 服务启动后自动等待 kimicode-plus 核心出现，随后在后台无窗口预热 Word，并支持开机登录自启 |
| Excel 预览 | 按工作表展示带样式、合并单元格与数字格式的表格，matplotlib 原生绘制柱线图与饼图并提取嵌入图片，纯只读不走 PDF |
| PPT 预览 | 独立子进程调 PowerPoint 导出 PDF 后分页渲染，用完即退出，不影响正在使用的 Word 预览 |
| 聊天链接直开 | 点击对话中的 Office 文件链接、文件卡片或行内路径即可打开预览，自动解析相对路径、URL 编码与行号后缀 |
| 多标签与自动刷新 | 单面板内「首页 + 多文件标签」自由切换，原文件每 3 秒检查一次修改时间，变更后自动重载并保留滚动位置 |
| 干净的重开体验 | 点外层 `Office 预览 ×` 关闭面板时自动销毁全部内部文件标签与后台轮询，下次打开回到干净首页 |

## 来源与许可

- 本项目为独立编写的插件与本地预览服务，运行于第三方增强核心 [kimicode-plus](https://github.com/wssz527/kimicode-plus)（`minCoreVersion` 0.2.30，核对基准核心版本 0.2.34）之上，与 Moonshot AI 官方无关。
- 采用 MIT 许可证开源，见 [LICENSE](LICENSE)。Word 与 PowerPoint 文档转换基于 Microsoft Office 本机 COM 自动化，Excel 解析与绘图基于 openpyxl 与 matplotlib，PDF 分页渲染基于 PyMuPDF。
