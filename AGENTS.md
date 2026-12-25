# 仓库级开发约定

README、详细说明书、展示图与发版通用规则遵循用户技能 `github-docs-release`，以下为本仓库具体参数。

## 1. 打包与目录映射

- 插件源码目录：`plugin/`（`plugin.json`、`renderer.js`、`LICENSE`）。
- 后台服务源码目录：`service/`（`office_preview_service.py`、`start-service.vbs`、`install-service.ps1`、`install-autostart.ps1`、`stop-service.ps1`、`uninstall-autostart.ps1`）。
- Release 资产清单（版本号 `X.Y.Z` 随发版递增，写入文件名）：
  - `kimicode-office-preview-X.Y.Z.zip`：插件安装包，zip 根目录直接放 `plugin.json`、`renderer.js`、`LICENSE`（不带 `plugin/` 外层目录，不含 `scripts/`、`docs/`、`.git`）。
  - `office-preview-service-X.Y.Z.zip`：本地后台服务安装包，zip 根目录直接放上述 6 个服务文件（不含 `__pycache__`、缓存、`pythonw.txt`）。
- 预览图：`docs/preview.png`，「产品本体」对应右侧外层的 `Office 预览` 标签与宿主面板框架，「核心亮点」对应内部文件标签条与 Word 分页渲染区。截图必须只裁右侧面板矩形区域，不能混入聊天正文。

## 2. 代码与文档同步约束

- 改 `plugin/renderer.js` 或 `service/office_preview_service.py` 的功能、交互、阈值、端口范围、支持格式或配置行为时，同步更新 `README.md` 功能简表和 `docs/manual.md` 对应章节，并同步更新 README 与说明书里的安装包文件名版本号。
- 所有 `.ps1` 文件必须以 **UTF-8 with BOM** 保存，确保 Windows PowerShell 5.1 读取中文注释和提示字符串不出现乱码导致语法错误。
- 启动脚本与安装脚本不得写死某台机器的 Python 绝对路径，统一由 `install-service.ps1` 探测解释器并写入安装目录的 `pythonw.txt`，由 `start-service.vbs` 读取。
- 本仓库绝不提交真实文件预览样本以外的私人文档、`%APPDATA%` 下的缓存或 `service.log`。
- 文档与正文表述避免使用分号，数值不使用千分位逗号。
