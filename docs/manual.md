# Kimi Code Office 预览 详细说明书

对应版本：插件 `1.0.0`（`local.office-preview`），本地预览服务 `1.0.0`。核对基准为源码目录 `plugin/` 与 `service/` 中当前发布的实现。返回 [README](../README.md)。

## 1. 运行环境、安装、权限与数据位置

### 运行环境与外部依赖

- 操作系统：Windows 10 或 11（脚本与服务仅面向 Windows 编写，使用 Windows 计划任务与原生 COM 自动化）。
- 宿主：Kimi Code Desktop 与 kimicode-plus 增强核心。插件清单声明 `minCoreVersion` 为 `0.2.30`，实测核对基准为核心 `0.2.34`。
- Office 内核：本机需安装并激活 Microsoft Word（用于 `.doc`、`.docx`、`.docm`、`.rtf`）和 Microsoft PowerPoint（用于 `.ppt`、`.pptx`）。首次使用前建议手动打开一次 Word 和 PowerPoint 完成初始激活与隐私提示向导，避免后台自动化被首次启动弹窗阻塞。
- Python：3.10 或更高版本。服务运行需要 4 个第三方 Python 包：
  - `pywin32`（Word 的 COM 自动化与兜底文件选择对话框）
  - `PyMuPDF`（导入名为 `fitz`，把 PDF 各页渲染成 PNG 位图）
  - `openpyxl`（解析 Excel 单元格、样式、合并区域、图表数据与嵌入图片）
  - `matplotlib`（绘制 Excel 图表，纯本地无界面后端）

### 安装、升级与卸载行为

`service/install-service.ps1` 支持以下参数（都有默认值，不带参数直接运行即可完成服务安装并启动）：

| 参数 | 默认值 | 作用 |
| --- | --- | --- |
| `-InstallDir` | `%APPDATA%\EnhancedKimiDesktop\office-preview-service` | 后台服务脚本与 `pythonw.txt` 解释器路径配置的存放目录 |
| `-PluginZip` | 空字符串 | 可选，传入插件 zip 路径时，安装完服务后自动调用本地核心接口安装并启用插件 |
| `-SkipDeps` | 关闭（默认会检查依赖） | 跳过 pip 自动安装步骤，但仍会执行一次 import 校验，缺包会直接报错 |
| `-NoStart` | 关闭（默认立即启动） | 注册开机自启后不立即启动服务，适合只想先配置自启的用户 |

其他行为说明：

- 解释器探测顺序：先尝试 `py -3` 启动器，再尝试 PATH 上的 `python`。脚本把对应的 `pythonw.exe`（无控制台窗口的解释器）绝对路径写入安装目录的 `pythonw.txt`，`start-service.vbs` 每次启动时读取该文件，因此即使 PATH 环境变量变化也能用正确的 Python 启动。
- 升级服务时脚本会先调用旧 `stop-service.ps1` 停掉正在运行的服务，再覆盖复制文件并重新拉起计划任务。
- 卸载服务：`uninstall-autostart.ps1` 删除计划任务 `OfficePreviewService` 并调用 `stop-service.ps1` 请求服务退出，同时清理预热的 Word 进程。服务进程正常退出时通过 `atexit` 清理自己创建的 Word 实例。
- 开机自启与预热关系：服务随用户登录自启，但服务本身不会一开机就启动 Word。预热循环每 5 秒检测一次 kimicode-plus 核心进程 `enhanced-kimi-windows-amd64.exe` 是否在运行（检测结果有 3 秒缓存），发现核心在运行且 Word 尚未预热时才启动静默预热，避免脱离宿主白白占用内存。

### 声明的插件权限（capabilities）与用途

| 权限 | 用途 |
| --- | --- |
| `ui:entry` | 在侧边栏注册「Office 预览」入口按钮 |
| `ui:right-panel` | 在右侧面板挂载 `Office 预览` 标签页并调用 `open` 将其激活到前台 |
| `ui:message` | 声明用于消息/会话区域集成的 UI 能力 |
| `net:127.0.0.1` | 允许插件通过核心 `net.fetch` 访问本机 `127.0.0.1` 上的预览服务端口 |
| `storage` | 读写插件私有存储中的 `recentFiles`（最近打开列表）与 `servicePort`（上次命中的服务端口） |
| `attachments` | 当用户把文件拖进面板时，通过 `ctx.attachments.stage` 暂存文件并读取其本机路径，读取后立即释放暂存批次 |

### 数据与缓存位置

- 服务脚本目录：`%APPDATA%\EnhancedKimiDesktop\office-preview-service\`。
- 服务数据目录：`%APPDATA%\EnhancedKimiDesktop\office-preview\`，其中包含：
  - `cache/`：按「文件绝对路径 + 大小 + 修改时间」哈希命名的缓存子目录，存放导出的 `preview.pdf` 与 `meta.json`。
  - `snapshots/`：打开文档时复制的临时副本，防止读取过程中原文件被外部编辑器写入或占用。
  - `service.log`：服务启动、停止、Word 预热与转换日志（HTTP 访问日志默认关闭，不写文件）。
  - `port.json`：当前监听的端口号记录。
- 缓存清理：服务启动时会清理 5 天前的旧缓存与快照子目录。
- 插件存储：保存在核心数据库的插件存储表中，重装或升级插件时保留。覆盖安装插件不会自动替换界面上已经挂载的旧 DOM，因此升级后建议关掉外层面板标签再重开。

## 2. 界面布局与稳定性

右侧「Office 预览」面板由宿主 `ctx.rightPanel.mount` 挂载一次，外层是宿主的 `Office 预览` 标签，内部是自绘工作区：

- 顶部标签条：`首页` 标签固定存在且不可关闭，每打开一个文件就增加一个以文件名命名的标签（显示完整文件名，鼠标悬停显示完整路径），标签右侧的 `×` 只关闭该文件标签并销毁它的定时器。如果文件标签很多超出宽度，标签文字会省略号截断。
- 单挂载约束的原因：宿主的 `rightPanel.mount` 按 `pluginId` 存储实例，对同一插件重复 mount 会先销毁前一个面板。因此插件全程只调用一次 `mount`，所有文件切换都在内部工作区里完成。
- 外层关闭联动清理：宿主关闭外层 `Office 预览` 标签时默认只隐藏面板而不销毁 DOM。插件用 `MutationObserver` 监听外层标签按钮从文档中被移除（仅切换原生标签而不关闭时外层按钮不会被移除，因此不会误清理），一旦确认关闭就主动销毁内部所有文件标签、停止全部轮询定时器并重置挂载句柄。下次重开一定是全新面板。

## 3. 交互规则与打开方式

### 打开文件的五种入口

1. 聊天链接点击：直接点击 AI 回复里的 Office 文件超链接、文件引用标签或行内代码格式的路径。
2. 原生文件选择框：首页「选择 Office 文件…」按钮优先调用 `window.kimiDesktop.showOpenDialog` 弹出 Electron 原生对话框（筛选 Word、Excel、PowerPoint 三类格式）。若宿主没有这个方法，则请求本地服务 `/api/pick-file` 用 pywin32 弹 Windows 文件对话框兜底。
3. 粘贴路径：在首页输入框粘贴路径（支持首尾双引号自动去除）后回车或点「打开」。
4. 拖拽文件：把文件从资源管理器拖进面板（出现高亮提示），松手后经 `attachments.stage` 取出路径，只取拖入文件中的第一个 Office 类型文件打开，非 Office 文件会提示不支持。
5. 最近打开列表：首页列出最近成功调起打开的 20 个文件（按打开时间倒序，相同路径只保留最新一次），点击条目直接重开，点右侧 `×` 仅从列表移除该条记录，不删除磁盘文件。

### 文件标签工具栏与预览操作

- Word 与 PPT 视图工具栏：文件名、`缩小`、`放大`、`刷新`、`用 Office 打开`。
- Excel 视图工具栏：文件名、`刷新`、`用 Excel 打开`，以及工作表切换标签。
- `缩小` / `放大`：调整页面显示缩放比例。分页图清晰度按公式 `zoom = max(1.6, min(3.5, CSS宽度 × 屏幕像素比 × 1.2 ÷ PDF页宽))` 计算后向服务请求对应缩放级别的 PNG，因此在高分屏或放大查看时仍然保持锐利。
- `刷新`：强制跳过 PDF 文件缓存和 Excel 内存元数据缓存重新转换，页图重新加载，保持当前滚动位置。
- `用 Office 打开` / `用 Excel 打开`：请求本地服务执行 `os.startfile(路径)`，用系统默认关联程序打开原文件。因为预览读的是副本或只读句柄，用外部 Office 打开不会与预览进程争抢锁。
- 自动刷新：每个文件视图每 3 秒请求一次 `/api/stat` 获取文件 `mtimeNs` 和大小。仅当文件的修改时间与当前已加载的不一致时才触发强制重新加载，平时不会改变滚动位置。视图不可见或隐藏时跳过当次检查。

## 4. 各格式渲染口径

所有格式都限制单个文件最大 300MB，超限直接返回错误提示。文件后缀匹配不区分大小写。

### Word（.doc、.docx、.docm、.rtf）

1. 转换在一条专用 STA（单线程单元）COM 工作线程上执行，保证 COM 套间规则稳定，不与其他请求交叉污染。
2. 使用 `win32com.client.DispatchEx("Word.Application")` 创建独立的新 Word 进程，不接管用户已经打开的 Word 窗口。实例属性为 `Visible=False`，`AutomationSecurity=3`（强制禁用宏），后台打开不弹宏警告。
3. 先把原文件复制到 `snapshots/` 下的快照路径，再用 `Documents.Open` 以只读方式打开副本，调用 `ExportAsFixedFormat(pdf_path, 17)` 导出 PDF，然后关闭文档但不退出常驻 Word 实例，方便下一个文档复用进程。
4. 首次无缓存转换超时时间为 120 秒，前端等待上限同为 120 秒。导出后的 PDF 按文件路径、大小、mtime 缓存，二次打开直接命中缓存，通常毫秒级返回。
5. 页图由 PyMuPDF 逐页渲染成 PNG，再以 base64 字符串封装在 JSON 里返回给插件（避免二进制编码与响应大小限制问题）。前端先取第 1 页确认尺寸与页数并立即显示，后续页按需并发补齐，不是一次性把所有页塞进 DOM。
6. 预热：服务确认核心在线后自动启动预热线程，通过打开并关闭一个最小的临时空白文档来完成完整初始化并记录预热耗时。可通过环境变量 `OFFICE_PREVIEW_PREWARM_WORD=0` 关闭自动预热（关闭后第一次打开 Word 文档时才现场启动内核）。

### Excel（.xlsx、.xlsm，以及 .xls 的限制）

- Excel 不走 Office COM 导出 PDF，因此预览过程中完全不启动 Excel 进程，也不依赖系统打印机配置。
- 解析方式：用 `openpyxl` 分别以 `data_only=True`（读 Excel 上次保存时计算的缓存结果）和 `data_only=False`（读公式原文）打开两次工作簿，外加样式信息合并渲染表格。会还原合并单元格、背景填充色、字体颜色与加粗、边框、数字格式文本等。
- 公式显示规则：优先显示 `data_only=True` 得到的缓存值。如果文件是程序生成且从未被 Excel 打开保存过，公式格没有缓存值，单元格会显示公式原文，鼠标悬停也能看到公式文本。
- 行加载：首屏请求 120 行（`maxRows=120`），如果数据还有更多行，底部出现「继续加载更多」按钮，每次点击追加 200 行并重新渲染当前已加载范围。
- 图表与图片：用 matplotlib 绘制表格中的柱状图、折线图和饼图等原生图表（显式加载 `C:\Windows\Fonts\msyh.ttc` 微软雅黑作为字体，防止中文标题和图例变成方框），嵌入图片从 `openpyxl` 的图片对象中提取原始字节直接显示。工作表可点底部标签切换。
- 老版 `.xls` 限制：`.xls` 后缀虽然在白名单内，但 `openpyxl` 不支持 Excel 97-2003 二进制格式，打开 `.xls` 会报错。请先在 Excel 中「另存为」`.xlsx` 再预览。

### PPT（.ppt、.pptx）

- 在独立 Python 子进程（`--ppt-worker` 参数模式）中通过 COM 调用 `PowerPoint.Application`，窗口状态设为最小化（`WindowState=2`），导出 PDF 后立即 `Quit()` 退出 PowerPoint 进程。
- 放在独立子进程的原因是 PowerPoint COM 调用与常驻 Word COM 线程隔离，避免 PowerPoint 弹窗或异常把 Word 预览通道卡死。
- 子进程超时上限为 75 秒，超时后只清理本次新建起来的 `POWERPNT.EXE` 进程，不碰用户自己打开的 PowerPoint。导出的 PDF 复用与 Word 相同的 PDF 缓存与 PyMuPDF 分页渲染流程。

## 5. 聊天链接识别与路径解析规则

### 哪些元素可点击

插件在 `document` 上注册捕获阶段 `click` 监听器（早于页面自身的链接跳转处理执行，命中后阻止默认跳转并停止冒泡）。同时满足以下条件才会拦截：

- 点击目标位于聊天区域内（匹配祖先 `.chat`、`.chat-main`、`main`、`.u-turn`、`.a-msg` 或 `.turn`），且不在预览面板自身（`.okp-root`）或消息编辑器（`.ProseMirror`）内部。
- 命中以下任一元素且提取出的路径后缀符合 Office 扩展名（`.doc`、`.docx`、`.docm`、`.rtf`、`.xls`、`.xlsx`、`.xlsm`、`.ppt`、`.pptx`，后缀后允许跟 `:行号` 或 `:起-止`）：
  - 带 `data-file-path` 属性的元素（排除 `data-file-kind="folder"` 文件夹或带 `data-file-deleted` 的已删除文件）。
  - `.mention-pill` 提及标签（读取 `data-mention-action-path` 或 `data-mention-path`）。
  - `a[href]` 超链接：优先看 `href` 属性，不符合后缀时再看链接显示文本。
  - 不在 `<pre>` 代码块内的行内 `<code>` 标签：文本长度小于 500 字符且整体以 Office 后缀结尾。

### 路径清洗与查找顺序

提取出的字符串先去掉 `file://` 前缀、URL 百分号解码（如 `%20`、中文编码）、去掉尖括号包裹与尾部 `:行号`，然后请求 `/api/resolve-file` 在本地查找真实文件：

1. 绝对路径（含盘符与 UNC 网络路径 `\\server\share`）：直接规范化后检查文件是否存在。
2. 相对路径：读取 `~/.kimi-code/projects.json` 中的项目列表，按 `last_opened_at` 从新到旧排序，依次拼接「项目根目录 + 相对路径」和「项目父目录 + 相对路径」检查是否存在。
3. 递归兜底：前两类都未命中且输入不是绝对路径时，按文件名（忽略大小写）在最近的几个工作区根目录下用 `os.walk` 递归查找。限制相对深度不超过 6 层、最多遍历 6000 个目录，并跳过 `.git`、`node_modules`、`__pycache__`、`.venv`、`venv`、`$recycle.bin`、`appdata` 等目录。
4. 找不到时：不静默丢弃，在右侧面板首页显示「打开失败：未在本地找到该文件」提示，并在插件活动日志里记录 warn 记录，方便对照排查。

## 6. 本地服务接口与网络边界

- 监听地址：只绑定 `127.0.0.1`，从端口 `17891` 起依次尝试到 `17895`，哪个空闲用哪个。插件侧也只请求这 5 个端口，不做局域网或外网请求。
- 请求鉴权与来源防护：
  - 除 `/health` 健康检查外，所有 GET 和 POST 接口都要求请求头 `X-Office-Preview: 1`，缺失或值不对返回 HTTP 403。
  - 任何带有浏览器 `Origin` 头的请求一律拒绝并返回 HTTP 403，防止用户浏览网页时页面里的脚本偷偷跨站调用本机转换接口。
  - 请求体上限 1MB，所有文件路径在服务端重新规范化并校验存在性与后缀白名单。
- 外部网络访问：服务运行过程不主动连接任何外部服务器，不下载模板、不上传文档内容、不调用在线转换接口。唯一联网时机是安装阶段 `install-service.ps1` 调 pip 安装 Python 依赖。
- 文档安全：Word 强制关闭宏执行，所有 Office 文件预览均为只读打开副本，不会向原文件写回任何内容。

## 7. 常见问题 FAQ

**Q1：点聊天链接后提示「未连接到本地预览服务」，或者首页红灯？**

先在 PowerShell 执行 `Start-ScheduledTask -TaskName OfficePreviewService` 手动拉起计划任务，再查看 `C:\Windows\System32\tasks` 里是否存在该任务。若任务不存在，重新运行 `install-service.ps1`。若服务起来了但插件仍报未连接，查看 `%APPDATA%\EnhancedKimiDesktop\office-preview\service.log` 最后几行报错，常见原因是 Python 依赖没装全（pywin32 安装后有时需要重开终端）或服务安装时选错了没有装依赖的 Python 解释器。

**Q2：第一次打开 Word 文档等了很久才出来？**

服务登录自启后需要等 kimicode-plus 核心进程出现才会预热 Word，预热本身在本机约需 5 到 20 秒。如果核心启动后你立刻打开一个从未转换过的文档，Word 还在初始化或首次导出 PDF，等转换完成后就会命中缓存，后续打开同一版本文件几乎秒开。

**Q3：Word 或 PPT 一直转圈最后提示超时？**

常见原因依次是：Office 未激活或首次启动向导还没走完、文档加了打开密码、文档正被其他程序以独占锁定状态占用或文档本身损坏。预览服务会先复制文件副本，普通占用不会卡死，但密码保护文档无法绕过密码导出。请先用桌面 Office 正常打开一次该文件排除激活与密码问题。

**Q4：Excel 里公式显示成 `=SUM(...)`，或者 `.xls` 打不开？**

公式格显示公式原文是因为文件没有缓存计算结果，用桌面 Excel 打开并按保存后即可正常显示数值。`.xls` 老格式请另存为 `.xlsx` 再预览。

**Q5：关掉外层 `Office 预览` 后重新打开，为什么之前打开的文件标签没了？**

这是刻意设计的行为：关闭外层标签代表结束本次预览会话，插件会连同内部所有文件标签和后台轮询一起销毁并释放内存。如果只想临时看另一个文件，可以点标签条的 `首页` 切换，或点某个标签的 `×` 单独关闭那一个文件。

**Q6：电脑休眠或隔了一段时间后点链接提示超时？**

笔记本休眠唤醒后计划任务可能被系统挂起，或服务端口还在但进程未恢复响应。执行 `service/stop-service.ps1` 再执行 `Start-ScheduledTask -TaskName OfficePreviewService` 重启一次本地服务即可恢复。

**Q7：想临时关掉 Word 自动预热，不想让后台常驻 WINWORD 进程？**

为当前用户设置环境变量 `OFFICE_PREVIEW_PREWARM_WORD=0`（PowerShell 执行 `[Environment]::SetEnvironmentVariable('OFFICE_PREVIEW_PREWARM_WORD', '0', 'User')`），然后运行 `stop-service.ps1` 并重启 `OfficePreviewService` 计划任务。此后只有真正打开 Word 文档时才会启动 Word 内核。

## 8. 许可与第三方组件

本项目源码采用 MIT 许可证，见根目录 [LICENSE](../LICENSE)。运行时依赖 kimicode-plus 提供的插件宿主接口（`ctx.rightPanel`、`ctx.entry`、`ctx.net`、`ctx.storage`、`ctx.attachments`），并通过 Windows COM 调用本机已安装的 Microsoft Office。第三方 Python 库各自遵循其原始许可证。
