# 更新日志

## 0.3.0（2026-12-23）

### WPS 自动发现与启动

- 优先从 Windows 注册表发现 WPS：文件关联的 `shell\open\command`，以及当前用户/本机/32 位视图的 `App Paths`。
- 手动配置的 `wpsOfficeViewer.wpsOffice6Path` 改为兜底路径，注册表数据优先，避免旧版本目录在升级后继续被使用。
- 使用 `wps.exe /prometheus /wps|/et|/wpp "<文件>"` 官方启动方式，不经过 shell。
- 注册表读取带 5 秒短 TTL 缓存，支持 GB18030 / UTF-16LE 输出，并正确解析带引号的 Windows 命令行。
- `package.json` 声明 `os: ["win32"]`，非 Windows 平台给出明确错误提示。

### 支持更多格式

- Word：`.doc`、`.docx`、`.docm`、`.dot`、`.dotx`、`.dotm`、`.rtf`、`.wps`、`.wpt`。
- Excel：`.xls`、`.xlsx`、`.xlsm`、`.xlsb`、`.xlt`、`.xltm`、`.et`、`.ett`。
- PowerPoint：`.ppt`、`.pptx`、`.pptm`、`.pps`、`.ppsx`、`.ppsm`、`.pot`、`.potx`、`.potm`、`.dps`、`.dpt`。

### 状态与错误反馈

- 区分正在检测、正在启动、已启动（PID）、正常退出、异常退出码/信号、ENOENT/EACCES 等具体错误，并设置启动响应超时。
- 面板新增“选择 WPS 安装目录”“重新检测”“复制诊断信息”“查看日志”操作；选择目录后自动保存到正确的设置作用域。
- 修改 `wpsOfficeViewer` 设置后，已打开的报错/待启动面板会自动重新检测。
- 同一文档 3 秒内的重复启动请求会被忽略（包括并发标签页和命令面板），失败后可以立即重试。
- 修正 `launchOnOpen: false` 时手动按钮无法启动的问题，并让命令面板识别当前自定义编辑器标签页。

### 工程

- 增加 21 个 `node:test` 单元测试。
- 同步 `package-lock.json`，恢复 `npm ci`。
- 添加 Windows GitHub Actions CI。

## 0.2.0

- 初始版本发布
- 支持 WPS Office 和 Microsoft Office
- 支持所有常见 Office 文档格式
- 自动检测 Office 安装路径
- 自定义编辑器面板
