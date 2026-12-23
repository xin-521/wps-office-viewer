# Office 文档查看器 (WPS/MS Office)

在 VS Code 中打开 Word/Excel/PPT 文档时，自动启动 WPS 或 Microsoft Office，并在编辑器区域显示关联面板。

## 功能特性

- 在 VS Code 编辑器中打开常见 WPS 文档：Word/Excel/PowerPoint 及 WPS 原生 `.wps` / `.et` / `.dps`、模板和宏格式
- 自动检测并启动 WPS Office 或 Microsoft Office
- 显示文档路径和真实的启动状态（检测、启动、PID、退出码或具体错误）
- 支持再次打开和在资源管理器中显示文档

## 安装要求

- VS Code 1.85.0 或更高版本
- 已安装 WPS Office 或 Microsoft Office

## 安装方法

1. 在 VS Code 扩展市场中搜索 "Office 文档查看器"
2. 点击安装

## 使用方法

### 方法一：直接打开文档

1. 在 VS Code 中打开任意受支持的 Office/WPS 文档
2. 编辑器会自动显示文档信息面板，并按注册表发现结果启动 WPS
3. 需要重试时点击“再次用 WPS 打开”；面板还提供“选择 WPS 安装目录”“重新检测”“复制诊断信息”“查看日志”

### 方法二：使用命令

1. 按 `Ctrl+Shift+P` 打开命令面板
2. 输入并选择以下命令之一：
   - `Office: 用 Office 打开当前文件`
   - `Office: 用 WPS 打开当前文件`
   - `Office: 用 Microsoft Office 打开当前文件`

## 配置选项

在 VS Code 设置中搜索 `wpsOfficeViewer`，可配置以下选项：

| 设置项 | 类型 | 默认值 | 说明 |
|--------|------|--------|------|
| wpsOfficeViewer.preferredOffice | string | "auto" | 首选 Office 程序（auto/wps/msoffice） |
| wpsOfficeViewer.wpsOffice6Path | string | "" | 手动兜底路径：包含 `wps.exe` 的 office6 文件夹或其版本目录（优先使用注册表自动发现） |
| wpsOfficeViewer.msofficePath | string | "" | Microsoft Office 安装路径（留空自动查找） |
| wpsOfficeViewer.launchOnOpen | boolean | true | 打开文档时是否自动启动 Office |

## 技术说明

由于 VS Code 的 Webview 基于 Web 技术，无法直接嵌入原生 Windows 窗口。本扩展通过以下方式工作：

1. 在 VS Code 编辑器区域显示 HTML 面板
2. 面板显示文档信息和状态
3. 点击按钮时启动对应的 Office 应用程序
4. 使用 `spawn` 以分离模式启动 Office，不影响 VS Code

## 自动检测路径

### WPS Office
Windows 上按以下顺序查找并启动 WPS（注册表优先，自动跟随当前版本）：

1. Windows 注册表中 WPS 的文件关联命令，例如 `HKCR\ET.Xlsx.6\shell\open\command`，也支持 `KWPS.Document.9` / `KET.Workbook.9` / `KWPP.Presentation.9` 等 WPS 原生格式 ProgID；
2. 注册表 `App Paths` 中的 `wps.exe` / `et.exe` / `wpp.exe`（当前用户、本机及 32 位视图）；
3. 设置项 `wpsOfficeViewer.wpsOffice6Path` 指定的兜底目录（office6 目录、其版本父目录或 `wps.exe`）；
4. 常见安装目录 `%LOCALAPPDATA%\Kingsoft\WPS Office\<版本>\office6`。

通过注册表或目录找到 WPS 后，使用 WPS 当前注册的官方启动方式：`wps.exe /prometheus /wps|/et|/wpp "<文档>"`，不经过 cmd/PowerShell，也不会拼接 shell 命令。因此 WPS 升级换了版本目录后仍然可以自动找到新版本，手动配置的旧路径只在注册表找不到时才作为兜底。注册表读取结果有 5 秒短 TTL 缓存，既减少 `reg.exe` 调用，也能很快感知到 WPS 升级。

支持的格式：

- Word：`.doc` `.docx` `.docm` `.dot` `.dotx` `.dotm` `.rtf` `.wps` `.wpt`
- Excel：`.xls` `.xlsx` `.xlsm` `.xlsb` `.xlt` `.xltm` `.et` `.ett`
- PowerPoint：`.ppt` `.pptx` `.pptm` `.pps` `.ppsx` `.ppsm` `.pot` `.potx` `.potm` `.dps` `.dpt`

当前启动器仅支持 Windows（`package.json` 已声明 `os: ["win32"]`）。

启动状态会区分“正在检测”“已启动（含 PID）”“启动进程正常退出”“启动进程异常退出（退出码）”“找不到可执行文件 / 无权限”等情况；详情和诊断信息会写入输出面板 `WPS Office Viewer`。修改 `wpsOfficeViewer` 设置后，已经打开的报错/待启动面板会自动重新检测。同一文档 3 秒内的重复启动请求会被忽略，失败后可立即重试。面板上的“选择 WPS 安装目录”“重新检测”“复制诊断信息”“查看日志”可用于自助排查。

### Microsoft Office
扩展会自动在以下位置查找：
```
C:\Program Files\Microsoft Office\
C:\Program Files (x86)\Microsoft Office\
```

如自动检测失败，可在设置中手动指定路径。

## 开发者

### 构建和运行

```bash
# 安装依赖
npm install

# 编译 TypeScript
npm run compile

# 开发模式运行
F5 (在 VS Code 中按 F5 启动调试)
```

### 发布

```bash
# 安装 vsce
npm install -g @vscode/vsce

# 打包
vsce package

# 发布
vsce publish
```

## 许可证

MIT License

## 贡献

欢迎提交 Issue 和 Pull Request！

## 更新日志

### 0.3.0
- 注册表优先自动发现 WPS（文件关联 / App Paths / 5 秒缓存），使用官方 `wps.exe /prometheus` 启动方式
- 真实启动状态、错误与退出码反馈；新增选择目录、重新检测、复制诊断、查看日志按钮
- 支持 WPS 原生、模板、宏等更多格式；仅支持 Windows
- 同一文档 3 秒内重复启动去重
- 新增 21 个单元测试、Windows CI，并同步 `package-lock.json`

### 0.2.0
- 初始版本发布
- 支持 WPS Office 和 Microsoft Office
- 支持所有常见 Office 文档格式
- 自动检测 Office 安装路径
- 自定义编辑器面板
