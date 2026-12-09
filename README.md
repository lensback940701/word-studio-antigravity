# Word Studio for Antigravity

在 Antigravity 对话或侧栏中预览 Word 文本、划词添加批注，并让 AI 按批注以修订模式修改文档。

**Windows + Microsoft Word：** 可直接操作已经打开的文档，无需为了修改而关闭 Word。

**Windows / macOS / Linux：** 支持本地 `.docx` 的离线预览、原生批注与文字修订。

当前版本：**1.0.1** · [安装说明](安装说明.md) · [检查报告](docs/REVIEW.md) · [更新记录](CHANGELOG.md) · [MIT 许可证](LICENSE)

这是独立开发的社区项目，与 Google、Microsoft 无隶属关系。本轮检查覆盖自动化回归测试和 Linux 安装流程；桌面 Microsoft Word 与 Antigravity 的实际联动仍需在相应环境核验，详见兼容性说明。

## 能做什么

| 功能 | Word 实时模式 | 离线 `.docx` 模式 |
| --- | --- | --- |
| 对话内或侧栏预览段落、批注与修订 | 支持 | 支持 |
| 选中文字添加原生 Word 批注 | 支持 | 支持 |
| 按批注修改并保留修订痕迹 | 支持 | 支持安全的普通文本范围 |
| 回复、解决批注 | 通过 Word COM | 使用 OOXML 批注扩展 |
| 保持桌面 Word 打开 | 支持 Windows 桌面版 Word | 写入前要求文件未被 Word 占用 |
| 定位 Word 光标、保存当前 Word 文档 | 支持 | 不适用 |

预览展示文档结构与文本，**不是 Word 的完整分页排版视图**；图片、公式、页眉页脚及复杂表格不会按原版式呈现。

## 安装

需要 [Python 3.10+](https://www.python.org/downloads/) 和支持 MCP Apps 的 Antigravity 本地客户端。使用预编译界面，无需安装 Node.js。首次安装需要联网下载 Python 依赖。

1. 下载本仓库 ZIP（页面 **Code → Download ZIP**）并**完整解压**。
2. 进入包含 `install.ps1`、`install.sh`、`scripts/`、`plugin/` 的目录。
3. 按系统安装：

### Windows

双击 **`安装WordStudio.bat`**，等待显示安装成功。Python 安装时请启用 **Add Python to PATH**。

也可在 PowerShell 中运行：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\install.ps1
```

如需主动选择清华 PyPI 镜像：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\install.ps1 -UseChinaMirror
```

### macOS / Linux

```bash
chmod +x install.sh
./install.sh
```

主动选择镜像：`./install.sh --use-china-mirror`。

安装完成后，刷新 MCP 服务或重启 Antigravity，确认 `word-studio_word_studio` 已就绪。安装脚本会创建独立 Python 环境与适配本机路径的配置；升级前保留旧版本目录，失败时尝试恢复。完整参数及卸载方法见[安装说明](安装说明.md)。

本仓库采用安装包目录结构，插件本体位于 `plugin/`。请先运行安装脚本；仅把仓库 URL 添加为插件，不能代替本机依赖与路径配置步骤。

## 使用

在 Antigravity 对话中输入：

```text
在对话里预览当前打开的 Word 文档
```

或：

```text
在右侧面板打开 Word Studio，预览 D:\论文\初稿.docx
```

典型流程：

1. 打开文档，阅读正文并添加批注。
2. 点击刷新，让插件读取最新内容。
3. 点击单条批注的处理按钮，或处理全部未解决批注。
4. 审阅 AI 修改的文字和修订痕迹；按需接受或拒绝。

实时模式默认把修改留在打开的 Word 文档中，保存由用户控制。离线模式直接写入指定 `.docx`，并默认记录文字修订。首次使用建议先用文档副本验证工作流。

## 文档保护与适用范围

- 修改前核对文件身份；COM 检测失败时不自动转为离线覆盖。
- 相同文字出现多次时拒绝猜测位置。可提供段落编号、精确目标文字或实际批注 ID。
- 离线操作拒绝修改文献域、内容控件、已有插入修订及其他无法安全处理的范围；添加批注和生成删除修订会保留原文字运行的格式。
- 离线保存前检查文件是否已被外部程序修改，并检查 Word 锁文件；拒绝修改只读、受编辑保护或带数字签名的文档。
- XML 解析禁用 DTD、实体展开和外部网络读取，并限制压缩包与 XML 的大小。

这些检查不能保证处理任意复杂 Word 文档。涉及文献管理器、复杂版式或多程序同时编辑时，应审阅实际结果并保留原件。

### 兼容性

| 环境 | 本轮验证范围 |
| --- | --- |
| Linux、Python 3.12、MCP Python SDK 2.3.0 | 后端回归、真实 stdio 协议、离线文档往返及完整安装 |
| 前端预编译 HTML | DOM 回归、依赖审计、可重复构建 |
| Windows 安装、Word COM | 代码审查和模拟 COM 测试；未在桌面 Word 中实测 |
| macOS 安装 | 代码审查；未在 macOS 真机实测 |
| Antigravity 对话、侧栏和全局页 | 已按官方 MCP Apps 接口检查；未在实际宿主中完成端到端测试 |

实时模式需要 Windows 桌面版 Microsoft Word；不支持通过 COM 联动 WPS、网页版 Word 或 macOS Word。COM 连接的是系统注册的 Word 实例，不保证发现所有独立启动的 Word 进程。云端文档应使用插件实际返回的完整路径或名称，不能用同名本地文件代替。

## 隐私

插件自身通过本地 stdio MCP 与宿主通信，不包含遥测或自建上传服务。预览与工具返回的文档内容、文件路径和批注可能进入 Antigravity 对话及模型请求，具体取决于宿主设置。点击处理批注会把相应内容提交到当前对话。最近使用的文档路径保存在本机插件数据目录中。

## 开发与测试

```bash
python -m venv .venv
# Windows: .venv\Scripts\python -m pip install -r plugin\requirements.txt
.venv/bin/python -m pip install -r plugin/requirements.txt
.venv/bin/python -m unittest discover -s tests -v

# 仅修改前端时需要 Node.js 20.11+
npm --prefix plugin/ui ci --ignore-scripts
npm --prefix plugin/ui test
npm --prefix plugin/ui run build
```

前端依赖有锁文件，发布时包含 `plugin/ui/dist/app.html` 与完整的第三方许可证文本。不得提交实际研究文档、本机配置、数据目录或虚拟环境。提交问题时请提供版本、操作步骤和脱敏后的最小示例。

## 许可证

原创代码使用 [MIT License](LICENSE)。预编译界面包含第三方代码，其许可证保留在 [第三方声明](THIRD_PARTY_NOTICES.md) 和 [前端完整声明](plugin/ui/THIRD_PARTY_NOTICES.md) 中。

## English overview

Word Studio is a local MCP server and MCP App for Google Antigravity. It provides structured Word previews, native comments, and tracked text edits. On Windows it can work with an already-open desktop Microsoft Word document through COM; other platforms use conservative offline OOXML editing. Install Python 3.10+, extract the entire repository, then run `install.ps1` on Windows or `./install.sh` on macOS/Linux. Node.js is needed only for frontend development. See the [review report](docs/REVIEW.md) for tested behavior and limitations. This is an independent community project.
