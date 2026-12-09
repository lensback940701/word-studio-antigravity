# Word Studio for Antigravity

**Word 窗口保持打开，AI 按你的批注直接修订原文。**

把 Word 的正文、批注和修订接入 Antigravity App：你可以在对话或右侧面板里读文档、划词提意见，也可以继续在 Microsoft Word 中工作，让 AI 直接修改当前打开的文档。

**预览与批注：Windows / macOS / Linux** · **Word 实时联动：Windows 桌面版 Microsoft Word**

[快速安装](#安装) · [两项核心功能](#两项核心功能) · [工作流程](#工作流程) · [检查报告](docs/REVIEW.md) · 当前版本 **1.0.1**

![Word Studio 概念主视觉：Antigravity 对话与保持打开的 Word 文档协同工作](docs/assets/word-studio-hero.png)

*概念主视觉，由 AI 生成，用于说明产品理念；不是软件实机截图。实际界面与能力以当前代码和下文说明为准。*

## 为什么需要 Word Studio

**Antigravity 的 Word 交互预览缺口，会把阅读、反馈和 AI 修改拆成几件事。** 官方更新记录已经支持模型读取 Word 附件，同时记录了 Word artifact 通过下载提示打开的处理方式。对写论文、审稿或修改长文档的人而言，仍然需要一个可以直接看正文、选中文字、留下原生批注，再把修改送回文档的工作界面。[官方说明](#官方参考与宿主差异)

为了处理文档而切换到 IDE，也会中断以对话为中心的流程：当前官方文档明确，Antigravity IDE 和 CLI 只运行 MCP 的文字工具，不呈现 App 中的交互式 MCP Apps 界面。Word Studio 把预览、批注和 AI 修订放回 **Antigravity App 的同一段对话**，并连接你正在使用的 Word 文档。[宿主能力说明](https://antigravity.google/docs/mcp-apps/)

## 两项核心功能

### 1. Word 不用关：直接修订当前打开的文档

**保持 Microsoft Word 窗口和文档打开，边看、边批注、边让 AI 修改。**

在 Windows 上，Word Studio 连接当前活动的 Word 文档，也可定位你指定的已打开文档。每次刷新或调用工具时，它会读取 Word 会话中的最新正文与批注；你刚加的意见无需先保存、关闭文档，再交给 AI 处理。

AI 可以按批注定位原文、开启修订模式、修改文字并回复批注。修改直接出现在打开的 Word 文档中，你继续使用熟悉的 Word 审阅界面检查、接受或拒绝修订，最后决定何时保存。

```text
读取当前打开的 Word 文档中的未解决批注，按批注逐条修改。
全程使用修订模式，不要关闭 Word；修改后回复批注并刷新预览。
```

### 2. 留在 Antigravity：预览 Word、划词加批注

**在当前对话中查看文档，或把 Word Studio 固定在右侧面板。**

预览中可以阅读段落、查看批注和文字修订，选中一段文字添加原生 Word 批注，再将单条意见或全部未解决批注交给当前对话中的 AI 处理。修改后刷新预览，即可继续审阅下一处。

这一功能在 Windows、macOS 和 Linux 上均可使用。目标是未被 Word 占用的本地 `.docx` 时，插件可离线读取正文，把批注和修订写回该文件，之后用 Word 打开审阅。已打开的 Word 无法连接时，会提示错误，不转为离线覆盖。

```text
在对话里预览 D:\论文\初稿.docx
```

```text
在右侧面板打开 Word Studio
```

## 工作流程

![Word Studio 工作流程：选择文档、添加批注、AI 修订和人工审阅，并区分 Word 实时模式与离线模式](docs/assets/workflow.svg)

*流程图按插件的两种文档模式绘制。实时模式始终保留 Word 窗口；离线模式把修改写回本地文件。*

两项功能共用同一套文档工具，插件按目标文件的状态选择操作方式：

|  | Word 实时模式 | 本地 DOCX 离线模式 |
| --- | --- | --- |
| 使用条件 | Windows 上目标文档已在桌面 Word 打开 | 目标是未被 Word 占用的本地 `.docx` |
| 文档状态 | 直接读取打开的 Word 会话，包括尚未保存的修改 | 读取磁盘上的文件 |
| 阅读与批注 | 在 Word 或 Antigravity App 中操作 | 在 Antigravity App 中操作 |
| AI 修改 | 直接修改打开的文档，默认保留修订 | 对安全的普通文本范围写入原生修订 |
| 保存方式 | 在 Word 或 Word Studio 面板中点击保存，或明确要求 AI 保存 | 修改成功即写回指定文件 |

**典型用法：** 打开文档 → 添加批注 → 刷新并交给 AI → 审阅修订 → 继续修改或保存。实时模式下，无需在这些步骤之间关闭 Word。首次使用可先用文档副本熟悉流程。

## 安装

需要 [Python 3.10+](https://www.python.org/downloads/) 与 **Antigravity App v2.34.0+**（支持 MCP Apps）。Windows 实时模式另需桌面版 Microsoft Word。预览界面已预编译，普通使用无需 Node.js；首次安装需要联网下载 Python 依赖。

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

## 适用范围与验证

Word Studio 的预览面向正文阅读、批注和文字修订；它不复刻 Word 的完整分页、图片、公式、页眉页脚或复杂表格版式。需要核对排版时，可在保持打开的 Microsoft Word 中审阅。

### 文档保护

- 修改前核对文件身份；COM 检测失败时不自动转为离线覆盖。
- 相同文字出现多次时拒绝猜测位置。可提供段落编号、精确目标文字或实际批注 ID。
- 离线操作拒绝修改文献域、内容控件、已有插入修订及其他无法安全处理的范围；添加批注和生成删除修订会保留原文字运行的格式。
- 离线保存前检查文件是否已被外部程序修改，并检查 Word 锁文件；拒绝修改只读、受编辑保护或带数字签名的文档。
- XML 解析禁用 DTD、实体展开和外部网络读取，并限制压缩包与 XML 的大小。

这些检查不能保证处理任意复杂 Word 文档。涉及文献管理器、复杂版式或多程序同时编辑时，应审阅实际结果并保留原件。

### 已验证内容

Windows、macOS 和 Linux 的自动化检查与安装、卸载流程已经通过，覆盖后端回归、真实 MCP 协议通信和前端 DOM。桌面 Word 与 Antigravity App 的完整交互仍需在实际环境验证。详细结果见[检查报告](docs/REVIEW.md)，跨系统任务状态见 [GitHub Actions](https://github.com/lensback940701/word-studio-antigravity/actions)。

| 环境 | 本轮验证范围 |
| --- | --- |
| Windows / macOS / Ubuntu，Python 3.10 与 3.12 | 后端回归、真实 stdio 协议和离线文档往返；三种系统的 3.12 任务另通过实际安装与卸载 |
| 前端预编译 HTML | DOM 回归、依赖审计、可重复构建 |
| 桌面 Word COM | 代码审查和模拟 COM 测试；未在实际 Microsoft Word 中完成联动验证 |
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

这是独立开发的社区项目，与 Google、Microsoft 无隶属关系。原创代码使用 [MIT License](LICENSE)。预编译界面包含第三方代码，其许可证保留在 [第三方声明](THIRD_PARTY_NOTICES.md) 和 [前端完整声明](plugin/ui/THIRD_PARTY_NOTICES.md) 中。

## 官方参考与宿主差异

以下说明依据 2026-12-09 查阅的官方资料。它们描述宿主提供的能力，不代表 Word Studio 已完成所有环境的实机测试。

1. [Antigravity 更新记录](https://antigravity.google/docs/changelog/)：v2.16.0（2026-09-22）加入 Office 附件与模型原生读取；v2.21.1（2026-10-07）将 Word 等 artifact 的打开行为改为下载提示。这支持区分模型读取附件与用户交互预览，不能据此否定前者。
2. [MCP Apps 官方说明](https://antigravity.google/docs/mcp-apps/)：交互式 MCP Apps 界面在 Antigravity App v2.34.0+ 渲染；IDE、CLI 等客户端可调用同一 MCP 服务的文字工具，但不挂载交互界面。全局页没有关联对话，批注提交应在对话内卡片或当前对话侧栏中进行。

## English overview

**Keep Microsoft Word open while AI revises the active document with tracked changes.** Word Studio also brings structured Word previews, text selection and native comments into Antigravity App conversations and side panels. On Windows it works directly with an already-open desktop Word document through COM; when a local DOCX is not open in Word, it uses conservative offline OOXML editing on Windows, macOS and Linux. The interactive UI requires Antigravity App v2.34.0+; IDE and CLI clients expose plain-text MCP tools. Install Python 3.10+, extract the full repository, then run `install.ps1` or `./install.sh`. See the [review report](docs/REVIEW.md) for verification boundaries.
