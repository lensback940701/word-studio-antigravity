# Word Studio for Antigravity

**Word 窗口保持打开，AI 按批注直接修订当前文档。**

在 Antigravity App 对话或右侧面板中预览 Word 正文、划词添加批注；在 Windows 上，还能连接已经打开的 Microsoft Word，读取最新意见并以修订模式直接修改原文。

![Word Studio 概念主视觉](https://raw.githubusercontent.com/lensback940701/word-studio-antigravity/main/docs/assets/word-studio-hero.png)

*AI 生成的概念主视觉，不是软件实机截图。*

## 两项核心功能

### Word 不用关，直接修改当前文档

保持桌面 Microsoft Word 打开，在 Word 中照常阅读和批注。Word Studio 每次刷新或调用工具时读取当前会话，AI 按意见定位原文、记录修订并回复批注。修改直接出现在 Word 中，由你审阅、接受或拒绝并决定何时保存。

此模式需要 **Windows + 桌面版 Microsoft Word**。

### 留在 Antigravity，完成预览与批注

在当前对话或右侧面板里阅读 `.docx`、选中文字加原生批注，并把意见交给当前对话的 AI。目标是未被 Word 占用的本地 `.docx` 时，插件可离线读写文件；Windows、macOS 和 Linux 均可使用离线模式。已打开的 Word 无法连接时，会提示错误，不转为离线覆盖。

全局独立页可预览和批注；向 AI 提交处理请求需在对话内卡片或当前对话的右侧面板中操作。

![Word Studio 两种文档模式与审阅流程](https://raw.githubusercontent.com/lensback940701/word-studio-antigravity/main/docs/assets/workflow.svg)

*流程图区分打开的 Word 会话与本地离线文件；实时模式保留 Word 窗口，离线模式直接写回文件。*

## 为什么放在 Antigravity App 中

Word Studio 补齐 Word 的交互预览、批注和修订工作流，让原文与 AI 对话保持关联。模型读取附件、用户交互预览和操作正在打开的 Word 文档，是需要分别打通的环节。

根据 [Antigravity 官方 MCP Apps 文档](https://antigravity.google/docs/mcp-apps/)，交互界面在 **Antigravity App v2.34.0+** 渲染；IDE 和 CLI 可以使用文字工具，但不显示同一交互界面。因此，为查看文档而切到 IDE 无法保留这一整套界面工作流。产品背景及官方版本记录见[仓库说明](https://github.com/lensback940701/word-studio-antigravity#为什么需要-word-studio)。

## 安装与开始使用

需要 **Python 3.10+**、支持 MCP Apps 的 Antigravity App。普通使用无需 Node.js，界面已预编译。

下载并完整解压[仓库安装包](https://github.com/lensback940701/word-studio-antigravity/archive/refs/heads/main.zip)，在包含 `scripts/` 与 `plugin/` 的目录运行：

- **Windows：** 双击 `安装WordStudio.bat`，或运行 `install.ps1`。
- **macOS / Linux：** 运行 `chmod +x install.sh && ./install.sh`。

安装完成后刷新 MCP 服务或重启 Antigravity，确认 `word-studio_word_studio` 就绪。完整参数及卸载方式见[安装说明](https://github.com/lensback940701/word-studio-antigravity/blob/main/安装说明.md)。仅复制本插件目录不能代替本机虚拟环境和配置步骤。

在对话中输入：

```text
在对话里预览当前打开的 Word 文档
```

```text
在右侧面板打开 Word Studio，读取当前 Word 的批注并以修订模式修改。
不要关闭 Word，改完回复批注并刷新预览。
```

## 适用范围与验证

预览呈现正文结构、批注和文字修订，不复刻完整的 Word 分页、图像、公式或复杂表格版式。实时模式限 Windows 桌面版 Word；离线模式拒绝有歧义、受保护或不能安全处理的编辑范围。实时保存由用户控制，离线修改直接写回指定 `.docx`。

Windows、macOS、Linux 的后端与协议测试、安装和卸载流程，以及前端自动化检查均已通过；桌面 Word 与实际 Antigravity 宿主的完整联动未在审查环境中运行。详见[检查报告](https://github.com/lensback940701/word-studio-antigravity/blob/main/docs/REVIEW.md)和 [GitHub Actions](https://github.com/lensback940701/word-studio-antigravity/actions)。开发命令见[仓库开发说明](https://github.com/lensback940701/word-studio-antigravity#开发与测试)。

## 隐私与许可证

插件自身没有遥测或自建上传服务。返回给 Antigravity 的文档内容、路径和批注可能进入当前对话及模型请求，取决于宿主设置。点击处理批注会提交相应内容。最近使用的文件路径保存在本机插件数据目录。

这是独立社区项目，与 Google、Microsoft 无隶属关系。原创代码采用 [MIT License](LICENSE)，预编译界面的第三方代码保留各自许可证，见 [ui/THIRD_PARTY_NOTICES.md](ui/THIRD_PARTY_NOTICES.md)。
