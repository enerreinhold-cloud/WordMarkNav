# Word 标注导航 · WordMarkNav

在 Word 左侧导航窗格查看高亮，按章节展开摘要，单击一条就能回到原文中对应的文字。适合在长报告、论文和审阅稿中来回查找标记。

**v2.3 · Windows x64 · 中文桌面版 Microsoft Word x64 · .NET Framework 4.8**

| 在“标题”中查看标记 | 在“标注”中逐条定位 |
|:---:|:---:|
| <img src="docs/images/headings.png" alt="Word 标题树，多色标记显示在标题旁" width="340"> | <img src="docs/images/annotations.png" alt="展开一节分别查看正文和表格中的高亮摘要" width="340"> |

截图使用仓库内的[虚构示例文档](samples/NavTrial.docx)。

## 安装与试用

1. 在项目的 **Releases** 中选择 Windows 安装版 ZIP，完整解压。也可以按下方步骤从源代码生成安装包。
2. 保存文档并退出 Word 和旧版标注导航。在解压目录中双击 `安装或卸载.exe`，选择“安装 / 修复”。安装程序与两个程序文件需放在同一目录。
3. 打开安装包内的 `示例文档.docx`，在功能区选择 **标注导航 → 打开标注**。
4. 勾选“包含小节正文”，展开“1.1.4 雨量站校核”。单击“原始记录”和“等待复查”，分别跳到正文和表格中对应高亮的起点。

安装仅对当前用户生效。卸载时退出 Word，重新运行安装程序并选择“卸载”。本版本未进行数字签名。请从可信来源获取安装文件，或自行编译。

## 使用方式

- **按章节定位**　部分标题被标记时，整行显示颜色提示。展开章节后可以分别定位同色或同文的多条摘要。
- **切换识别范围**　默认只显示标题。勾选“包含小节正文”后，正文和表格中的高亮归入最近的上级标题。示例文档分别有 6 组 7 条、7 组 9 条。
- **选择首次查找时机**　可选打开导航窗格、打开文档或手动启用。选择从之后新打开的文档开始生效。
- **局部更新**　普通的新增、改色和清除会优先检查当前及最近选区涉及的段落或表格。最小化、切换窗口和切换显示范围可复用已打开文档的结果。
- **处理无法定位的改动**　可选择提示手动刷新，或在停止编辑约 3 秒后自动重新查找。大纲重排、批量替换或暂停期间大量编辑后，可使用“立即刷新”。

Word 原生导航保留标题、页面、结果和搜索功能。“标注”页和标题颜色由辅助程序叠加显示。辅助程序随 Word 启动及退出，文档仅在本机处理。每次重新打开文件都要首次查找，届时会同时读取标题和正文的高亮，以便即时切换范围。不会在文档内插入书签或保存索引。

## 从源码构建

在 Windows 的 64 位 PowerShell 中，从仓库根目录运行。需要本机安装 Visual Studio 或 Build Tools 的 Roslyn C# 编译器、.NET Framework 4.8，以及 Office 互操作程序集。详见[构建与排错](docs/BUILD.md)。

```powershell
.\Build-Release.ps1 -RunTests
```

命令会编译辅助程序、COM 加载项和安装工具，运行离屏界面与逻辑检查，然后生成 `dist\Word标注导航_v2.3_安装版.zip`。省略 `-RunTests` 可跳过检查。构建过程不会注册加载项或启动 Word，也无需 Python。

## 代码导览

| 位置 | 职责 |
|---|---|
| [src/App.cs](src/App.cs) · [src/Core.cs](src/Core.cs) | 入口、窗口状态、选项和共享数据 |
| [src/WordReader.cs](src/WordReader.cs) | 读取 Word 高亮、按章节归类、增量核对、定位 |
| [src/Navigation.cs](src/Navigation.cs) · [src/Surface.cs](src/Surface.cs) | 原生导航定位、标题颜色、分组清单和交互 |
| [src/OfficeBridge.cs](src/OfficeBridge.cs) · [addin/Ribbon.cs](addin/Ribbon.cs) | 功能区、进程通信和辅助程序生命周期 |
| [addin/Setup.cs](addin/Setup.cs) · [addin/Names.cs](addin/Names.cs) | 当前用户的安装、卸载及 COM 注册 |
| [tests](tests/README.md) · [samples](samples) | 测试脚本、合成文档和生成器 |

## 适用范围

本版在中文 Windows 桌面 Word 上验证。只处理主文档中可归入标题的高亮，排除自动目录、页眉和页脚。字体颜色和段落底纹不算高亮。导航窗格过窄、未停靠或标题完全重复时，部分叠加标记可能无法显示。未适配 Mac、网页版、32 位 Word 或 WPS。

[完整使用说明](docs/使用说明.txt) · [开发与构建](docs/BUILD.md) · [测试说明](tests/README.md) · [更新记录](CHANGELOG.md)
