# 构建与排错

## 构建环境

- 64 位 Windows 和 64 位 PowerShell。本仓库的打包验证使用 PowerShell 7。
- Visual Studio 或 Visual Studio Build Tools，包含 .NET 桌面开发所需的 Roslyn 编译器。脚本先检查 `WORDMARKNAV_CSC`，再尝试 `vswhere.exe` 与默认安装目录。
- .NET Framework 4.8。本项目使用 WinForms、GDI+、WPF 的 UI Automation 程序集及 Windows API。
- Microsoft Office 互操作程序集。脚本从 Windows 全局程序集缓存中查找 `Microsoft.Office.Interop.Word.dll` 与 `office.dll` 的 15.x 版本，以及 `Extensibility.dll`。这些组件没有随仓库分发。

不要把日常使用的文档放入源码目录。编译与打包无需退出 Word。运行安装工具前请先退出 Word 和旧版标注导航。

## 一次完成构建、测试和打包

从仓库根目录运行以下命令。

```powershell
.\Build-Release.ps1 -RunTests
```

对应的分步命令如下，按需选用。

| 命令 | 生成内容 |
|---|---|
| `.\Build.ps1` | `build\Word标注导航.exe` 和脚本绘制的程序图标 |
| `.\addin\Build.ps1` | `addin\build\WordMarkNav.Ribbon.dll`、`addin\build\WordMarkNav.Setup.exe` |
| `.\Build.ps1 -Tests` | `build\ScaleTests.exe` |
| `.\build\ScaleTests.exe .\evidence\scale` | 离屏 WinForms 界面和逻辑检查结果 |
| `.\Package.ps1` | `dist\Word标注导航_v2.3_安装版\` 与同名 ZIP |

安装目录内应有五个文件。打包脚本会检查程序集名称与版本、示例文档的 SHA-256，以及解压前后每个文件的内容。发布目录或 ZIP 已存在且内容一致时会复用它们。若内容不同，脚本会停止并保留已有文件，请先把之前的发布文件移至其他目录。

[真实 Word 测试](../tests/README.md)需要独立的 Windows 桌面会话及 Python 依赖，未包含在上述一键命令内。

## 程序之间如何配合

1. Word 加载 `WordMarkNav.Ribbon.dll`，由 `Ribbon.cs` 定义功能区并启动辅助程序。
2. 功能区与辅助程序使用当前会话的命名管道传递命令、窗口标识和选项状态。Word 文档正文由辅助程序通过本机 Word 互操作接口读取。
3. `WordReader.cs` 在独立 STA 线程维护文档会话。首次读取按高亮范围建立索引，后续利用选区、编辑提示和活动范围核对变化。
4. `Navigation.cs` 读取导航控件的位置，`Surface.cs` 在原生窗格上绘制颜色和可展开的标注列表。定位前会复核摘要对应的范围、文字与颜色。

安装器面向当前 Windows 用户。安装文件在 `%LOCALAPPDATA%\WordMarkNav\2.3`，设置文件在上级目录。Word 加载项注册名为 `WordMarkNav.Ribbon23`。需要卸载时请使用同一个安装器，程序会保留个人设置。

## 常见问题

**找不到编译器**　确认安装了 .NET 桌面生成工具。非默认安装路径可在当前 PowerShell 会话将 `$env:WORDMARKNAV_CSC` 设为实际的 Roslyn `csc.exe` 完整路径。

**提示缺少互操作程序集**　根据报错检查本机的 Office 编程支持组件和 Visual Studio Office 开发组件。仅安装现代 .NET SDK 无法满足此处的全部构建依赖。

**打开 Word 后看不到标注**　先确认已从完整的安装版目录运行安装程序。仅在本机生成源码构建产物不会进行注册。确认旧版程序已经退出，打开 Word 的“视图 → 导航窗格”，将窗格停靠并适当拉宽。

**生成的示例文档校验失败**　请恢复仓库自带的 `samples/NavTrial.docx`。生成器用于复现样例内容，重新写入 DOCX 的 ZIP 时间戳可能不同。请在独立临时目录中运行 `create_sample.py`，避免替换正式样例。
