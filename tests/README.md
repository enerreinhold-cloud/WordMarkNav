# 测试说明

以下命令均在仓库根目录的 64 位 PowerShell 中运行。首次构建请先查看[构建文档](../docs/BUILD.md)。

## 离屏检查

```powershell
.\Build-Release.ps1 -RunTests
```

该命令编译程序，执行 [ScaleTests.cs](ScaleTests.cs) 并打包。离屏检查覆盖 DPI、分组展开、定位回调、颜色、滚动、目录范围和重试上限。结果写到 `evidence\scale\ScaleTests.txt`。这些检查无需 Python，也不会打开 Word。

## 真实 Word 测试

建议使用专用测试账户和中文桌面版 Word x64。先保存工作并退出 Word、旧版辅助程序。测试会打开窗口、切换选区和导航窗格，部分脚本会临时移动鼠标、最小化窗口并截取测试界面。请一次只运行一个脚本，保持桌面解锁，运行期间不要操作鼠标键盘。若窗口被遮挡或导航窗格太窄，界面检查可能中断。

以下示例使用 Python 3.13 x64。Python 依赖仅供测试和生成样例。日志和截图保存在被 Git 忽略的 `evidence` 目录。每次使用新的输出子目录。

```powershell
py -3.13 -m venv .venv
$python = ".\.venv\Scripts\python.exe"
& $python -m pip install -r .\tests\requirements.txt
$exe = ".\build\Word标注导航.exe"
$out = ".\evidence\$(Get-Date -Format yyyyMMdd-HHmmss)"
```

### 独立辅助程序

先在没有启用 WordMarkNav 加载项的环境运行这些命令，防止两个辅助程序同时绘制标记。脚本会使用[虚构样例](../samples/NavTrial.docx)的临时副本或现场生成的文档。依赖固定坐标和文字位置的测试会核对样例 SHA-256。

```powershell
& $python -X utf8 .\tests\DetailSmoke.py $exe "$out\details" --extended --auto
& $python -X utf8 .\tests\FallbackLive.py $exe "$out\fallback"
& $python -X utf8 .\tests\MultipleTocs.py $exe "$out\toc"
& $python -X utf8 .\tests\LongReport.py $exe "$out\long" --local-edits
```

| 脚本 | 覆盖范围 |
|---|---|
| `DetailSmoke.py` | 标题、正文、同色同文、表格、跨段改色、撤销重做和精确跳转 |
| `FallbackLive.py` | 大选区、连续输入、未知位置提示和自动刷新 |
| `MultipleTocs.py` | 两处自动目录的排除及跳转 |
| `LongReport.py` | 临时生成 3,600 段文档，核对 XML、清单、实际光标位置、空闲光标及局部更新。只看标题预期 6 组 6 条，包含正文预期 6 组 12 条 |

[WordSmoke.py](WordSmoke.py) 是共享辅助模块。旧版的独立入口已停用，v2.3 明细测试使用 `DetailSmoke.py`。

### 可选诊断

```powershell
& $python -X utf8 .\tests\CursorProbe.py "$out\cursor" 10 off "patched=$exe"
& $python -X utf8 .\tests\EditEvents.py "$out\events"
& $python -X utf8 .\tests\RetryLimit.py "$out\retry"
```

前两条分别记录光标变化和 Word 编辑事件。最后一条需要 PowerShell 7 的 `pwsh.exe`，会在临时目录编译一份故意重复返回查找结果的程序，以验证暂停、重试与恢复，不会改动仓库源文件。

### 已安装的功能区加载项

在测试账户[安装 v2.3](../README.md) 后，勾选“包含小节正文”，将“首次查找”设为“打开导航窗格时”，“位置不明”设为“提示手动刷新”，再退出 Word。以下测试会启动独立 Word 实例。完整测试会切换当前账户的真实偏好设置，若中断请检查设置。可用 `--word` 指定本地 `WINWORD.EXE` 路径。

```powershell
& $python -X utf8 .\tests\RibbonLive.py "$out\ribbon"
& $python -X utf8 .\tests\RibbonLive.py "$out\installed" --release
```

第一条检查按钮、首次查找策略、暂停及窗口切换。第二条检查发布程序路径、表格定位、编辑更新、缓存及自动退出。可对任一测试入口使用 `--help` 查看参数。
