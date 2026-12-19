[CmdletBinding()]
param([switch]$Tests)
$ErrorActionPreference = 'Stop'
# Keep the build local. Use the installed Roslyn compiler, Word interop assemblies and .NET Framework.
$compiler = $env:WORDMARKNAV_CSC
if (-not $compiler) {
    $vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
    if (Test-Path -LiteralPath $vswhere -PathType Leaf) {
        $compiler = & $vswhere -latest -products '*' -find 'MSBuild\**\Bin\Roslyn\csc.exe' | Select-Object -First 1
    }
    if (-not $compiler) {
        $compiler = @($env:ProgramFiles, ${env:ProgramFiles(x86)}) |
            ForEach-Object { Get-Item (Join-Path $_ 'Microsoft Visual Studio\*\*\MSBuild\*\Bin\Roslyn\csc.exe') -ErrorAction SilentlyContinue } |
            Select-Object -First 1 -ExpandProperty FullName
    }
}
if (-not $compiler -or -not (Test-Path -LiteralPath $compiler -PathType Leaf)) {
    throw '未找到 Roslyn csc.exe。请安装 Visual Studio 的 .NET 桌面生成工具，或将 WORDMARKNAV_CSC 指向 csc.exe。'
}
function Find-WordMarkNavAssembly([string]$pattern) {
    $assembly = Get-Item -Path (Join-Path $env:WINDIR $pattern) -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $assembly) { throw "缺少 Office 互操作程序集。请检查本机安装，期望位置为 %WINDIR%\$pattern" }
    return $assembly.FullName
}
$word = Find-WordMarkNavAssembly 'assembly\GAC_MSIL\Microsoft.Office.Interop.Word\15.*\Microsoft.Office.Interop.Word.dll'
$office = Find-WordMarkNavAssembly 'assembly\GAC_MSIL\office\15.*\office.dll'
$wpf="$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\WPF"
$build=Join-Path $PSScriptRoot 'build'
[void][IO.Directory]::CreateDirectory($build)
$icon=Join-Path $build 'nav.ico'
Add-Type -AssemblyName System.Drawing
$frames=@(16,20,24,32,40,48,64,128,256)
$writer=[IO.BinaryWriter]::new([IO.File]::Create($icon))
try {
    $writer.Write([int]65536)
    $writer.Write([uint16]$frames.Count)
    $offset=6+16*$frames.Count
    foreach($n in $frames) {
        $bmp=[Drawing.Bitmap]::new($n,$n)
        # Preserve the v2.3 icon metadata even when built on a different display.
        $bmp.SetResolution(144,144)
        $g=[Drawing.Graphics]::FromImage($bmp)
        $mem=[IO.MemoryStream]::new()
        $shape=[Drawing.Drawing2D.GraphicsPath]::new()
        $ink=[Drawing.SolidBrush]::new([Drawing.Color]::FromArgb(20,78,164))
        $gold=[Drawing.SolidBrush]::new([Drawing.Color]::FromArgb(255,211,63))
        try {
            $g.SmoothingMode='AntiAlias'
            $g.ScaleTransform(($n/64.0),($n/64.0))
            $shape.AddArc(2,2,24,24,180,90)
            $shape.AddArc(38,2,24,24,270,90)
            $shape.AddArc(38,38,24,24,0,90)
            $shape.AddArc(2,38,24,24,90,90)
            $shape.CloseFigure()
            $g.FillPath($ink,$shape)
            $g.FillRectangle([Drawing.Brushes]::White,12,14,32,6)
            $g.FillRectangle($gold,17,26,38,12)
            $g.FillRectangle([Drawing.Brushes]::White,12,44,36,6)
            $bmp.Save($mem,[Drawing.Imaging.ImageFormat]::Png)
            $writer.Write([byte]($n%256))
            $writer.Write([byte]($n%256))
            $writer.Write([uint16]0)
            $writer.Write([uint16]1)
            $writer.Write([uint16]32)
            $writer.Write([int]$mem.Length)
            $writer.Write([int]$offset)
            $pos=$writer.BaseStream.Position
            $writer.BaseStream.Position=$offset
            $writer.Write($mem.ToArray())
            $offset=$writer.BaseStream.Position
            $writer.BaseStream.Position=$pos
        } finally {
            $gold.Dispose(); $ink.Dispose(); $shape.Dispose(); $mem.Dispose(); $g.Dispose(); $bmp.Dispose()
        }
    }
} finally { $writer.Dispose() }
$arguments=@('/nologo','/optimize+','/deterministic','/platform:x64','/codepage:65001',"/link:$word","/link:$office",'/r:System.Windows.Forms.dll','/r:System.Drawing.dll',"/r:$wpf\WindowsBase.dll","/r:$wpf\UIAutomationClient.dll","/r:$wpf\UIAutomationTypes.dll","/win32manifest:$PSScriptRoot\src\app.manifest","/win32icon:$icon")
$sources=@('Core.cs','App.cs','Navigation.cs','Surface.cs','WordReader.cs','OfficeBridge.cs') | ForEach-Object { Join-Path $PSScriptRoot "src\$_" }
if($Tests){
    & $compiler @arguments /target:exe /main:ScaleTests "/out:$build\ScaleTests.exe" @sources "$PSScriptRoot\tests\ScaleTests.cs"
} else {
    & $compiler @arguments /target:winexe "/out:$build\Word标注导航.exe" @sources
}
if ($LASTEXITCODE -ne 0) { throw 'Compilation failed.' }
