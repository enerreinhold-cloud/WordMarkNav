[CmdletBinding()]
param()
$ErrorActionPreference='Stop'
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
$ext = Find-WordMarkNavAssembly 'assembly\GAC\Extensibility\*\Extensibility.dll'
$dest=Join-Path $PSScriptRoot 'build'
[void][IO.Directory]::CreateDirectory($dest)
$argsCommon=@('/nologo','/optimize+','/deterministic','/platform:x64','/codepage:65001','/r:System.Windows.Forms.dll','/r:System.Drawing.dll',"$PSScriptRoot\Names.cs")
& $compiler @argsCommon /target:library "/link:$office" "/link:$word" "/r:$ext" "/out:$dest\WordMarkNav.Ribbon.dll" "$PSScriptRoot\Ribbon.cs"
if($LASTEXITCODE -ne 0){throw 'Ribbon build failed'}
& $compiler @argsCommon /target:winexe "/win32manifest:$PSScriptRoot\setup.manifest" "/out:$dest\WordMarkNav.Setup.exe" "$PSScriptRoot\Setup.cs"
if($LASTEXITCODE -ne 0){throw 'Setup build failed'}
