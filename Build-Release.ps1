[CmdletBinding()]
param([switch]$RunTests)
$ErrorActionPreference = 'Stop'
if ($env:OS -ne 'Windows_NT' -or -not [Environment]::Is64BitProcess) {
    throw '请在 Windows 64 位 PowerShell 中运行此脚本。'
}

# Build only. Never launch the installer, start Word, or modify the registry.
& (Join-Path $PSScriptRoot 'Build.ps1')
& (Join-Path $PSScriptRoot 'addin\Build.ps1')
if ($RunTests) {
    & (Join-Path $PSScriptRoot 'Build.ps1') -Tests
    & (Join-Path $PSScriptRoot 'build\ScaleTests.exe') (Join-Path $PSScriptRoot 'evidence\scale')
    if ($LASTEXITCODE -ne 0) { throw '界面和逻辑测试未通过，已停止打包。' }
}
& (Join-Path $PSScriptRoot 'Package.ps1')
