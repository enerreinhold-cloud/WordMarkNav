[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$version = [version]'2.3.0.0'
$folder = "Word标注导航_v$($version.ToString(2))_安装版"
$root = Join-Path $PSScriptRoot 'dist'
[void][IO.Directory]::CreateDirectory($root)
$release = Join-Path $root $folder
$package = Join-Path $root "$folder.zip"

# Never archive the workspace, diagnostic files, or an old helper copy.
$inputs = [ordered]@{
    '安装或卸载.exe'        = Join-Path $PSScriptRoot 'addin\build\WordMarkNav.Setup.exe'
    'WordMarkNav.Ribbon.dll' = Join-Path $PSScriptRoot 'addin\build\WordMarkNav.Ribbon.dll'
    'Word标注导航.exe'      = Join-Path $PSScriptRoot 'build\Word标注导航.exe'
    '示例文档.docx'         = Join-Path $PSScriptRoot 'samples\NavTrial.docx'
    '使用说明.txt'          = Join-Path $PSScriptRoot 'docs\使用说明.txt'
}
$hashes = @{}
foreach ($name in $inputs.Keys) {
    $source = $inputs[$name]
    if ($name -match '\.(exe|dll)$') {
        $assembly = [Reflection.AssemblyName]::GetAssemblyName($source)
        if ($assembly.Name -cne [IO.Path]::GetFileNameWithoutExtension($source) -or $assembly.Version -ne $version) {
            throw "请先编译正确的 $version 程序。文件为 $source"
        }
    }
    $hashes[$name] = (Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash
}
if ($hashes['示例文档.docx'] -ne 'AFD2BA5533FFF0DBEDA598F47DA52E6811949E7306624102C27D141B0C39B3C1') {
    throw '示例文档与验收样本不一致，已停止打包。'
}

function Assert-ReleaseDirectory {
    $items = @(Get-ChildItem -LiteralPath $release -Force)
    if ($items.Count -ne $inputs.Count) { throw "发布目录文件数不符，请检查 $release" }
    foreach ($item in $items) {
        if ($item.PSIsContainer -or ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) -or
            $inputs.Keys -cnotcontains $item.Name -or
            (Get-FileHash -LiteralPath $item.FullName -Algorithm SHA256).Hash -ne $hashes[$item.Name]) {
            throw "发布目录存在其他文件或旧内容，已保留原件。请检查 $($item.FullName)"
        }
    }
}

function Assert-ReleaseArchive {
    $zip = [IO.Compression.ZipFile]::Open($package, [IO.Compression.ZipArchiveMode]::Read, [Text.Encoding]::UTF8)
    try {
        if ($zip.Entries.Count -ne $inputs.Count) { throw "压缩包文件数不符，请检查 $package" }
        foreach ($name in $inputs.Keys) {
            $entry = $zip.GetEntry("$folder/$name")
            if ($null -eq $entry -or $entry.Length -ne (Get-Item -LiteralPath $inputs[$name]).Length) {
                throw "压缩包缺少文件或内容不同，请检查 $name"
            }
            $sha = [Security.Cryptography.SHA256]::Create()
            try {
                $stream = $entry.Open()
                try { $digest = [BitConverter]::ToString($sha.ComputeHash($stream)).Replace('-', '') }
                finally { $stream.Dispose() }
            } finally { $sha.Dispose() }
            if ($digest -ne $hashes[$name]) { throw "压缩包内容与源文件不一致，请检查 $name" }
        }
    } finally { $zip.Dispose() }
}

# Identical releases are reused. Validate both targets before copying and
# never replace an existing file, edited sample document, or linked folder.
foreach ($path in @($release, $package)) {
    if ((Test-Path -LiteralPath $path) -and ((Get-Item -LiteralPath $path -Force).Attributes -band [IO.FileAttributes]::ReparsePoint)) {
        throw "发布目标是链接，已停止打包。请检查 $path"
    }
}
$haveFolder = Test-Path -LiteralPath $release
$haveArchive = Test-Path -LiteralPath $package
if ($haveFolder) { Assert-ReleaseDirectory }
if ($haveArchive) { Assert-ReleaseArchive }
if (-not $haveFolder) {
    [void][IO.Directory]::CreateDirectory($release)
    foreach ($name in $inputs.Keys) {
        [IO.File]::Copy($inputs[$name], (Join-Path $release $name), $false)
    }
    Assert-ReleaseDirectory
}
if (-not $haveArchive) {
    $zip = [IO.Compression.ZipFile]::Open($package, [IO.Compression.ZipArchiveMode]::Create, [Text.Encoding]::UTF8)
    try {
        foreach ($name in $inputs.Keys) {
            [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, (Join-Path $release $name), "$folder/$name")
        }
    } finally { $zip.Dispose() }
    Assert-ReleaseArchive
}
foreach ($name in $inputs.Keys) { Write-Output "$name  $($hashes[$name])" }
Get-FileHash -LiteralPath $package -Algorithm SHA256
