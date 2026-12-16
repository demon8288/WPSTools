$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$addon = Join-Path $root '加载项'
$manifest = Get-Content -LiteralPath (Join-Path $addon 'package.json') -Raw | ConvertFrom-Json
$ribbon = [xml](Get-Content -LiteralPath (Join-Path $addon 'ribbon.xml') -Encoding UTF8 -Raw)
$updateButton = $ribbon.SelectSingleNode("//*[@id='checkUpdates']")
if ($updateButton.label -ne ('检查更新 v' + $manifest.version) -or
    !(Select-String -LiteralPath (Join-Path $addon 'updates.js') -SimpleMatch ('const chageWpsVersion = "' + $manifest.version + '";') -Quiet)) {
    throw '功能区版本号与加载项版本不一致。'
}
$release = Join-Path $root '发布'
$scratch = Join-Path ([IO.Path]::GetTempPath()) ('chage-wps-build-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $scratch | Out-Null
$archive = Join-Path $scratch 'ChageWpsToolbox.zip'
Add-Type -AssemblyName System.IO.Compression.FileSystem
[IO.Compression.ZipFile]::CreateFromDirectory($addon, $archive)

$framework = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319'
$compiler = Join-Path $framework 'csc.exe'
if (!(Test-Path -LiteralPath $compiler)) { throw '未找到 .NET Framework 4.x C# 编译器。' }
if (-not (Select-String -LiteralPath (Join-Path $root '安装.cs') -SimpleMatch ('AssemblyVersion("' + $manifest.version + '.0")') -Quiet)) {
    throw '请同步更新加载项和安装程序版本。'
}
$output = Join-Path $release '查哥工具箱 WPS版安装程序.exe'
$arguments = @('/nologo','/codepage:65001','/target:winexe','/optimize+','/platform:anycpu',
    '/reference:System.IO.Compression.dll','/reference:System.IO.Compression.FileSystem.dll',
    '/reference:System.Windows.Forms.dll','/reference:System.Xml.dll',
    '/reference:System.Net.Http.dll','/reference:System.Runtime.Serialization.dll',
    "/resource:$archive,ChageWpsToolbox.zip","/out:$output",(Join-Path $root '安装.cs'),(Join-Path $root '自动更新.cs'))
& $compiler @arguments
if ($LASTEXITCODE -ne 0) { throw '安装程序编译失败。' }
Get-Item -LiteralPath $output
