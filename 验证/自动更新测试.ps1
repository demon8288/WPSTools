param([ValidatePattern('^\d+\.\d+\.\d+$')][string]$LatestVersion)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
$scratch = Join-Path ([IO.Path]::GetTempPath()) ('chage-wps-update-test-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $scratch | Out-Null
$test = Join-Path $scratch 'VerifyUpdates.exe'
$arguments = @('/nologo','/codepage:65001','/target:exe','/main:VerifyUpdates',
    '/reference:System.IO.Compression.dll','/reference:System.IO.Compression.FileSystem.dll',
    '/reference:System.Windows.Forms.dll','/reference:System.Xml.dll',
    '/reference:System.Net.Http.dll','/reference:System.Runtime.Serialization.dll',
    "/out:$test",(Join-Path $root '安装.cs'),(Join-Path $root '自动更新.cs'),(Join-Path $PSScriptRoot '自动更新测试.cs'))
& $compiler @arguments
if ($LASTEXITCODE -ne 0) { throw '自动更新测试编译失败。' }

$parameters = @((Join-Path $root '发布\查哥工具箱 WPS版安装程序.exe'))
if ($LatestVersion) {
    $parameters += @($LatestVersion, (Join-Path $scratch "WPSTools-v$LatestVersion.exe"))
}
& $test @parameters
if ($LASTEXITCODE -ne 0) { throw '自动更新测试未通过。' }
