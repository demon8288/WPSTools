param(
    [Parameter(Mandatory, ParameterSetName='Register')][string]$OutputDirectory,
    [Parameter(ParameterSetName='Register')][switch]$SheetEdits,
    [Parameter(Mandatory, ParameterSetName='Remove')][switch]$RemoveRegistration
)

$ErrorActionPreference = 'Stop'
$id = 'ChageWpsToolboxVerification'
$profile = Join-Path $env:APPDATA 'kingsoft\wps\jsaddons'
$settings = Join-Path $profile 'publish.xml'
$doc = New-Object Xml.XmlDocument
$doc.PreserveWhitespace = $true
if (Test-Path -LiteralPath $settings) { $doc.Load($settings) }
else { $doc.LoadXml('<jsplugins/>') }
$existing = $doc.SelectNodes("/jsplugins/jsplugin[@name='$id']")
foreach ($old in $existing) { [void]$old.ParentNode.RemoveChild($old) }
if ($RemoveRegistration) {
    if (Test-Path -LiteralPath $settings) { $doc.Save($settings) }
    return
}

$output = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $output) { throw '请指定一个新的验收目录。' }
$version = if ($SheetEdits) { '1.6.0' } else { '1.0.0' }
$packageName = $id + '_' + $version
$package = Join-Path $profile $packageName
New-Item -ItemType Directory -Path $output,$package -Force | Out-Null
if ($SheetEdits) {
    $scripts = @('table.js', 'operations.js', 'jszip.min.js', 'splitLines.js', 'removeHyperlinks.js', 'unprotect.js')
    $suite = '工作表编辑.js'
    $report = '工作表编辑验收.json'
    $run = 'verifyChageEdits'
} else {
    $scripts = @('table.js', 'operations.js', 'navigation.js', 'batch.js')
    $suite = '验收.js'
    $report = '验收结果.xlsx'
    $run = 'verifyChageToolbox'
    $listing = Join-Path $output '文件名验收'
    New-Item -ItemType Directory -Path $listing,(Join-Path $listing '子目录.txt') | Out-Null
    $sampleFiles = @('月报.xlsx', '备份.tar.gz', '说明', '.配置', '隐藏文件.txt')
    foreach ($name in $sampleFiles) {
        Set-Content -LiteralPath (Join-Path $listing $name) -Value '验收样例' -Encoding utf8
    }
    Set-Content -LiteralPath (Join-Path $listing '子目录.txt\内部文件.txt') -Value '内部文件' -Encoding utf8
    $hidden = Get-Item -LiteralPath (Join-Path $listing '隐藏文件.txt')
    $hidden.Attributes = $hidden.Attributes -bor [IO.FileAttributes]::Hidden
}

$addon = Join-Path (Split-Path $PSScriptRoot) '加载项'
foreach ($script in $scripts) {
    Copy-Item -LiteralPath (Join-Path $addon $script) -Destination $package
}
Copy-Item -LiteralPath (Join-Path $PSScriptRoot $suite) -Destination (Join-Path $package 'verify.js')
$encoded = ConvertTo-Json -InputObject $output -Compress
@"
function ChageVerifyOnLoad() {
    if (window.chageVerificationRunning) return true;
    window.chageVerificationRunning = true;
    setTimeout(() => {
        const output = $encoded;
        if (!Application.FileSystem.Exists(output + "\\$report")) {
            ${run}(Application, output);
        }
    }, 800);
    return true;
}
"@ | Set-Content -LiteralPath (Join-Path $package 'main.js') -Encoding utf8
$includes = ($scripts | ForEach-Object { '<script src="' + $_ + '"></script>' }) -join ''
@"
<!doctype html><html><head><meta charset="utf-8"></head><body>
$includes
<script src="verify.js"></script><script src="main.js"></script>
</body></html>
"@ | Set-Content -LiteralPath (Join-Path $package 'index.html') -Encoding utf8
@'
<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui" onLoad="ChageVerifyOnLoad">
    <ribbon><tabs><tab id="chageVerification" label="查哥工具箱验收">
        <group id="chageVerificationGroup" label="验收">
            <button id="chageVerify" label="运行验收" onAction="ChageVerifyOnLoad"/>
        </group>
    </tab></tabs></ribbon>
</customUI>
'@ | Set-Content -LiteralPath (Join-Path $package 'ribbon.xml') -Encoding utf8

$entry = $doc.CreateElement('jsplugin')
foreach ($pair in @{name=$id;type='et';url=$packageName;enable='true';version=$version;install='null';customDomain=''}.GetEnumerator()) {
    $entry.SetAttribute($pair.Key,$pair.Value)
}
[void]$doc.DocumentElement.AppendChild($entry)
$doc.Save($settings)
Write-Output "重新打开 WPS 表格后，验收报告将写入 $output"
