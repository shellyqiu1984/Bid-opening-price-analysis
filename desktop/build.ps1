$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$src = Join-Path $root 'src'
$dist = Join-Path $root 'dist\国网投标价格分析系统'
$sdk = Join-Path $root 'sdk'
$repo = Split-Path -Parent $root
$versionFile = Join-Path $repo 'VERSION'
$csc = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe'
New-Item -ItemType Directory -Path $dist -Force | Out-Null

# 版本号统一从仓库根 VERSION 读取，避免 exe 一直停留在 1.0.0.0
if (-not (Test-Path -LiteralPath $versionFile)) { throw "缺少版本文件：$versionFile" }
$versionText = ((Get-Content -LiteralPath $versionFile -Raw -Encoding UTF8).Trim() -replace '^[vV]', '')
$versionParts = $versionText -split '\.'
while ($versionParts.Count -lt 4) { $versionParts += '0' }
if ($versionParts.Count -gt 4) { $versionParts = $versionParts[0..3] }
foreach ($p in $versionParts) {
  if ($p -notmatch '^\d+$') { throw "VERSION 格式不正确：$versionText" }
}
$assemblyVersion = $versionParts -join '.'
$objDir = Join-Path $root 'obj'
New-Item -ItemType Directory -Path $objDir -Force | Out-Null
$asmInfo = Get-Content -LiteralPath (Join-Path $src 'AssemblyInfo.cs') -Raw -Encoding UTF8
$asmInfo = $asmInfo -replace 'AssemblyVersion\("[^"]*"\)', "AssemblyVersion(`"$assemblyVersion`")"
$asmInfo = $asmInfo -replace 'AssemblyFileVersion\("[^"]*"\)', "AssemblyFileVersion(`"$assemblyVersion`")"
$asmInfo = $asmInfo -replace 'AssemblyInformationalVersion\("[^"]*"\)', "AssemblyInformationalVersion(`"$assemblyVersion`")"
$genAssemblyInfo = Join-Path $objDir 'AssemblyInfo.generated.cs'
Set-Content -LiteralPath $genAssemblyInfo -Value $asmInfo -Encoding UTF8

$core = Join-Path $sdk 'lib\net462\Microsoft.Web.WebView2.Core.dll'
$wf = Join-Path $sdk 'lib\net462\Microsoft.Web.WebView2.WinForms.dll'
$loader = Join-Path $sdk 'runtimes\win-x64\native\WebView2Loader.dll'

$args = @(
  '/nologo', '/target:winexe', '/platform:x64', '/codepage:65001', '/utf8output',
  "/win32icon:$src\app.ico",
  "/win32manifest:$src\app.manifest",
  "/out:$dist\国网投标价格分析系统.exe",
  '/r:System.dll', '/r:System.Core.dll', '/r:System.Drawing.dll', '/r:System.Windows.Forms.dll', '/r:System.Net.Http.dll',
  "/r:$core", "/r:$wf",
  "/resource:$src\app\batch.html,SGCC.batch.html",
  "/resource:$src\app\batch.css,SGCC.batch.css",
  "/resource:$src\app\batch.js,SGCC.batch.js",
  "/resource:$src\app\batch-engine.js,SGCC.batch-engine.js",
  "/resource:$src\app\xlsx-lite.js,SGCC.xlsx-lite.js",
  "/resource:$src\app\parse-common.js,SGCC.parse-common.js",
  "/resource:$src\app\multi.html,SGCC.multi.html",
  "/resource:$src\app\multi.css,SGCC.multi.css",
  "/resource:$src\app\multi.js,SGCC.multi.js",
  "/resource:$src\app\index.html,SGCC.index.html",
  "/resource:$src\app\win.html,SGCC.win.html",
  "/resource:$src\app\win.css,SGCC.win.css",
  "/resource:$src\app\win.js,SGCC.win.js",
  "/resource:$src\app\stat.html,SGCC.stat.html",
  "/resource:$src\app\stat.js,SGCC.stat.js",
  "/resource:$src\app\pdf-table.js,SGCC.pdf-table.js",
  "/resource:$src\app\vendor\pdf.min.js,SGCC.vendor.pdf.min.js",
  "/resource:$src\app\vendor\pdf.worker.min.js,SGCC.vendor.pdf.worker.min.js",
  "/resource:$src\app\vendor\xlsx.full.min.js,SGCC.vendor.xlsx.full.min.js",
  "$src\App.cs", $genAssemblyInfo
)
& $csc $args
if ($LASTEXITCODE -ne 0) { throw "编译失败，退出码 $LASTEXITCODE" }

Copy-Item -Path @($core, $wf, $loader) -Destination $dist -Force
Write-Host "编译完成：$dist"
Get-ChildItem $dist | Select-Object Name, Length
