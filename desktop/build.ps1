$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$src = Join-Path $root 'src'
$dist = Join-Path $root 'dist\国网投标价格分析系统'
$sdk = Join-Path $root 'sdk'

# 版本号：从 app/batch.html 页脚读取（vX.Y），自动同步到 exe 文件版本与清单
$batchHtml = Get-Content (Join-Path $src 'app\batch.html') -Raw -Encoding UTF8
$ver = '1.0'
if ($batchHtml -match 'v(\d+\.\d+)') { $ver = $Matches[1] }
$verFull = "$ver.0.0"
$asmPath = Join-Path $src 'AssemblyInfo.cs'
$asmText = @"
using System.Reflection;

[assembly: AssemblyTitle("国网投标价格分析系统")]
[assembly: AssemblyDescription("国网投标价格分析系统 · 批量开标分析")]
[assembly: AssemblyProduct("国网投标价格分析系统")]
[assembly: AssemblyCompany("")]
[assembly: AssemblyVersion("$verFull")]
[assembly: AssemblyFileVersion("$verFull")]
"@
Set-Content -Path $asmPath -Value $asmText -Encoding UTF8
$mfPath = Join-Path $src 'app.manifest'
$mfText = Get-Content $mfPath -Raw -Encoding UTF8
$mfText = [regex]::Replace($mfText, '(<assemblyIdentity[^>]*version=")[^"]+(")', '1' + $verFull + '2')
Set-Content -Path $mfPath -Value $mfText -Encoding UTF8
Write-Host "版本号：v$ver（exe 文件版本 $verFull）"
$csc = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe'
New-Item -ItemType Directory -Path $dist -Force | Out-Null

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
  "$src\App.cs", "$src\AssemblyInfo.cs"
)
& $csc $args
if ($LASTEXITCODE -ne 0) { throw "编译失败，退出码 $LASTEXITCODE" }

Copy-Item -Path @($core, $wf, $loader) -Destination $dist -Force
Write-Host "编译完成：$dist"
Get-ChildItem $dist | Select-Object Name, Length
