# 浏览器冒烟测试：不依赖 Node，用本机 Edge 无头模式跑断言
#   .\run-smoke.ps1                  -> engine-smoke.html（计算引擎 + Excel 读写，70 项）
#   .\run-smoke.ps1 -Page ui-smoke.html  -> 界面级测试（真实点击 6 种方法并计算）
# 首次运行可能需要：
#   Set-ExecutionPolicy -Scope Process Bypass -Force

param(
  [string]$Page = 'engine-smoke.html',
  [int]$Budget = 25000
)

$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$page = Join-Path $here $Page
$out  = Join-Path $here 'last-run.html'

$edge = @(
  'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe',
  'C:\Program Files\Microsoft\Edge\Application\msedge.exe'
) | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $edge) { throw '未找到 Microsoft Edge' }
if (-not (Test-Path $page)) { throw "缺少测试页：$page" }

$url = 'file:///' + ($page -replace '\\', '/')
Remove-Item (Join-Path $here 'edge-profile') -Recurse -Force -ErrorAction SilentlyContinue
$p = Start-Process -FilePath $edge -ArgumentList @(
  '--headless=new', '--disable-gpu', '--no-first-run', '--no-default-browser-check',
  '--allow-file-access-from-files', '--disable-application-cache', '--disk-cache-size=1', "--user-data-dir=$(Join-Path $here 'edge-profile')",
  "--virtual-time-budget=$Budget", '--dump-dom', $url
) -RedirectStandardOutput $out -RedirectStandardError "$out.err" -PassThru -Wait

$dom = Get-Content $out -Raw -Encoding UTF8
$pre = [regex]::Match($dom, '(?s)<pre id="out">(.*?)</pre>')
if (-not $pre.Success) { throw '未取到测试输出，请查看 last-run.html' }
$text = $pre.Groups[1].Value -replace '&lt;', '<' -replace '&gt;', '>' -replace '&quot;', '"' -replace '&amp;', '&'
$text -split "`n" | ForEach-Object { $_ }
if ($text -notmatch '(SMOKE|UI|NODE|MULTI|REAL|PERFILE|BIG|BEXPORT|RWATCH|WEB|WIN|STAT|PARSE|PCT):PASS') { exit 1 }
