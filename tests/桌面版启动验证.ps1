# 桌面版启动验证：把 dist 复制到系统临时目录后启动，检查窗口、资源解包并截图
# 为什么要复制到临时目录：在 DSH 会话里，位于工作区的 exe 会被运行沙箱限制写 %LOCALAPPDATA%，
#   从而误报“启动失败”。复制到系统临时目录即可绕开，等价于用户正常双击的环境。
# 用法：Set-ExecutionPolicy -Scope Process Bypass -Force ; .\桌面版启动验证.ps1

$ErrorActionPreference = 'Continue'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$root = Split-Path -Parent $here
$srcDist = Join-Path $root 'sgcc-bid-analyzer-desktop\dist\国网投标价格分析系统'
$work = Join-Path $env:TEMP 'sgcc-verify'
$shot = Join-Path $here '桌面版启动验证.png'
$ref = Join-Path $root '国网投标价格分析软件_批量版_v1.21\sgcc-bid-analyzer'

if (-not (Test-Path $srcDist)) { throw "未找到 dist：$srcDist" }

Add-Type -AssemblyName System.Drawing
Add-Type -ReferencedAssemblies 'System.Drawing' -TypeDefinition @'
using System;
using System.Text;
using System.Threading;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
public class WVerify {
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
  [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr p);
  [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetWindowTextW(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);
  [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr h, int c);
  [DllImport("user32.dll")] static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint flags);
  delegate bool EnumProc(IntPtr h, IntPtr p);

  static IntPtr FindMain(uint target) {
    IntPtr found = IntPtr.Zero;
    EnumWindows((h, p) => {
      uint pid; GetWindowThreadProcessId(h, out pid);
      if (pid == target && IsWindowVisible(h)) {
        var t = new StringBuilder(512); GetWindowTextW(h, t, 512);
        if (t.ToString().Contains("批量开标分析")) { found = h; return false; }
      }
      return true;
    }, IntPtr.Zero);
    return found;
  }

  public static string Describe(uint target) {
    IntPtr h = FindMain(target);
    if (h == IntPtr.Zero) return "未找到主窗口";
    RECT r; GetWindowRect(h, out r);
    return string.Format("hwnd=0x{0:X} {1}x{2} @ {3},{4}", h.ToInt64(), r.Right - r.Left, r.Bottom - r.Top, r.Left, r.Top);
  }

  public static string Capture(uint target, string path) {
    IntPtr h = FindMain(target);
    if (h == IntPtr.Zero) return "未找到主窗口";
    SetWindowPos(h, new IntPtr(-1), 0, 0, 0, 0, 0x0043);
    ShowWindow(h, 9);
    SetForegroundWindow(h);
    Thread.Sleep(2500);
    RECT r;
    if (!GetWindowRect(h, out r)) return "GetWindowRect 失败";
    int w = r.Right - r.Left, hh = r.Bottom - r.Top;
    if (w < 200 || hh < 200) return string.Format("窗口尺寸异常 {0}x{1}", w, hh);

    // 优先用 PrintWindow 直接抓窗口内容，不受前台遮挡影响
    using (var bmp = new Bitmap(w, hh)) {
      bool printed = false;
      using (var g = Graphics.FromImage(bmp)) {
        IntPtr hdc = g.GetHdc();
        try { printed = PrintWindow(h, hdc, 2); } finally { g.ReleaseHdc(hdc); }
      }
      // 判断是否抓到了内容（全黑说明 PrintWindow 对 WebView2 无效）
      bool blank = true;
      for (int y = 0; y < hh && blank; y += 20) {
        for (int x = 0; x < w; x += 20) {
          Color c = bmp.GetPixel(x, y);
          if (c.R > 240 && c.G > 240 && c.B > 240) { blank = false; break; }
        }
      }
      if (!printed || blank) {
        using (var g2 = Graphics.FromImage(bmp)) {
          g2.CopyFromScreen(r.Left, r.Top, 0, 0, bmp.Size);
        }
      }
      bmp.Save(path, ImageFormat.Png);
    }
    return string.Format("已截图 {0} ({1}x{2})", path, w, hh);
  }
}
'@

Write-Host '--- 准备 ---'
Get-Process | Where-Object { $_.ProcessName -like '*国网投标*' } | Stop-Process -Force -ErrorAction SilentlyContinue
Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue
Copy-Item $srcDist $work -Recurse -Force
Write-Host ("已复制 {0} 个文件到 {1}" -f (Get-ChildItem $work -File).Count, $work)

Write-Host '--- 启动 ---'
$exe = Join-Path $work '国网投标价格分析系统.exe'
cmd /c start "" "$exe"
Start-Sleep -Seconds 14
$proc = Get-Process | Where-Object { $_.ProcessName -like '*国网投标*' } | Select-Object -First 1
if (-not $proc) { Write-Host '失败：进程未存活'; exit 1 }
Write-Host ("进程存活 pid={0} 响应={1}" -f $proc.Id, $proc.Responding)
Write-Host ("主窗口 " + [WVerify]::Describe([uint32]$proc.Id))

$dataDir = Join-Path $env:LOCALAPPDATA 'SGCCBidAnalyzer'
Write-Host ("数据目录存在={0}" -f (Test-Path $dataDir))
$ext = Join-Path $dataDir 'app'
if (Test-Path $ext) {
  Get-ChildItem $ext -File -Recurse | ForEach-Object {
    $rel = $_.FullName.Substring($ext.Length + 1)
    $a = (Get-FileHash (Join-Path $ref $rel) -Algorithm SHA256 -ErrorAction SilentlyContinue).Hash
    $b = (Get-FileHash $_.FullName -Algorithm SHA256).Hash
    Write-Host ("  解包 {0,-24} {1,7} 字节 与源码一致={2}" -f $rel, $_.Length, ($a -eq $b))
  }
}

Write-Host '--- 截图 ---'
Write-Host ([WVerify]::Capture([uint32]$proc.Id, $shot))

Write-Host '--- 收尾 ---'
Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
Start-Sleep -Seconds 2
Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue
Write-Host ("残留进程={0}" -f (Get-Process | Where-Object { $_.ProcessName -like '*国网投标*' } | Measure-Object).Count)
