<#
  WorkBuddy/Doubao 签到工具 - 公共库
  提供：Win32 封装（找窗/置前/点击/滚轮/区域截图）、OCR（WinRT，内存流）、日志、配置、静默命令
  用法：. "$PSScriptRoot\lib\common.ps1"
#>

$ErrorActionPreference = 'Stop'

# ---------------- Win32 ----------------
if (-not ('WB' -as [type])) {
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Collections.Generic;

public class WB {
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc f, IntPtr l);
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern int GetWindowTextLength(IntPtr h);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("kernel32.dll")] public static extern uint GetCurrentThreadId();
  [DllImport("user32.dll")] public static extern bool AttachThreadInput(uint a, uint b, bool f);
  [DllImport("user32.dll")] public static extern bool BringWindowToTop(IntPtr h);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int n);
  [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr h);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);
  [DllImport("user32.dll")] public static extern bool RedrawWindow(IntPtr h, IntPtr rect, IntPtr rgn, uint flags);
  [DllImport("user32.dll")] public static extern IntPtr SendMessageTimeout(IntPtr h, uint msg, IntPtr wParam, IntPtr lParam, uint flags, uint timeout, out IntPtr result);
  [DllImport("user32.dll")] public static extern int GetWindowLong(IntPtr h, int idx);
  [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] public static extern void mouse_event(uint f, int dx, int dy, uint d, IntPtr e);
  [DllImport("user32.dll")] public static extern void keybd_event(byte vk, byte scan, uint flags, IntPtr extra);
  [DllImport("user32.dll")] public static extern IntPtr GetDC(IntPtr h);
  [DllImport("gdi32.dll")] public static extern IntPtr CreateCompatibleDC(IntPtr dc);
  [DllImport("gdi32.dll")] public static extern IntPtr CreateCompatibleBitmap(IntPtr dc, int w, int h);
  [DllImport("gdi32.dll")] public static extern IntPtr SelectObject(IntPtr dc, IntPtr o);
  [DllImport("gdi32.dll")] public static extern bool DeleteDC(IntPtr dc);
  [DllImport("gdi32.dll")] public static extern bool DeleteObject(IntPtr o);
  [DllImport("gdi32.dll")] public static extern uint GetPixel(IntPtr dc, int x, int y);
  [DllImport("gdi32.dll")] public static extern bool BitBlt(IntPtr d, int dx, int dy, int w, int h, IntPtr s, int sx, int sy, uint rop);
  [DllImport("user32.dll")] public static extern int ReleaseDC(IntPtr h, IntPtr dc);
  [DllImport("user32.dll")] public static extern int GetSystemMetrics(int n);

  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }

  public static IntPtr FindByTitle(string title) {
    IntPtr found = IntPtr.Zero;
    EnumWindows((h, l) => {
      int len = GetWindowTextLength(h);
      if (len <= 0) return true;
      var sb = new StringBuilder(len + 1);
      GetWindowText(h, sb, sb.Capacity);
      if (sb.ToString() != title) return true;
      var cb = new StringBuilder(256);
      GetClassName(h, cb, 256);
      if (cb.ToString() != "Chrome_WidgetWin_1") return true;
      found = h;
      return false;
    }, IntPtr.Zero);
    return found;
  }

  // 找窗口：标题匹配 + 尺寸达标（跳过 0x0 的占位窗口）
  public static IntPtr FindByTitleSized(string title, int minW, int minH) {
    IntPtr found = IntPtr.Zero;
    int bestArea = 0;
    EnumWindows((h, l) => {
      int len = GetWindowTextLength(h);
      if (len <= 0) return true;
      var sb = new StringBuilder(len + 1);
      GetWindowText(h, sb, sb.Capacity);
      if (sb.ToString() != title) return true;
      var cb = new StringBuilder(256);
      GetClassName(h, cb, 256);
      if (cb.ToString() != "Chrome_WidgetWin_1") return true;
      RECT r; GetWindowRect(h, out r);
      int w = r.Right - r.Left, ht = r.Bottom - r.Top;
      if (w < minW || ht < minH) return true;
      int area = w * ht;
      if (area > bestArea) { bestArea = area; found = h; }   // 取面积最大的
      return true;
    }, IntPtr.Zero);
    return found;
  }

  // 按标题包含匹配 + 尺寸达标 + 取面积最大（豆包窗口标题会随页面变化）
  public static IntPtr FindByTitleContains(string sub, int minW, int minH) {
    IntPtr found = IntPtr.Zero;
    int bestArea = 0;
    EnumWindows((h, l) => {
      int len = GetWindowTextLength(h);
      if (len <= 0) return true;
      var sb = new StringBuilder(len + 1);
      GetWindowText(h, sb, sb.Capacity);
      if (sb.ToString().IndexOf(sub, StringComparison.Ordinal) < 0) return true;
      var cb = new StringBuilder(256);
      GetClassName(h, cb, 256);
      if (cb.ToString() != "Chrome_WidgetWin_1") return true;
      if (!IsWindowVisible(h)) return true;
      RECT r; GetWindowRect(h, out r);
      int w = r.Right - r.Left, ht = r.Bottom - r.Top;
      if (w < minW || ht < minH) return true;
      int area = w * ht;
      if (area > bestArea) { bestArea = area; found = h; }
      return true;
    }, IntPtr.Zero);
    return found;
  }

  // 找悬浮球：类名 Chrome_WidgetWin_1 + 近似正方形（40~80px）+ TOPMOST + 靠屏幕右侧
  public static IntPtr FindFloatBall(int minSize, int maxSize, int rightEdgeTolerance) {
    IntPtr found = IntPtr.Zero;
    int screenW = GetSystemMetrics(0);
    EnumWindows((h, l) => {
      if (!IsWindowVisible(h)) return true;
      var cb = new StringBuilder(256);
      GetClassName(h, cb, 256);
      if (cb.ToString() != "Chrome_WidgetWin_1") return true;
      RECT r; GetWindowRect(h, out r);
      int w = r.Right - r.Left, ht = r.Bottom - r.Top;
      if (w < minSize || w > maxSize || ht < minSize || ht > maxSize) return true;
      if (Math.Abs(w - ht) > 4) return true;
      if (r.Left < screenW - rightEdgeTolerance) return true;
      int ex = GetWindowLong(h, -20);
      if ((ex & 0x8) == 0) return true;   // 必须 TOPMOST
      found = h;
      return false;
    }, IntPtr.Zero);
    return found;
  }

  public static uint PidOf(IntPtr h) {
    uint pid; GetWindowThreadProcessId(h, out pid); return pid;
  }

  public static bool ForceForeground(IntPtr h) {
    if (h == IntPtr.Zero) return false;
    if (IsIconic(h)) ShowWindow(h, 9);
    uint pid;
    IntPtr fg = GetForegroundWindow();
    uint fgThread = GetWindowThreadProcessId(fg, out pid);
    uint myThread = GetCurrentThreadId();
    uint targetThread = GetWindowThreadProcessId(h, out pid);
    bool a1 = AttachThreadInput(myThread, fgThread, true);
    bool a2 = AttachThreadInput(myThread, targetThread, true);
    BringWindowToTop(h);
    SetForegroundWindow(h);
    if (a2) AttachThreadInput(myThread, targetThread, false);
    if (a1) AttachThreadInput(myThread, fgThread, false);

    // 前台判定放宽：目标 hwnd 或同进程的任意窗口（应用可能把焦点给了子窗口/悬浮球）
    uint myPid = PidOf(h);
    for (int i = 0; i < 10; i++) {
      IntPtr fgw = GetForegroundWindow();
      if (fgw == h) return true;
      uint fgPid = PidOf(fgw);
      if (fgPid != 0 && fgPid == myPid) return true;
      if (i == 3) { BringWindowToTop(h); SetForegroundWindow(h); }
      Thread.Sleep(120);
    }
    return false;
  }

  public static void Move(int x, int y) { SetCursorPos(x, y); }

  public static void ClickAt(int x, int y) {
    SetCursorPos(x, y);
    Thread.Sleep(50);
    mouse_event(0x0002, 0, 0, 0, IntPtr.Zero);
    Thread.Sleep(50);
    mouse_event(0x0004, 0, 0, 0, IntPtr.Zero);
  }

  public static void RightClickAt(int x, int y) {
    SetCursorPos(x, y);
    Thread.Sleep(80);
    mouse_event(0x0008, 0, 0, 0, IntPtr.Zero);
    Thread.Sleep(80);
    mouse_event(0x0010, 0, 0, 0, IntPtr.Zero);
  }

  // notches > 0 向上，< 0 向下
  public static void Wheel(int notches) {
    mouse_event(0x0800, 0, 0, (uint)(notches * 120), IntPtr.Zero);
  }

  public static void Esc() {
    keybd_event(0x1B, 0, 0, IntPtr.Zero);
    Thread.Sleep(25);
    keybd_event(0x1B, 0, 2, IntPtr.Zero);
    Thread.Sleep(120);
  }

  public static IntPtr Grab(IntPtr hwnd, out int w, out int h, out IntPtr screenDc, out IntPtr bmp) {
    RECT r;
    GetWindowRect(hwnd, out r);
    w = r.Right - r.Left; h = r.Bottom - r.Top;
    screenDc = GetDC(IntPtr.Zero);
    IntPtr mem = CreateCompatibleDC(screenDc);
    bmp = CreateCompatibleBitmap(screenDc, w, h);
    SelectObject(mem, bmp);
    BitBlt(mem, 0, 0, w, h, screenDc, r.Left, r.Top, 0x00CC0020);
    return mem;
  }

  public static IntPtr GrabRect(int x, int y, int w, int h, out IntPtr screenDc, out IntPtr bmp) {
    screenDc = GetDC(IntPtr.Zero);
    IntPtr mem = CreateCompatibleDC(screenDc);
    bmp = CreateCompatibleBitmap(screenDc, w, h);
    SelectObject(mem, bmp);
    BitBlt(mem, 0, 0, w, h, screenDc, x, y, 0x00CC0020);
    return mem;
  }

  public static void ReleaseBitmap(IntPtr mem, IntPtr screenDc, IntPtr bmp) {
    DeleteObject(bmp); DeleteDC(mem); ReleaseDC(IntPtr.Zero, screenDc);
  }

  public static int R(IntPtr dc, int x, int y) { return (int)(GetPixel(dc, x, y) & 0xFF); }
  public static int G(IntPtr dc, int x, int y) { return (int)((GetPixel(dc, x, y) >> 8) & 0xFF); }
  public static int B(IntPtr dc, int x, int y) { return (int)((GetPixel(dc, x, y) >> 16) & 0xFF); }
}
'@ -ErrorAction Stop
}

[void][WB]::SetProcessDPIAware()
Add-Type -AssemblyName System.Drawing -ErrorAction SilentlyContinue

# ---------------- 日志 ----------------
$script:LogMaxBytes = 1048576
function Invoke-LogRotate {
  param([string]$Path, [long]$MaxBytes = 1048576, [int]$Keep = 3)
  try {
    if (-not (Test-Path -LiteralPath $Path)) { return }
    $len = (Get-Item -LiteralPath $Path).Length
    if ($len -lt $MaxBytes) { return }
    for ($i = $Keep - 1; $i -ge 1; $i--) {
      $src = "$Path.$i"
      if (Test-Path -LiteralPath $src) { Move-Item -LiteralPath $src -Destination "$Path.$($i + 1)" -Force }
    }
    Move-Item -LiteralPath $Path -Destination "$Path.1" -Force
  } catch { }
}

function Write-Log {
  param([string]$Message, [string]$Level = 'INFO', [string]$LogPath)
  if (-not $LogPath) { $LogPath = $script:LogFile }
  $line = "{0} [{1}] {2}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
  Invoke-LogRotate -Path $LogPath -MaxBytes $script:LogMaxBytes
  Add-Content -LiteralPath $LogPath -Value $line -Encoding UTF8
  Write-Host $line
}

# ---------------- 外部命令 ----------------
function Invoke-Capture {
  param([string]$CommandLine)
  $old = $ErrorActionPreference
  $ErrorActionPreference = 'SilentlyContinue'
  try {
    $out = & cmd.exe /c "$CommandLine 2>&1"
    return [pscustomobject]@{ Code = $LASTEXITCODE; Out = (($out | Out-String).Trim()) }
  } catch {
    return [pscustomobject]@{ Code = -1; Out = "$_" }
  } finally { $ErrorActionPreference = $old }
}

function Invoke-Quiet { param([string]$CommandLine); return (Invoke-Capture $CommandLine).Code }

# ---------------- 时间抖动 ----------------
function Wait-Jitter {
  param([string]$Time, [int]$JitterSeconds)
  if ($JitterSeconds -le 0) { return }
  try {
    $target = [datetime]::Today.Add([timespan]::Parse($Time))
    $off = Get-Random -Minimum (-1 * $JitterSeconds) -Maximum ($JitterSeconds + 1)
    $target = $target.AddSeconds($off)
    $wait = [int](($target - (Get-Date)).TotalSeconds)
    if ($wait -gt 0 -and $wait -le 240) {
      Write-Log ("随机时序：目标 {0}（偏移 {1}s），等待 {2}s" -f $target.ToString('HH:mm:ss'), $off, $wait)
      Start-Sleep -Seconds $wait
    } else {
      Write-Log ("随机时序：目标 {0}，已过时间，直接执行" -f $target.ToString('HH:mm:ss'))
    }
  } catch { Write-Log "随机时序计算失败：$_" 'WARN' }
}

# ---------------- 截图 ----------------
function Save-DebugShot {
  param([int]$X, [int]$Y, [int]$W, [int]$H, [string]$Tag, [string]$Dir)
  try {
    if (-not (Test-Path -LiteralPath $Dir)) { New-Item -ItemType Directory -Path $Dir -Force | Out-Null }
    $sd = [IntPtr]::Zero; $bm = [IntPtr]::Zero
    $mem = [WB]::GrabRect($X, $Y, $W, $H, [ref]$sd, [ref]$bm)
    $img = [System.Drawing.Image]::FromHbitmap($bm)
    $file = Join-Path $Dir ("{0}-{1}.png" -f $Tag, (Get-Date -Format 'yyyyMMdd-HHmmss'))
    $img.Save($file, [System.Drawing.Imaging.ImageFormat]::Png)
    $img.Dispose()
    [WB]::ReleaseBitmap($mem, $sd, $bm)
    # 调试截图只保留最近 30 张，避免无限堆积
    try { Get-ChildItem -LiteralPath $Dir -Filter '*.png' | Sort-Object LastWriteTime -Descending | Select-Object -Skip 30 | Remove-Item -Force } catch { }
    Write-Log "已保存截图：$file"
    return $file
  } catch { Write-Log "截图失败：$_" 'WARN'; return '' }
}

# ---------------- OCR ----------------
$script:OcrEngine = $null
$script:OcrReady = $false

function Initialize-Ocr {
  if ($script:OcrReady) { return $true }
  Add-Type -AssemblyName System.Runtime.WindowsRuntime | Out-Null
  $asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and
    $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
  })[0]
  $script:AsTaskGeneric = $asTaskGeneric
  $null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage, ContentType = WindowsRuntime]
  $null = [Windows.Storage.Streams.DataWriter, Windows.Storage, ContentType = WindowsRuntime]
  $null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
  $null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]

  $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
  if (-not $engine) {
    foreach ($l in [Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages) {
      if ($l.LanguageTag -like 'zh*') { $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($l); break }
    }
  }
  if (-not $engine) { Write-Log 'OCR 引擎创建失败' 'ERROR'; return $false }
  $script:OcrEngine = $engine
  $script:OcrReady = $true
  return $true
}

function Wait-WinRt($op, $type) {
  $asTask = $script:AsTaskGeneric.MakeGenericMethod($type)
  $netTask = $asTask.Invoke($null, @($op))
  $netTask.Wait(-1) | Out-Null
  return $netTask.Result
}

# 截取屏幕区域并 OCR，返回行对象：Text / Norm（去空格）/ 屏幕坐标
function Get-OcrRegion {
  param([int]$X, [int]$Y, [int]$Width, [int]$Height)
  if (-not (Initialize-Ocr)) { return @() }
  if ($Width -lt 20 -or $Height -lt 20) { return @() }

  $sd = [IntPtr]::Zero; $bm = [IntPtr]::Zero
  $mem = [WB]::GrabRect($X, $Y, $Width, $Height, [ref]$sd, [ref]$bm)
  $img = [System.Drawing.Image]::FromHbitmap($bm)
  $ms = New-Object System.IO.MemoryStream
  $img.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
  $img.Dispose()
  [WB]::ReleaseBitmap($mem, $sd, $bm)
  $bytes = $ms.ToArray()
  $ms.Dispose()

  try {
    $stream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
    $writer = New-Object Windows.Storage.Streams.DataWriter($stream)
    $writer.WriteBytes($bytes)
    $null = Wait-WinRt ($writer.StoreAsync()) ([uint32])
    $null = Wait-WinRt ($writer.FlushAsync()) ([bool])
    $null = $writer.DetachStream()
    $stream.Seek(0)

    $decoder = Wait-WinRt ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $sb = Wait-WinRt ($decoder.GetSoftwareBitmapAsync(
      [Windows.Graphics.Imaging.BitmapPixelFormat]::Bgra8,
      [Windows.Graphics.Imaging.BitmapAlphaMode]::Premultiplied)) ([Windows.Graphics.Imaging.SoftwareBitmap])
    $res = Wait-WinRt ($script:OcrEngine.RecognizeAsync($sb)) ([Windows.Media.Ocr.OcrResult])

    $out = @()
    foreach ($line in $res.Lines) {
      $xs = New-Object System.Collections.ArrayList
      $ys = New-Object System.Collections.ArrayList
      try {
        foreach ($word in $line.Words) {
          $r = $word.BoundingRect
          [void]$xs.Add([double]$r.X)
          [void]$xs.Add([double]($r.X + $r.Width))
          [void]$ys.Add([double]$r.Y)
          [void]$ys.Add([double]($r.Y + $r.Height))
        }
      } catch {
        $script:OcrLineErr = "$($_.Exception.Message)"
        continue
      }
      if ($xs.Count -eq 0) { continue }
      $x1 = ($xs | Measure-Object -Minimum).Minimum
      $x2 = ($xs | Measure-Object -Maximum).Maximum
      $y1 = ($ys | Measure-Object -Minimum).Minimum
      $y2 = ($ys | Measure-Object -Maximum).Maximum
      $out += [pscustomobject]@{
        Text = $line.Text
        Norm = ($line.Text -replace '\s', '')
        X1 = [int]($X + $x1); Y1 = [int]($Y + $y1)
        X2 = [int]($X + $x2); Y2 = [int]($Y + $y2)
        CX = [int]($X + ($x1 + $x2) / 2); CY = [int]($Y + ($y1 + $y2) / 2)
      }
    }
    return $out
  } catch {
    Write-Log "OCR 失败：$($_.Exception.Message) | $($_.InvocationInfo.PositionMessage)" 'WARN'
    return @()
  }
}

# 模糊匹配：按顺序包含所有关键词片段即命中
function Find-Line {
  param($Lines, [string[]]$Keywords, $Within = $null)
  foreach ($ln in $Lines) {
    if ($Within) {
      if ($ln.CX -lt $Within.X1 -or $ln.CX -gt $Within.X2 -or $ln.CY -lt $Within.Y1 -or $ln.CY -gt $Within.Y2) { continue }
    }
    $ok = $true
    foreach ($k in $Keywords) { if ($ln.Norm -notlike "*$k*") { $ok = $false; break } }
    if ($ok) { return $ln }
  }
  return $null
}

# 统计区域内蓝色按钮像素并返回质心（用于区分「立即签到」按钮 / 已签到的对勾）
function Get-BlueCentroid {
  param([int]$X, [int]$Y, [int]$Width, [int]$Height, [int]$MinCount = 40)
  if ($Width -lt 10 -or $Height -lt 10) { return $null }
  $sd = [IntPtr]::Zero; $bm = [IntPtr]::Zero
  $mem = [WB]::GrabRect($X, $Y, $Width, $Height, [ref]$sd, [ref]$bm)
  $cnt = 0; $sumX = 0; $sumY = 0
  for ($yy = 0; $yy -lt $Height; $yy += 2) {
    for ($xx = 0; $xx -lt $Width; $xx += 2) {
      $b = [WB]::B($mem, $xx, $yy); $g = [WB]::G($mem, $xx, $yy); $r = [WB]::R($mem, $xx, $yy)
      if ($b -ge 140 -and ($b - $r) -ge 40 -and ($b - $g) -ge 20) { $cnt++; $sumX += $xx; $sumY += $yy }
    }
  }
  [WB]::ReleaseBitmap($mem, $sd, $bm)
  if ($cnt -lt $MinCount) { return $null }
  return [pscustomobject]@{ Count = $cnt; CX = [int]($X + $sumX / $cnt); CY = [int]($Y + $sumY / $cnt) }
}
# ---------------- 应用定位（不写死路径） ----------------
# Test-Path 在权限受限目录会抛异常，这里统一包一层
function Test-PathSafe {
  param([string]$Path)
  if (-not $Path) { return $false }
  try { return (Test-Path -LiteralPath $Path -ErrorAction Stop) } catch { return $false }
}
# 依次尝试：运行中的进程 -> 开始菜单快捷方式 -> App Paths 注册表 -> 常见安装目录
function Resolve-ExePath {
  param(
    [Parameter(Mandatory = $true)][string]$ProcessName,
    [Parameter(Mandatory = $true)][string[]]$NameHints,
    [string[]]$ExeNames = @(),
    [string[]]$CommonDirs = @()
  )

  # 1) 正在运行的进程（最准）
  try {
    $proc = Get-Process -Name $ProcessName -ErrorAction SilentlyContinue |
      Where-Object { $_.Path } | Select-Object -First 1
    if ($proc -and (Test-PathSafe $proc.Path)) {
      return [pscustomobject]@{ Path = $proc.Path; Source = 'process' }
    }
  } catch { }

  # 2) 开始菜单快捷方式（当前用户 + 所有用户）
  $roots = @(
    (Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs'),
    (Join-Path $env:ProgramData 'Microsoft\Windows\Start Menu\Programs')
  )
  foreach ($root in $roots) {
    if (-not (Test-PathSafe $root)) { continue }
    $lnks = Get-ChildItem -LiteralPath $root -Recurse -Filter '*.lnk' -ErrorAction SilentlyContinue
    foreach ($lnk in $lnks) {
      $hit = $false
      foreach ($hint in $NameHints) { if ($lnk.BaseName -like "*$hint*") { $hit = $true; break } }
      if (-not $hit) { continue }
      try {
        $sh = New-Object -ComObject WScript.Shell
        $target = $sh.CreateShortcut($lnk.FullName).TargetPath
        if ($target -and (Test-PathSafe $target)) {
          return [pscustomobject]@{ Path = $target; Source = "shortcut:$($lnk.Name)" }
        }
      } catch { }
    }
  }

  # 3) App Paths 注册表
  foreach ($hive in @('HKLM:', 'HKCU:')) {
    foreach ($exe in $ExeNames) {
      $key = "$hive\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\$exe"
      try {
        $v = (Get-ItemProperty -Path $key -ErrorAction Stop).'(default)'
        if ($v) {
          $v = $v.Trim('"')
          if (Test-PathSafe $v) { return [pscustomobject]@{ Path = $v; Source = "registry:$exe" } }
        }
      } catch { }
    }
  }

  # 4) 常见安装目录
  foreach ($dir in $CommonDirs) {
    if (-not $dir -or -not (Test-PathSafe $dir)) { continue }
    foreach ($exe in $ExeNames) {
      $cand = Join-Path $dir $exe
      if (Test-PathSafe $cand) { return [pscustomobject]@{ Path = $cand; Source = "dir:$dir" } }
    }
  }

  return $null
}
# ---------------- 托盘图标唤醒 ----------------
# 在通知区域（含溢出区）找到名字匹配的图标并点击，用于唤醒"关闭即隐藏"的应用
function Invoke-TrayIcon {
  param([Parameter(Mandatory = $true)][string]$NamePattern)

  try {
    Add-Type -AssemblyName UIAutomationClient -ErrorAction Stop
    Add-Type -AssemblyName UIAutomationTypes -ErrorAction Stop
  } catch { Write-Log "UIAutomation 不可用：$($_.Exception.Message)" 'WARN'; return $false }

  $AE = [System.Windows.Automation.AutomationElement]
  $TS = [System.Windows.Automation.TreeScope]
  $root = $AE::RootElement

  function Find-ButtonByName($parent, [string]$pattern) {
    $cond = New-Object System.Windows.Automation.PropertyCondition(
      $AE::ControlTypeProperty, [System.Windows.Automation.ControlType]::Button)
    $btns = $parent.FindAll($TS::Descendants, $cond)
    foreach ($b in $btns) {
      try { if ($b.Current.Name -like "*$pattern*") { return $b } } catch { }
    }
    return $null
  }

  function Click-Element($el) {
    try {
      $pat = $el.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern)
      $pat.Invoke()
      return $true
    } catch { }
    try {
      $r = $el.Current.BoundingRectangle
      if ($r.Width -gt 0 -and $r.Height -gt 0) {
        [WB]::ClickAt([int]($r.X + $r.Width / 2), [int]($r.Y + $r.Height / 2))
        return $true
      }
    } catch { }
    return $false
  }

  $taskbar = $root.FindFirst($TS::Children, (New-Object System.Windows.Automation.PropertyCondition(
    $AE::ClassNameProperty, 'Shell_TrayWnd')))
  if (-not $taskbar) { Write-Log '找不到任务栏' 'WARN'; return $false }

  # 1) 可见区直接找
  $btn = Find-ButtonByName $taskbar $NamePattern
  if ($btn) {
    Write-Log ("托盘可见区找到图标：{0}" -f $btn.Current.Name)
    return (Click-Element $btn)
  }

  # 2) 展开溢出区（按钮名称随语言不同）
  $overflow = $null
  $btns = $taskbar.FindAll($TS::Descendants, (New-Object System.Windows.Automation.PropertyCondition(
    $AE::ControlTypeProperty, [System.Windows.Automation.ControlType]::Button)))
  foreach ($b in $btns) {
    try {
      $n = $b.Current.Name
      if ($n -match '隐藏|hidden|溢出|overflow') { $overflow = $b; break }
    } catch { }
  }
  if (-not $overflow) { Write-Log '没找到溢出区按钮（∧）' 'WARN'; return $false }

  Write-Log ("展开通知区域：{0}" -f $overflow.Current.Name)
  [void](Click-Element $overflow)
  Start-Sleep -Milliseconds 900

  # 3) 在溢出窗口里找（Win10: NotifyIconOverflowWindow；Win11: XAML 岛窗口）
  $cands = @()
  foreach ($child in $root.FindAll($TS::Children, [System.Windows.Automation.Condition]::TrueCondition)) {
    try {
      $cls = $child.Current.ClassName
      if ($cls -match 'Overflow|NotifyIcon|XamlIsland') { $cands += $child }
    } catch { }
  }
  foreach ($c in $cands) {
    $b2 = Find-ButtonByName $c $NamePattern
    if ($b2) {
      Write-Log ("溢出区找到图标：{0}" -f $b2.Current.Name)
      $ok = Click-Element $b2
      Start-Sleep -Milliseconds 400
      [WB]::Esc()
      return $ok
    }
  }

  Write-Log ("溢出区里也没找到名字含「{0}」的图标" -f $NamePattern) 'WARN'
  [WB]::Esc()
  return $false
}

# ---------------- 配置 ----------------
# 读取签到配置（Time / JitterSeconds）。缺失或损坏时返回默认值。
function Get-SignConfig {
  param([string]$Path, [string]$DefTime = '09:00', [int]$DefJitter = 30)
  $def = [pscustomobject]@{ Time = $DefTime; JitterSeconds = $DefJitter }
  if (-not (Test-Path -LiteralPath $Path)) { return $def }
  try {
    $j = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json
    if (-not $j.Time) { return $def }
    if ($null -eq $j.JitterSeconds) { $j.JitterSeconds = $DefJitter }
    return $j
  } catch { return $def }
}

# ---------------- 一次性重试任务 ----------------
function Register-RetryTask {
  param(
    [Parameter(Mandatory = $true)][string]$ScriptPath,
    [Parameter(Mandatory = $true)][string]$RetryTask,
    [int]$NextRetry,
    [int]$MaxRetry = 3,
    [int]$DelayMinutes = 20,
    [switch]$DryRun
  )
  if ($DryRun) { return }
  if ($NextRetry -ge $MaxRetry) { Write-Log "已达最大重试次数（$MaxRetry）" 'WARN'; return }
  $when = (Get-Date).AddMinutes($DelayMinutes)
  $tr = "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File ""$ScriptPath"" -Now -Retry $NextRetry"
  $st = $when.ToString('HH:mm')
  $attempts = @(
    "schtasks /Create /TN $RetryTask /TR ""$tr"" /SC ONCE /ST $st /SD $($when.ToString('yyyy/MM/dd')) /F",
    "schtasks /Create /TN $RetryTask /TR ""$tr"" /SC ONCE /ST $st /SD $($when.ToString('MM/dd/yyyy')) /F",
    "schtasks /Create /TN $RetryTask /TR ""$tr"" /SC ONCE /ST $st /F"
  )
  foreach ($cmd in $attempts) {
    $r = Invoke-Capture $cmd
    if ($r.Code -eq 0) { Write-Log ("已安排一次性重试：{0}（第 {1}/{2} 次）" -f $st, $NextRetry, $MaxRetry); return }
    Write-Log ("重试命令失败[{0}]：{1}" -f $r.Code, $r.Out) 'WARN'
  }
  Write-Log '安排重试失败' 'ERROR'
}
