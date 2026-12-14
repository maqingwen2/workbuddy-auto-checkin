<#
  WorkBuddy 每日签到 - 本地自动化脚本（v7 流程修正版）
  流程（按用户实际界面行为）：
    * 签到页不是默认存在的轮播页，必须先「名称区域 -> Buddy加油站」才会出现
    * 因此：点名称区域 -> 点 Buddy加油站 -> 立刻点签到按钮（不再点轮播圆点）
    * 复验：点名称区域 -> 点 Buddy加油站 -> 看按钮是否已变成「今日已领取」
  其它：随机时序 ±N 秒、失败自动重试（+20 分钟，最多 3 次）、失败自动截图
  用法：
    powershell -NoProfile -ExecutionPolicy Bypass -File workbuddy-checkin.ps1 [-DryRun] [-Force] [-Now] [-Retry N]
  退出码：0 成功/已领取  1 启动失败  3 无法置前  4 识别失败  5 领取失败
#>
[CmdletBinding()]
param([switch]$DryRun, [switch]$Force, [switch]$Now, [int]$Retry = 0)

$ErrorActionPreference = 'Stop'
$ScriptDir  = Split-Path -Parent $MyInvocation.MyCommand.Path   # app\
$RootDir    = Split-Path -Parent $ScriptDir                     # 安装根目录
$DataDir    = Join-Path $RootDir 'data'
$LogFile    = Join-Path $DataDir 'checkin.log'
$ConfigFile = Join-Path $ScriptDir 'config.json'
$script:ExePath = $null   # 运行时动态定位，不写死
$RetryTask  = 'WorkBuddyRetry'
$MaxRetry   = 3
if (-not (Test-Path -LiteralPath $DataDir)) { New-Item -ItemType Directory -Path $DataDir -Force | Out-Null }

function Get-Config {
  $def = [pscustomobject]@{ Time = '09:00'; JitterSeconds = 30 }
  if (-not (Test-Path -LiteralPath $ConfigFile)) { return $def }
  try {
    $j = Get-Content -LiteralPath $ConfigFile -Raw -Encoding UTF8 | ConvertFrom-Json
    if (-not $j.Time) { return $def }
    if ($null -eq $j.JitterSeconds) { $j.JitterSeconds = 30 }
    return $j
  } catch { return $def }
}

function Write-Log {
  param([string]$Message, [string]$Level = 'INFO')
  $line = "{0} [{1}] {2}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
  Add-Content -LiteralPath $LogFile -Value $line -Encoding UTF8
  Write-Host $line
}

Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

public class WB {
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc f, IntPtr l);
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern int GetWindowTextLength(IntPtr h);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);
  [DllImport("user32.dll")] public static extern bool RedrawWindow(IntPtr h, IntPtr rect, IntPtr rgn, uint flags);
  [DllImport("user32.dll")] public static extern IntPtr SendMessageTimeout(IntPtr h, uint msg, IntPtr wParam, IntPtr lParam, uint flags, uint timeout, out IntPtr result);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("kernel32.dll")] public static extern uint GetCurrentThreadId();
  [DllImport("user32.dll")] public static extern bool AttachThreadInput(uint a, uint b, bool f);
  [DllImport("user32.dll")] public static extern bool BringWindowToTop(IntPtr h);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int n);
  [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr h);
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

  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }

  public static IntPtr FindWindow(string title) {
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

  // 可见主窗口：标题包含 sub + Chromium 窗口 + 可见 + 尺寸达标，取面积最大
  public static IntPtr FindMainWindow(string sub, int minW, int minH) {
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

    // 判定放宽：目标窗口或同进程任意窗口在前台都算成功（应用可能把焦点给了子窗口）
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

  public static void Move(int x, int y) {
    SetCursorPos(x, y);
  }

  public static void ClickAt(int x, int y) {
    SetCursorPos(x, y);
    Thread.Sleep(50);
    mouse_event(0x0002, 0, 0, 0, IntPtr.Zero);
    Thread.Sleep(50);
    mouse_event(0x0004, 0, 0, 0, IntPtr.Zero);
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

[void][WB]::SetProcessDPIAware()

function Invoke-Capture {
  param([string]$CommandLine)
  $old = $ErrorActionPreference
  $ErrorActionPreference = 'SilentlyContinue'
  try {
    $out = & cmd.exe /c "$CommandLine 2>&1"
    return @{ Code = $LASTEXITCODE; Out = (($out | Out-String).Trim()) }
  } catch { return @{ Code = -1; Out = "$_" } } finally { $ErrorActionPreference = $old }
}

function Invoke-Quiet { param([string]$CommandLine); return (Invoke-Capture $CommandLine).Code }

$script:Hwnd = [IntPtr]::Zero

function Get-AppWindow { [WB]::FindMainWindow('WorkBuddy', 600, 400) }

# 取一个"当前有效"的窗口句柄：应用唤醒时会重建窗口，旧句柄会变成 0 尺寸
function Get-LiveHwnd {
  $h = $script:Hwnd
  if ($h -ne [IntPtr]::Zero -and [WB]::IsWindow($h) -and [WB]::IsWindowVisible($h)) {
    $r = Get-Rect $h
    if (($r.Right - $r.Left) -ge 600 -and ($r.Bottom - $r.Top) -ge 400) { return $h }
  }
  $new = Get-AppWindow
  if ($new -ne [IntPtr]::Zero) {
    if ($h -ne $new) { Write-Log ("窗口句柄更新：{0} -> {1}" -f $h, $new) }
    $script:Hwnd = $new
    return $new
  }
  return [IntPtr]::Zero
}

# 窗口是否"无响应"（不处理消息）
function Test-Hung($hwnd) {
  try {
    $out = [IntPtr]::Zero
    $r = [WB]::SendMessageTimeout($hwnd, 0, [IntPtr]::Zero, [IntPtr]::Zero, 2, 1000, [ref]$out)  # SMTO_ABORTIFHUNG
    return ($r -eq [IntPtr]::Zero)
  } catch { return $false }
}

# 画面是否已渲染：抽样卡片区域，颜色种类太少视为空白/未渲染
function Test-Rendered($hwnd) {
  $rect = Get-Rect $hwnd
  $h = $rect.Bottom - $rect.Top
  $x0 = $rect.Left + 10; $y0 = $rect.Top + [int]($h - 278)
  $w = 290; $ht = [int]($h - 60) - [int]($h - 278)
  if ($w -lt 50 -or $ht -lt 50) { return $false }
  $sd = [IntPtr]::Zero; $bm = [IntPtr]::Zero
  $mem = [WB]::GrabRect($x0, $y0, $w, $ht, [ref]$sd, [ref]$bm)
  $colors = @{}
  for ($y = 0; $y -lt $ht; $y += 12) {
    for ($x = 0; $x -lt $w; $x += 12) {
      $c = "{0},{1},{2}" -f [WB]::R($mem, $x, $y), [WB]::G($mem, $x, $y), [WB]::B($mem, $x, $y)
      if (-not $colors.ContainsKey($c)) { $colors[$c] = 1 }
      if ($colors.Count -ge 8) { [WB]::ReleaseBitmap($mem, $sd, $bm); return $true }
    }
  }
  $n = $colors.Count
  [WB]::ReleaseBitmap($mem, $sd, $bm)
  return ($n -ge 8)
}

# 等窗口"既可见、又响应、又有画面"
function Wait-WindowReady($hwnd, [int]$TimeoutSec = 12) {
  $deadline = (Get-Date).AddSeconds($TimeoutSec)
  while ((Get-Date) -lt $deadline) {
    Start-Sleep -Milliseconds 700
    if (-not [WB]::IsWindowVisible($hwnd)) { continue }
    if (Test-Hung $hwnd) { Write-Log '窗口可见但无响应，继续等待…' 'WARN'; continue }
    if (Test-Rendered $hwnd) { return $true }
  }
  return $false
}

# 空白窗口急救：最小化再还原，强制 Chromium 重绘
function Invoke-RepaintNudge($hwnd) {
  # 注意：不要用"最小化+还原"——还原失败会把窗口留在 -32000 最小化位置，导致后续坐标全错
  Write-Log '画面疑似未渲染，尝试强制重绘（不改变窗口状态）'
  try {
    # RDW_INVALIDATE 0x1 | RDW_ALLCHILDREN 0x80 | RDW_UPDATENOW 0x100 | RDW_FRAME 0x400
    [void][WB]::RedrawWindow($hwnd, [IntPtr]::Zero, [IntPtr]::Zero, 0x581)
    # SWP_NOSIZE 0x1 | SWP_NOMOVE 0x2 | SWP_NOZORDER 0x4 | SWP_FRAMECHANGED 0x20
    [void][WB]::SetWindowPos($hwnd, [IntPtr]::Zero, 0, 0, 0, 0, 0x27)
    Start-Sleep -Milliseconds 500
    [void][WB]::ForceForeground($hwnd)
  } catch { }
}

# 动态定位 WorkBuddy 可执行文件：常见安装目录 -> 运行中进程 -> 开始菜单快捷方式 -> App Paths
function Get-WbExe {
  if ($script:ExePath) { return $script:ExePath }

  $cands = @(
    (Join-Path $env:LOCALAPPDATA 'Programs\WorkBuddy\WorkBuddy.exe'),
    (Join-Path $env:LOCALAPPDATA 'WorkBuddy\WorkBuddy.exe'),
    (Join-Path $env:ProgramFiles 'WorkBuddy\WorkBuddy.exe')
  )
  foreach ($c in $cands) {
    try { if ($c -and (Test-Path -LiteralPath $c -ErrorAction Stop)) { $script:ExePath = $c; return $c } } catch { }
  }

  try {
    $proc = Get-Process -Name 'WorkBuddy' -ErrorAction SilentlyContinue | Where-Object { $_.Path } | Select-Object -First 1
    if ($proc) { $script:ExePath = $proc.Path; Write-Log ("定位到 WorkBuddy：{0}（运行中进程）" -f $proc.Path); return $script:ExePath }
  } catch { }

  foreach ($root in @((Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs'),
                      (Join-Path $env:ProgramData 'Microsoft\Windows\Start Menu\Programs'))) {
    try { if (-not (Test-Path -LiteralPath $root)) { continue } } catch { continue }
    foreach ($lnk in (Get-ChildItem -LiteralPath $root -Recurse -Filter '*.lnk' -ErrorAction SilentlyContinue | Where-Object { $_.BaseName -like '*WorkBuddy*' })) {
      try {
        $sh = New-Object -ComObject WScript.Shell
        $tgt = $sh.CreateShortcut($lnk.FullName).TargetPath
        if ($tgt -and (Test-Path -LiteralPath $tgt -ErrorAction SilentlyContinue)) {
          $script:ExePath = $tgt
          Write-Log ("定位到 WorkBuddy：{0}（快捷方式）" -f $tgt)
          return $script:ExePath
        }
      } catch { }
    }
  }

  Write-Log '未能定位 WorkBuddy 可执行文件' 'WARN'
  return $null
}

# 点击托盘图标唤醒（含溢出区）
function Invoke-TrayIcon {
  param([string]$NamePattern)
  try {
    Add-Type -AssemblyName UIAutomationClient -ErrorAction Stop
    Add-Type -AssemblyName UIAutomationTypes -ErrorAction Stop
  } catch { Write-Log "UIAutomation 不可用：$($_.Exception.Message)" 'WARN'; return $false }

  $AE = [System.Windows.Automation.AutomationElement]
  $TS = [System.Windows.Automation.TreeScope]
  $root = $AE::RootElement

  function Find-Btn($parent, [string]$pattern) {
    $cond = New-Object System.Windows.Automation.PropertyCondition($AE::ControlTypeProperty, [System.Windows.Automation.ControlType]::Button)
    foreach ($b in $parent.FindAll($TS::Descendants, $cond)) {
      try { if ($b.Current.Name -like "*$pattern*") { return $b } } catch { }
    }
    return $null
  }
  function Do-Click($el) {
    try { $el.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke(); return $true } catch { }
    try {
      $r = $el.Current.BoundingRectangle
      if ($r.Width -gt 0) { [WB]::ClickAt([int]($r.X + $r.Width / 2), [int]($r.Y + $r.Height / 2)); return $true }
    } catch { }
    return $false
  }

  $taskbar = $root.FindFirst($TS::Children, (New-Object System.Windows.Automation.PropertyCondition($AE::ClassNameProperty, 'Shell_TrayWnd')))
  if (-not $taskbar) { Write-Log '找不到任务栏' 'WARN'; return $false }

  $btn = Find-Btn $taskbar $NamePattern
  if ($btn) {
    Write-Log ("托盘可见区图标：{0}" -f $btn.Current.Name)
    return (Do-Click $btn)
  }

  $overflow = $null
  $cond = New-Object System.Windows.Automation.PropertyCondition($AE::ControlTypeProperty, [System.Windows.Automation.ControlType]::Button)
  foreach ($b in $taskbar.FindAll($TS::Descendants, $cond)) {
    try { if ($b.Current.Name -match '隐藏|hidden|溢出|overflow') { $overflow = $b; break } } catch { }
  }
  if (-not $overflow) { Write-Log '没找到展开按钮（∧）' 'WARN'; return $false }

  Write-Log ("展开通知区域：{0}" -f $overflow.Current.Name)
  [void](Do-Click $overflow)
  Start-Sleep -Milliseconds 900

  foreach ($child in $root.FindAll($TS::Children, [System.Windows.Automation.Condition]::TrueCondition)) {
    try {
      if ($child.Current.ClassName -match 'Overflow|NotifyIcon|XamlIsland') {
        $b2 = Find-Btn $child $NamePattern
        if ($b2) {
          Write-Log ("溢出区图标：{0}" -f $b2.Current.Name)
          $ok = Do-Click $b2
          Start-Sleep -Milliseconds 400
          return $ok
        }
      }
    } catch { }
  }
  Write-Log ("溢出区没找到含「{0}」的图标" -f $NamePattern) 'WARN'
  [WB]::Esc()
  return $false
}

function Start-App {
  $exe = Get-WbExe
  if (-not $exe) { Write-Log '找不到 WorkBuddy 可执行文件' 'ERROR'; return $false }

  if ([WB]::FindWindow('WorkBuddy') -ne [IntPtr]::Zero) {
    Write-Log '检测到 WorkBuddy 窗口存在但不可见（关闭到托盘），交由应用自身唤起（不强显，避免僵尸窗口）'
  }

  Write-Log ("正在启动：{0}" -f $exe)
  try { Start-Process -FilePath $exe -WorkingDirectory (Split-Path $exe) }
  catch { Write-Log ("启动失败：{0}" -f $_.Exception.Message) 'WARN' }
  for ($i = 0; $i -lt 15; $i++) {
    Start-Sleep -Seconds 1
    if (Get-AppWindow) { Write-Log ("exe 唤醒成功（约 {0}s）" -f ($i + 1)); return $true }
  }

  Write-Log 'exe 唤醒后仍不可见，改点托盘图标' 'WARN'
  if (Invoke-TrayIcon 'WorkBuddy') {
    for ($i = 0; $i -lt 10; $i++) {
      Start-Sleep -Seconds 1
      if (Get-AppWindow) { Write-Log ("托盘唤出成功（约 {0}s）" -f ($i + 1)); return $true }
    }
  }

  Write-Log '三种方式都没能唤出 WorkBuddy 窗口' 'ERROR'
  return $false
}

function Get-Rect($hwnd) {
  $r = New-Object WB+RECT
  [void][WB]::GetWindowRect($hwnd, [ref]$r)
  return $r
}

# 侧栏固定控件（相对窗口高度）
function Get-Layout($rect) {
  $h = $rect.Bottom - $rect.Top
  return @{
    AccountY = [int]($h - 34)     # 左下名称/头像区域（V5.13.1 实测 861 @H=895）
    FuelY    = [int]($h - 421)    # 菜单里的 Buddy加油站（V5.13.1 实测 474 @H=895）
    BandY0   = [int]($h - 122)    # 卡片按钮带扫描范围
    BandY1   = [int]($h - 62)
    TealY0   = [int]($h - 205)    # 「100 积分」文字区
    TealY1   = [int]($h - 88)
  }
}

# 分析卡片：是否签到页（青色 100 积分）+ 按钮状态
function Analyze-Card($hwnd, $layout) {
  $hwnd = Get-LiveHwnd
  if ($hwnd -eq [IntPtr]::Zero) {
    return @{ Teal = 0; TealAbove = 0; IsPage1 = $false; DotY = 0; ButtonState = 'unknown'; ButtonY = 0; ButtonX = 215; ButtonDark = 0; ButtonLight = 0 }
  }
  $liveRect = Get-Rect $hwnd
  if (($liveRect.Right - $liveRect.Left) -ge 600 -and ($liveRect.Bottom - $liveRect.Top) -ge 400) {
    $layout = Get-Layout $liveRect
  }
  $w = 0; $h = 0; $sd = [IntPtr]::Zero; $bm = [IntPtr]::Zero
  $mem = [WB]::Grab($hwnd, [ref]$w, [ref]$h, [ref]$sd, [ref]$bm)

  # 1) 青色（品牌色 64,209,179）—— 签到页特征「每日可领 100 积分」
  $teal = 0
  for ($y = $layout.TealY0; $y -le $layout.TealY1; $y += 3) {
    for ($x = 10; $x -le 300; $x += 3) {
      if ([WB]::R($mem, $x, $y) -lt 120 -and [WB]::G($mem, $x, $y) -ge 185 -and
          [WB]::B($mem, $x, $y) -ge 140 -and [WB]::B($mem, $x, $y) -le 205) { $teal++ }
    }
  }

  # 2) 按钮带：按行密度判断（底色占多数，文字占少数）
  $xs = @(); for ($x = 160; $x -le 280; $x += 3) { $xs += $x }
  $n = $xs.Count
  $lightRows = @(); $darkRows = @()
  for ($y = $layout.BandY0; $y -le $layout.BandY1; $y += 1) {
    $nl = 0; $nd = 0
    foreach ($x in $xs) {
      $r = [WB]::R($mem, $x, $y)
      if ($r -ge 228 -and $r -le 245) { $nl++ }
      elseif ($r -lt 90) { $nd++ }
    }
    if (($nl / $n) -ge 0.45) { $lightRows += $y }
    if (($nd / $n) -ge 0.45) { $darkRows += $y }
  }

  $bandX = 0
  $rowsForX = if ($lightRows.Count -ge 8) { $lightRows } elseif ($darkRows.Count -ge 8) { $darkRows } else { @() }
  if ($rowsForX.Count -gt 0) {
    $vals = @()
    foreach ($y in $rowsForX) {
      foreach ($x in $xs) {
        $r = [WB]::R($mem, $x, $y)
        if (($r -ge 228 -and $r -le 245) -or $r -lt 90) { $vals += $x }
      }
    }
    if ($vals.Count -gt 0) {
      $sorted = $vals | Sort-Object
      $bandX = [int]$sorted[[int]($sorted.Count / 2)]
    }
  }

  # 3) 失败时留证
  if (($lightRows.Count -lt 8) -and ($darkRows.Count -lt 8)) {
    try {
      if (-not ('System.Drawing.Bitmap' -as [type])) { Add-Type -AssemblyName System.Drawing }
      $img = [System.Drawing.Image]::FromHbitmap($bm)
      $file = Join-Path $DataDir ("debug-unknown-{0}.png" -f (Get-Date -Format 'HHmmss'))
      $img.Save($file, [System.Drawing.Imaging.ImageFormat]::Png); $img.Dispose()
      Write-Log "识别不到按钮，已存截图：$file" 'WARN'
    } catch { }
  }

  [WB]::ReleaseBitmap($mem, $sd, $bm)

  $rez = @{
    Teal = $teal; IsSignPage = ($teal -ge 12)
    ButtonState = 'unknown'; ButtonY = 0; ButtonX = 215
    ButtonDark = $darkRows.Count; ButtonLight = $lightRows.Count
  }
  if ($darkRows.Count -ge 8) {
    $rez.ButtonState = 'enabled'
    $rez.ButtonY = [int]((($darkRows | Measure-Object -Minimum).Minimum + ($darkRows | Measure-Object -Maximum).Maximum) / 2)
    if ($bandX -gt 0) { $rez.ButtonX = $bandX }
  } elseif ($lightRows.Count -ge 8) {
    $rez.ButtonState = 'disabled'
    $rez.ButtonY = [int]((($lightRows | Measure-Object -Minimum).Minimum + ($lightRows | Measure-Object -Maximum).Maximum) / 2)
    if ($bandX -gt 0) { $rez.ButtonX = $bandX }
  }
  return $rez
}

# 不改变窗口焦点的“真实点击”：先两段移动到位（触发悬停），再按下抬起
function Click-Raw($hwnd, $relX, $relY, $label) {
  $hwnd = Get-LiveHwnd
  if ($hwnd -eq [IntPtr]::Zero) { Write-Log ("窗口不可用，跳过：{0}" -f $label) 'ERROR'; return $false }
  $r = Get-Rect $hwnd
  $ww = $r.Right - $r.Left; $hh = $r.Bottom - $r.Top
  if ($ww -lt 600 -or $hh -lt 400) {
    Write-Log ("窗口矩形异常 {0}x{1}，跳过：{2}" -f $ww, $hh, $label) 'ERROR'
    return $false
  }
  $x = $r.Left + $relX; $y = $r.Top + $relY
  [WB]::Move($x, ($y - 14))
  Start-Sleep -Milliseconds 90
  [WB]::Move($x, $y)
  Start-Sleep -Milliseconds 120
  [WB]::ClickAt($x, $y)
  Start-Sleep -Milliseconds 250
  Write-Log ("原始点击 {0} 窗口({1},{2}) 相对({3},{4}) -> 屏幕({5},{6})" -f $label, $r.Left, $r.Top, $relX, $relY, $x, $y)
  return $true
}

function Click-Rel($hwnd, $relX, $relY, $label) {
  $hwnd = Get-LiveHwnd
  if ($hwnd -eq [IntPtr]::Zero) { Write-Log ("窗口不可用，跳过点击：{0}" -f $label) 'ERROR'; return $false }
  $r = Get-Rect $hwnd
  if (($r.Right - $r.Left) -lt 600 -or ($r.Bottom - $r.Top) -lt 400) {
    Write-Log ("窗口矩形异常 {0}x{1}，跳过点击：{2}" -f ($r.Right - $r.Left), ($r.Bottom - $r.Top), $label) 'ERROR'
    return $false
  }
  if (-not [WB]::ForceForeground($hwnd)) { Write-Log "置前失败（$label），仍尝试点击" 'WARN' }
  $x = $r.Left + $relX; $y = $r.Top + $relY
  [WB]::ClickAt($x, $y)
  Start-Sleep -Milliseconds 250
  Write-Log ("点击 {0} 窗口({1},{2}) 相对({3},{4}) -> 屏幕({5},{6})" -f $label, $r.Left, $r.Top, $relX, $relY, $x, $y)
  return $true
}

# 记住「Buddy加油站」相对 H-404 的实测偏移（菜单随版本/条数会变）
$StateFile = Join-Path $ScriptDir 'state.json'
function Get-State {
  if (-not (Test-Path -LiteralPath $StateFile)) { return [pscustomobject]@{ FuelOffset = 0 } }
  try {
    $s = Get-Content -LiteralPath $StateFile -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($null -eq $s.FuelOffset) { $s | Add-Member -NotePropertyName FuelOffset -NotePropertyValue 0 -Force }
    return $s
  } catch { return [pscustomobject]@{ FuelOffset = 0 } }
}
function Save-State($s) {
  try { [System.IO.File]::WriteAllText($StateFile, ($s | ConvertTo-Json), (New-Object System.Text.UTF8Encoding($false))) } catch { }
}

# 名称区域 -> Buddy加油站（签到页只能这样被唤出）
# 菜单项位置会漂移，因此按「候选偏移列表」逐个尝试，命中即记住
function Open-Fuel($hwnd, $layout) {
  $saved = [int](Get-State).FuelOffset
  $cands = @()
  # 0 放在最前：它是按实测校准的基准值，应优先尝试；历史偏移仅作后备
  $pool = if ($DryRun) { @(0) } else { @(0, $saved, -18, 18, -36, 36, -54, 54, -72, 72) }
  foreach ($o in $pool) { if ($cands -notcontains $o) { $cands += $o } }

  $info = $null
  foreach ($off in $cands) {
    # 等句柄真正可用（应用唤醒时会重建窗口），避免用 0x0 矩形算坐标
    $liveH = [IntPtr]::Zero
    for ($wi = 0; $wi -lt 12; $wi++) {
      $liveH = Get-LiveHwnd
      if ($liveH -ne [IntPtr]::Zero) { break }
      Start-Sleep -Milliseconds 400
    }
    if ($liveH -eq [IntPtr]::Zero) { Write-Log '窗口句柄不可用，结束本轮唤出' 'ERROR'; break }
    $lr = Get-Rect $liveH
    if (($lr.Right - $lr.Left) -ge 600 -and ($lr.Bottom - $lr.Top) -ge 400) { $layout = Get-Layout $lr }
    [WB]::Esc()                      # 归位：避免菜单已展开时点名称区域反而收起
    Start-Sleep -Milliseconds 150
    # 预热：窗口不在前台时，先点一下侧栏空白处激活（避免首次点击只用于激活）
    if ([WB]::GetForegroundWindow() -ne (Get-LiveHwnd)) {
      [void](Click-Rel $hwnd 150 200 '侧栏空白(预热)')
      Start-Sleep -Milliseconds 250
    }
    if (-not (Click-Rel $hwnd 60 $layout.AccountY '名称区域')) { continue }
    Start-Sleep -Milliseconds 700
    if ($off -eq $cands[0]) {
      [void](Save-DebugShot $hwnd ('menu-after-account'))
    }
    $fuelY = [int]($layout.FuelY + $off)
    [void](Click-Raw $hwnd 110 $fuelY ("Buddy加油站(偏移{0})" -f $off))
    Start-Sleep -Milliseconds 900
    $info = Analyze-Card $hwnd $layout

    # 首次点击常被“悬停/聚焦”吃掉：同一位置再点一次
    if (-not $info.IsSignPage) {
      [void](Click-Raw $hwnd 110 $fuelY ("Buddy加油站补点(偏移{0})" -f $off))
      Start-Sleep -Milliseconds 900
      $info = Analyze-Card $hwnd $layout
    }
    Write-Log ("偏移 {0}：签到页={1}(teal={2}) 按钮={3}" -f $off, $info.IsSignPage, $info.Teal, $info.ButtonState)
    if ($info.IsSignPage) {
      if ($off -ne $saved) {
        Save-State ([pscustomobject]@{ FuelOffset = $off })
        Write-Log ("已记住菜单偏移：{0}（下次直接用）" -f $off)
      }
      return $info
    }
  }
  if (-not $info) {
    $info = @{ Teal = 0; IsSignPage = $false; ButtonState = 'unknown'; ButtonY = 0; ButtonX = 215; ButtonDark = 0; ButtonLight = 0 }
  }
  return $info
}

function Save-DebugShot($hwnd, $tag) {
  try {
    if (-not ('System.Drawing.Bitmap' -as [type])) { Add-Type -AssemblyName System.Drawing }
    $hwnd = Get-LiveHwnd
    if ($hwnd -eq [IntPtr]::Zero) { Write-Log "截图跳过：窗口不可用（$tag）" 'WARN'; return '' }
    $w = 0; $h = 0; $sd = [IntPtr]::Zero; $bm = [IntPtr]::Zero
    $mem = [WB]::Grab($hwnd, [ref]$w, [ref]$h, [ref]$sd, [ref]$bm)
    $img = [System.Drawing.Image]::FromHbitmap($bm)
    $file = Join-Path $DataDir ("debug-{0}-{1}.png" -f $tag, (Get-Date -Format 'HHmmss'))
    $img.Save($file, [System.Drawing.Imaging.ImageFormat]::Png); $img.Dispose()
    [WB]::ReleaseBitmap($mem, $sd, $bm)
    Write-Log "已保存截图：$file"
    return $file
  } catch { Write-Log "截图失败：$_" 'WARN'; return '' }
}

function Register-Retry($nextRetry) {
  if ($DryRun) { return }
  if ($nextRetry -ge $MaxRetry) { Write-Log "已达最大重试次数（$MaxRetry）" 'WARN'; return }
  $when = (Get-Date).AddMinutes(20)
  $ps1 = Join-Path $ScriptDir 'workbuddy-checkin.ps1'
  $tr = "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File ""$ps1"" -Now -Retry $nextRetry"
  $st = $when.ToString('HH:mm')
  $attempts = @(
    "schtasks /Create /TN $RetryTask /TR ""$tr"" /SC ONCE /ST $st /SD $($when.ToString('yyyy/MM/dd')) /F",
    "schtasks /Create /TN $RetryTask /TR ""$tr"" /SC ONCE /ST $st /SD $($when.ToString('MM/dd/yyyy')) /F",
    "schtasks /Create /TN $RetryTask /TR ""$tr"" /SC ONCE /ST $st /F"
  )
  foreach ($cmd in $attempts) {
    $r = Invoke-Capture $cmd
    if ($r.Code -eq 0) { Write-Log ("已安排一次性重试：{0}（第 {1}/{2} 次）" -f $st, $nextRetry, $MaxRetry); return }
    Write-Log ("重试命令失败[{0}]：{1}" -f $r.Code, $r.Out) 'WARN'
  }
  Write-Log "安排重试全部失败" 'ERROR'
}

function Restore-Foreground($prev) { if ($prev -ne [IntPtr]::Zero) { [void][WB]::ForceForeground($prev) } }

# ---------------- 主流程 ----------------
$cfg = Get-Config
Write-Log "=== 开始$(if($DryRun){'（DryRun）'}) Retry=$Retry Now=$Now ==="

# 随机时序
if (-not $Now -and -not $DryRun -and $Retry -eq 0 -and $cfg.JitterSeconds -gt 0) {
  try {
    $target = [datetime]::Today.Add([timespan]::Parse($cfg.Time))
    $off = Get-Random -Minimum (-1 * [int]$cfg.JitterSeconds) -Maximum ([int]$cfg.JitterSeconds + 1)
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

$prevFg = [WB]::GetForegroundWindow()

$hwnd = Get-AppWindow
if ($hwnd -eq [IntPtr]::Zero) {
  if ($DryRun) { Write-Log "WorkBuddy 未运行（DryRun 不启动）" 'WARN'; exit 2 }
  if (-not (Start-App)) { exit 1 }
  $hwnd = Get-AppWindow
}

$script:Hwnd = $hwnd

# 窗口存在不等于可用：等它真正渲染完成（避免对空白/冻结界面空点）
if ($hwnd -ne [IntPtr]::Zero) {
  if (-not (Wait-WindowReady $hwnd 12)) {
    Invoke-RepaintNudge $hwnd
    if (-not (Wait-WindowReady $hwnd 8)) {
      Write-Log '窗口已显示但画面未渲染完成，本轮放弃' 'ERROR'
      Register-Retry ($Retry + 1)
      exit 4
    }
  }
  # 应用可能重建窗口：轮询等待一个可用的句柄（最多 10 秒）
  $hwnd = [IntPtr]::Zero
  for ($wi = 0; $wi -lt 20; $wi++) {
    $hwnd = Get-LiveHwnd
    if ($hwnd -ne [IntPtr]::Zero) { break }
    Start-Sleep -Milliseconds 500
  }
  if ($hwnd -eq [IntPtr]::Zero) {
    Write-Log '唤醒后拿不到可用的窗口句柄' 'ERROR'
    Register-Retry ($Retry + 1)
    exit 4
  }
}

# 句柄可能刚就绪：重新取矩形并重算布局，避免用 0x0 算出负数坐标
$hwnd = Get-LiveHwnd
if ($hwnd -ne [IntPtr]::Zero) {
  $r = Get-Rect $hwnd
  if (($r.Right - $r.Left) -ge 600 -and ($r.Bottom - $r.Top) -ge 400) {
    $layout = Get-Layout $r
    Write-Log ("校正布局：窗口 {0},{1} 尺寸 {2}x{3}" -f $r.Left, $r.Top, ($r.Right - $r.Left), ($r.Bottom - $r.Top))
  }
}

if (-not [WB]::ForceForeground($hwnd)) {
  Write-Log '置前判定为 false（可能是同进程其它窗口在前台），继续操作，以识别结果为准' 'WARN'
  Start-Sleep -Milliseconds 300
}

$r = Get-Rect $hwnd
$layout = Get-Layout $r
Write-Log ("窗口 {0},{1} 尺寸 {2}x{3}" -f $r.Left, $r.Top, ($r.Right-$r.Left), ($r.Bottom-$r.Top))

[WB]::Esc()
Start-Sleep -Milliseconds 150

# 唤出签到页：名称区域 -> 加油站（自适应偏移）
$info = Open-Fuel $hwnd $layout
if ($info) {
  Write-Log ("唤出结果：签到页={0}(teal={1}) 按钮={2} y={3} x={4} (dark={5}, light={6})" -f `
    $info.IsSignPage, $info.Teal, $info.ButtonState, $info.ButtonY, $info.ButtonX, $info.ButtonDark, $info.ButtonLight)
}

if (-not $info.IsSignPage) {
  [void](Save-DebugShot $hwnd 'nofuel')
  Write-Log "没能唤出签到页，本轮放弃" 'ERROR'
  Register-Retry ($Retry + 1)
  Restore-Foreground $prevFg
  exit 4
}

if ($info.ButtonState -eq 'disabled' -and -not $Force) {
  Write-Log "今日已领取，无需操作"
  Write-Log "=== 结束（already-claimed） ==="
  [void](Invoke-Quiet "schtasks /Delete /TN $RetryTask /F")
  Restore-Foreground $prevFg
  exit 0
}

if ($DryRun) {
  Write-Log "DryRun：当前状态 $($info.ButtonState)，跳过点击"
  Write-Log "=== 结束（dry-run） ==="
  Restore-Foreground $prevFg
  exit 0
}

# 领取：立刻点按钮（不再点轮播圆点）
$ok = $false
for ($attempt = 1; $attempt -le 2; $attempt++) {
  if ($attempt -gt 1) {
    $info = Open-Fuel $hwnd $layout
    Write-Log ("重试前状态：签到页={0} 按钮={1}" -f $info.IsSignPage, $info.ButtonState)
  }
  if ($info.ButtonState -eq 'disabled') { $ok = $true; break }
  if ($info.ButtonState -ne 'enabled') { Start-Sleep -Seconds 2; continue }

  $btnY = if ($info.ButtonY -gt 0) { $info.ButtonY } else { [int]($layout.BandY0 + 30) }
  $btnX = if ($info.ButtonX -gt 0) { $info.ButtonX } else { 215 }
  if (-not [WB]::ForceForeground($hwnd)) { Start-Sleep -Seconds 2; continue }
  $r = Get-Rect $hwnd
  [WB]::ClickAt(($r.Left + $btnX), ($r.Top + $btnY))
  Write-Log ("第 {0} 次点击领取：({1},{2})" -f $attempt, $btnX, $btnY)
  Start-Sleep -Seconds 5

  # 复验：同样走 名称区域 -> 加油站
  $after = Open-Fuel $hwnd $layout
  Write-Log ("复验：签到页={0} 按钮={1} (dark={2}, light={3})" -f $after.IsSignPage, $after.ButtonState, $after.ButtonDark, $after.ButtonLight)

  $probe = 0
  while ($after.ButtonState -eq 'unknown' -and $probe -lt 2) {
    $probe++
    Start-Sleep -Seconds 3
    $after = Open-Fuel $hwnd $layout
    Write-Log ("复验(补{0})：签到页={1} 按钮={2} (dark={3}, light={4})" -f $probe, $after.IsSignPage, $after.ButtonState, $after.ButtonDark, $after.ButtonLight)
  }
  if ($after.ButtonState -eq 'disabled') { $ok = $true; break }
  if ($attempt -lt 2) { Start-Sleep -Seconds 4 }
}

if ($ok) {
  Write-Log "领取成功（按钮已变「今日已领取」）"
  Write-Log "=== 结束（success） ==="
  [void](Invoke-Quiet "schtasks /Delete /TN $RetryTask /F")
  Restore-Foreground $prevFg
  exit 0
}

[void](Save-DebugShot $hwnd 'unconfirmed')
Write-Log "本轮未确认成功，交给后续重试" 'ERROR'
Register-Retry ($Retry + 1)
Write-Log "=== 结束（failed） ==="
Restore-Foreground $prevFg
exit 5
