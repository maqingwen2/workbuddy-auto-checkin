<#
  WorkBuddy 签到控制台（回退版：PowerShell 直接运行，无 exe）
  功能：托盘常驻（关闭窗口只隐藏）/ 开关自动签到 / 改时间 / 随机浮动 / 立即执行 / 状态与日志
  用法：双击「启动.cmd」；或
        powershell -NoProfile -ExecutionPolicy Bypass -STA -File app\gui.ps1 [-AutoInstall]
  调试：-SelfTest / -SmokeTest / -BuildOnly / -AutoClose N
#>
[CmdletBinding()]
param(
  [switch]$SelfTest,
  [switch]$SmokeTest,
  [switch]$BuildOnly,
  [switch]$AutoInstall,
  [int]$AutoClose = 0
)

$ErrorActionPreference = 'Stop'

$ScriptDir     = Split-Path -Parent $MyInvocation.MyCommand.Path   # app\
$RootDir       = Split-Path -Parent $ScriptDir                     # 安装根目录
$CheckinScript = Join-Path $ScriptDir 'workbuddy-checkin.ps1'
$IconDir       = Join-Path $ScriptDir 'icons'
$DataDir       = Join-Path $RootDir 'data'
$LogFile       = Join-Path $DataDir 'checkin.log'
$ConfigFile    = Join-Path $ScriptDir 'config.json'
$TaskName      = 'WorkBuddyDailyCheckin'
$RetryTask     = 'WorkBuddyRetry'

if (-not (Test-Path -LiteralPath $DataDir)) { New-Item -ItemType Directory -Path $DataDir -Force | Out-Null }

# ---------------- 基础工具 ----------------
function Invoke-Quiet {
  param([string]$CommandLine)
  $old = $ErrorActionPreference
  $ErrorActionPreference = 'SilentlyContinue'
  try { $null = cmd.exe /c "$CommandLine 2>&1"; return $LASTEXITCODE }
  catch { return -1 } finally { $ErrorActionPreference = $old }
}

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

function Save-Config($time, $jitter) {
  $obj = [pscustomobject]@{ Time = $time; JitterSeconds = [int]$jitter }
  [System.IO.File]::WriteAllText($ConfigFile, ($obj | ConvertTo-Json), (New-Object System.Text.UTF8Encoding($true)))
}

# 任务触发时间 = 目标时间 - 1 分钟（给 ±jitter 的提前量留空间）
function Get-TriggerTime($time, $jitter) {
  if ([int]$jitter -le 0) { return $time }
  try { return ([datetime]::ParseExact($time, 'HH:mm', $null)).AddMinutes(-1).ToString('HH:mm') }
  catch { return $time }
}

function Get-RunBlocks {
  if (-not (Test-Path -LiteralPath $LogFile)) { return @() }
  $blocks = @(); $cur = $null
  foreach ($line in (Get-Content -LiteralPath $LogFile -Encoding UTF8)) {
    if ($line -match '^(\d{4}-\d{2}-\d{2}) (\d{2}:\d{2}:\d{2}) \[INFO\] === 开始') {
      if ($cur) { $blocks += $cur }
      $cur = [pscustomobject]@{ Date = $matches[1]; Start = $matches[2]; Result = 'running'; Detail = @() }
      continue
    }
    if (-not $cur) { continue }
    if ($line -match '=== 结束（([a-z\-]+)）') { $cur.Result = $matches[1] }
    if ($line -match '\[\w+\] (.+)$') { $cur.Detail += $matches[1] }
  }
  if ($cur) { $blocks += $cur }
  return $blocks
}

function Get-DailySummary($Blocks) {
  $byDate = @{}
  foreach ($b in $Blocks) {
    if (-not $byDate.ContainsKey($b.Date)) { $byDate[$b.Date] = @() }
    $byDate[$b.Date] = @($byDate[$b.Date]) + $b
  }
  $rows = @()
  foreach ($date in ($byDate.Keys | Sort-Object -Descending)) {
    $list = @($byDate[$date] | Sort-Object Start)
    $ok = $list | Where-Object { $_.Result -eq 'success' } | Select-Object -First 1
    $claimed = $list | Where-Object { $_.Result -eq 'already-claimed' } | Select-Object -First 1
    $fail = ($list | Where-Object { $_.Result -in @('failed','unknown') }).Count
    $status = '未成功'; $time = ''; $detail = ''
    if ($ok) {
      $status = '已领取'; $time = $ok.Start.Substring(0,5)
      $detail = if ($fail -gt 0) { "共 $($list.Count) 次运行，含 $fail 次失败后成功" } else { "共 $($list.Count) 次运行" }
    } elseif ($claimed) {
      $status = '已领取'; $time = $claimed.Start.Substring(0,5); $detail = '检测到已领取（无需操作）'
    } elseif ($list.Count -gt 0) {
      $status = '失败'
      $first = $list[0].Start; if ($first) { $time = $first.Substring(0,5) }
      $detail = "共 $($list.Count) 次运行均未成功"
    }
    $rows += [pscustomobject]@{ Date = $date; Status = $status; Time = $time; Runs = $list.Count; Detail = $detail }
  }
  return @($rows)
}

function Get-TaskInfo {
  $raw = $null
  $taskFile = Join-Path $env:WINDIR "System32\Tasks\$TaskName"
  if (Test-Path -LiteralPath $taskFile) {
    try { $raw = Get-Content -LiteralPath $taskFile -Raw -ErrorAction Stop } catch { $raw = $null }
  }
  if (-not $raw) { return $null }
  try {
    $xml = [xml]$raw
    $enabled = $xml.Task.Settings.Enabled
    $ct = $xml.Task.Triggers.CalendarTrigger
    $time = '09:00'
    if ($ct -and $ct.StartBoundary -match 'T(\d{2}:\d{2})') { $time = $matches[1] }
    return [pscustomobject]@{ Enabled = ($enabled -eq 'true'); Time = $time }
  } catch { return $null }
}

function Get-NextRunText($time) {
  try {
    $target = [datetime]::ParseExact((Get-Date).ToString('yyyy-MM-dd') + ' ' + $time, 'yyyy-MM-dd HH:mm', $null)
    if ($target -lt (Get-Date)) { $target = $target.AddDays(1) }
    return $target.ToString('MM-dd HH:mm')
  } catch { return $time }
}

function Ensure-Task($time, $jitter) {
  $trigger = Get-TriggerTime $time $jitter
  $tr = "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File ""$CheckinScript"""
  $rc = Invoke-Quiet "schtasks /Create /TN $TaskName /TR ""$tr"" /SC DAILY /ST $trigger /F"
  if ($rc -eq 0) { [void](Invoke-Quiet "schtasks /Change /TN $TaskName /ENABLE") }
  return [pscustomobject]@{ Ok = ($rc -eq 0); Trigger = $trigger; Code = $rc }
}

function Set-TaskEnabled([bool]$enable) {
  $flag = if ($enable) { '/ENABLE' } else { '/DISABLE' }
  return (Invoke-Quiet "schtasks /Change /TN $TaskName $flag" -eq 0)
}

function Start-CheckinNow {
  Start-Process -FilePath 'powershell.exe' -ArgumentList @(
    '-NoProfile','-ExecutionPolicy','Bypass','-WindowStyle','Hidden','-File',"`"$CheckinScript`"",'-Now'
  ) -WindowStyle Hidden
}

# 管理员模式：仅用于删除「以管理员身份创建」的任务（之后用普通权限重建）
function Remove-TaskElevated {
  $cmd = "schtasks /Delete /TN $TaskName /F; schtasks /Delete /TN $RetryTask /F"
  Start-Process -FilePath 'powershell.exe' `
    -ArgumentList @('-NoProfile','-ExecutionPolicy','Bypass','-WindowStyle','Hidden','-Command',$cmd) `
    -Verb RunAs -Wait
}

# ---------------- 首次安装 ----------------
if ($AutoInstall) {
  $cfg = Get-Config
  if (-not (Test-Path -LiteralPath $ConfigFile)) { Save-Config $cfg.Time $cfg.JitterSeconds }
  [void](Ensure-Task $cfg.Time $cfg.JitterSeconds)
}

# ---------------- 自检 ----------------
if ($SelfTest) {
  $blocks = Get-RunBlocks
  "run blocks = $($blocks.Count)"
  Get-DailySummary $blocks | Select-Object -First 5 | Format-Table -AutoSize | Out-String | Write-Host
  $cfg = Get-Config
  "config: time=$($cfg.Time) jitter=$($cfg.JitterSeconds) trigger=$(Get-TriggerTime $cfg.Time $cfg.JitterSeconds)"
  $ti = Get-TaskInfo
  if ($ti) { "task: enabled=$($ti.Enabled) time=$($ti.Time)" } else { "task: <读取失败>" }
  exit 0
}

# ---------------- 界面 ----------------
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$script:reallyExit = $false

# 单实例
$script:mutex = $null
try {
  $script:mutex = New-Object System.Threading.Mutex($false, 'Local\WorkBuddyCheckinGUI')
  if (-not $script:mutex.WaitOne(0)) {
    [void][System.Windows.Forms.MessageBox]::Show('控制台已经在运行了，请看右下角托盘图标。', '提示')
    exit 0
  }
} catch { $script:mutex = $null }

$cfg = Get-Config
$font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)

$form = New-Object System.Windows.Forms.Form
$form.Text = 'WorkBuddy 每日签到 · 控制台'
$form.Size = New-Object System.Drawing.Size(840, 660)
$form.StartPosition = 'CenterScreen'
$form.Font = $font
$form.BackColor = [System.Drawing.Color]::FromArgb(246,247,249)

$appIconPath = Join-Path $IconDir 'app.ico'
if (Test-Path -LiteralPath $appIconPath) {
  try { $form.Icon = New-Object System.Drawing.Icon $appIconPath } catch { $form.Icon = [System.Drawing.SystemIcons]::Application }
} else { $form.Icon = [System.Drawing.SystemIcons]::Application }

# --- 今日状态 ---
$grpStatus = New-Object System.Windows.Forms.GroupBox
$grpStatus.Text = ' 今日状态 '
$grpStatus.SetBounds(12, 10, 800, 96)
$grpStatus.Anchor = 'Top,Left,Right'

$lblBig = New-Object System.Windows.Forms.Label
$lblBig.SetBounds(16, 24, 320, 34)
$lblBig.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 18, [System.Drawing.FontStyle]::Bold)
$lblBig.Text = '—'

$lblSub = New-Object System.Windows.Forms.Label
$lblSub.SetBounds(18, 60, 640, 22)
$lblSub.ForeColor = [System.Drawing.Color]::FromArgb(90,90,90)

$lblTask = New-Object System.Windows.Forms.Label
$lblTask.SetBounds(560, 18, 230, 64)
$lblTask.TextAlign = 'TopRight'

$grpStatus.Controls.AddRange(@($lblBig, $lblSub, $lblTask))

# --- 设置 ---
$grpCtrl = New-Object System.Windows.Forms.GroupBox
$grpCtrl.Text = ' 自动签到设置 '
$grpCtrl.SetBounds(12, 112, 800, 96)
$grpCtrl.Anchor = 'Top,Left,Right'

$lblTime = New-Object System.Windows.Forms.Label
$lblTime.Text = '每天运行时间'
$lblTime.SetBounds(16, 32, 84, 22)

$dtp = New-Object System.Windows.Forms.DateTimePicker
$dtp.Format = 'Time'; $dtp.ShowUpDown = $true
$dtp.SetBounds(102, 28, 86, 26)

$lblJit = New-Object System.Windows.Forms.Label
$lblJit.Text = '随机浮动 ±'
$lblJit.SetBounds(200, 32, 70, 22)

$numJit = New-Object System.Windows.Forms.NumericUpDown
$numJit.SetBounds(272, 28, 60, 26)
$numJit.Minimum = 0; $numJit.Maximum = 600; $numJit.Value = 30

$lblSec = New-Object System.Windows.Forms.Label
$lblSec.Text = '秒'
$lblSec.SetBounds(336, 32, 24, 22)

$btnSave = New-Object System.Windows.Forms.Button
$btnSave.Text = '保存设置'
$btnSave.SetBounds(372, 27, 86, 28)

$btnEnable = New-Object System.Windows.Forms.Button
$btnEnable.Text = '开启自动'
$btnEnable.SetBounds(466, 27, 82, 28)

$btnDisable = New-Object System.Windows.Forms.Button
$btnDisable.Text = '关闭自动'
$btnDisable.SetBounds(554, 27, 82, 28)

$btnRun = New-Object System.Windows.Forms.Button
$btnRun.Text = '立即执行'
$btnRun.SetBounds(642, 27, 82, 28)

$btnRefresh = New-Object System.Windows.Forms.Button
$btnRefresh.Text = '刷新'
$btnRefresh.SetBounds(730, 27, 58, 28)

$lblHint = New-Object System.Windows.Forms.Label
$lblHint.SetBounds(16, 62, 660, 22)
$lblHint.ForeColor = [System.Drawing.Color]::FromArgb(120,120,120)
$lblHint.Text = '说明：随机浮动以设定时间为中心前后偏移；例如 09:00 ±30 秒 → 08:59:30 ~ 09:00:30 之间触发。'

$btnAdmin = New-Object System.Windows.Forms.Button
$btnAdmin.Text = '修复任务权限'
$btnAdmin.SetBounds(682, 58, 106, 26)

$grpCtrl.Controls.AddRange(@($lblTime, $dtp, $lblJit, $numJit, $lblSec, $btnSave, $btnEnable, $btnDisable, $btnRun, $btnRefresh, $btnAdmin, $lblHint))

# --- 历史 ---
$lblHist = New-Object System.Windows.Forms.Label
$lblHist.Text = '历史记录（最近 14 天）'
$lblHist.SetBounds(14, 214, 300, 20)

$lv = New-Object System.Windows.Forms.ListView
$lv.View = 'Details'; $lv.FullRowSelect = $true; $lv.GridLines = $false
$lv.SetBounds(12, 236, 800, 200)
$lv.Anchor = 'Top,Left,Right'
[void]$lv.Columns.Add('日期', 110)
[void]$lv.Columns.Add('结果', 80)
[void]$lv.Columns.Add('签到时间', 90)
[void]$lv.Columns.Add('运行次数', 80)
[void]$lv.Columns.Add('说明', 420)

# --- 日志 ---
$lblLog = New-Object System.Windows.Forms.Label
$lblLog.Text = '日志预览（最近 40 行）'
$lblLog.SetBounds(14, 444, 300, 20)

$txtLog = New-Object System.Windows.Forms.TextBox
$txtLog.Multiline = $true; $txtLog.ReadOnly = $true; $txtLog.ScrollBars = 'Vertical'
$txtLog.SetBounds(12, 466, 800, 118)
$txtLog.Anchor = 'Top,Left,Right,Bottom'
$txtLog.Font = New-Object System.Drawing.Font('Consolas', 8.5)
$txtLog.BackColor = [System.Drawing.Color]::White

$lblUpdated = New-Object System.Windows.Forms.Label
$lblUpdated.SetBounds(14, 588, 700, 18)
$lblUpdated.ForeColor = [System.Drawing.Color]::FromArgb(140,140,140)
$lblUpdated.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 8)
$lblUpdated.Text = ''

$form.Controls.AddRange(@($grpStatus, $grpCtrl, $lblHist, $lv, $lblLog, $txtLog, $lblUpdated))

# --- 托盘 ---
$trayIconOn  = Join-Path $IconDir 'tray-on.ico'
$trayIconOff = Join-Path $IconDir 'tray-off.ico'

$tray = New-Object System.Windows.Forms.NotifyIcon
$tray.Text = 'WorkBuddy 每日签到'
$tray.Icon = if (Test-Path -LiteralPath $trayIconOff) {
  try { New-Object System.Drawing.Icon $trayIconOff } catch { [System.Drawing.SystemIcons]::Application }
} else { [System.Drawing.SystemIcons]::Application }
$tray.Visible = $true

$menu = New-Object System.Windows.Forms.ContextMenuStrip
$miOpen = New-Object System.Windows.Forms.ToolStripMenuItem
$miOpen.Text = '打开控制台'
$miRun = New-Object System.Windows.Forms.ToolStripMenuItem
$miRun.Text = '立即签到'
$miSep = New-Object System.Windows.Forms.ToolStripSeparator
$miExit = New-Object System.Windows.Forms.ToolStripMenuItem
$miExit.Text = '退出（并关闭自动签到）'
[void]$menu.Items.AddRange(@($miOpen, $miRun, $miSep, $miExit))
$tray.ContextMenuStrip = $menu

# ---------------- 刷新 ----------------
function Refresh-All {
  $cfg = Get-Config
  if (-not $dtp.Focused) { try { $dtp.Value = [datetime]::Today.Add([timespan]::Parse($cfg.Time)) } catch { } }
  if (-not $numJit.Focused) { $numJit.Value = [int]$cfg.JitterSeconds }
  $lblUpdated.Text = "最后刷新 " + (Get-Date -Format 'HH:mm:ss') + " · 读取 data\checkin.log（每 15 秒自动刷新）"

  $taskInfo = Get-TaskInfo
  if ($taskInfo) {
    if ($taskInfo.Enabled) {
      $lblTask.Text = "计划任务：已启用`n每天 $($cfg.Time) ±$($cfg.JitterSeconds)s"
      $lblTask.ForeColor = [System.Drawing.Color]::FromArgb(0,130,80)
    } else {
      $lblTask.Text = "计划任务：已停用`n时间 $($cfg.Time)（不会自动运行）"
      $lblTask.ForeColor = [System.Drawing.Color]::FromArgb(180,60,60)
    }
    $btnEnable.Enabled = -not $taskInfo.Enabled
    $btnDisable.Enabled = $taskInfo.Enabled
  } else {
    $lblTask.Text = '计划任务：未安装'
    $lblTask.ForeColor = [System.Drawing.Color]::FromArgb(180,60,60)
    $btnEnable.Enabled = $true; $btnDisable.Enabled = $false
  }
  $tray.Text = 'WorkBuddy 每日签到 · ' + $(if ($taskInfo -and $taskInfo.Enabled) { '自动已开启' } else { '自动已关闭' })
  try {
    $iconPath = if ($taskInfo -and $taskInfo.Enabled) { $trayIconOn } else { $trayIconOff }
    if (Test-Path -LiteralPath $iconPath) { $tray.Icon = New-Object System.Drawing.Icon $iconPath }
  } catch { }

  $blocks = Get-RunBlocks
  $rows = Get-DailySummary $blocks
  $today = (Get-Date).ToString('yyyy-MM-dd')
  $t = $rows | Where-Object { $_.Date -eq $today } | Select-Object -First 1

  if (-not $t) {
    $lblBig.Text = '⏳ 今日尚未签到'; $lblBig.ForeColor = [System.Drawing.Color]::FromArgb(90,90,90)
    $lblSub.Text = '今天还没有运行记录'
  } elseif ($t.Status -eq '已领取') {
    $lblBig.Text = '✅ 今日已签到'; $lblBig.ForeColor = [System.Drawing.Color]::FromArgb(0,140,90)
    $lblSub.Text = ("签到时间 {0} · {1}" -f $t.Time, $t.Detail)
  } else {
    $lblBig.Text = '⚠️ 今日签到失败'; $lblBig.ForeColor = [System.Drawing.Color]::FromArgb(190,90,0)
    $lblSub.Text = ("{0} · {1}，可点「立即执行」重试" -f $t.Time, $t.Detail)
  }
  if ($taskInfo -and -not $taskInfo.Enabled) {
    $lblSub.Text = $lblSub.Text + '   ⚠ 自动签到已停用，点「开启自动」恢复'
  }

  $lv.BeginUpdate(); $lv.Items.Clear()
  foreach ($row in ($rows | Select-Object -First 14)) {
    $it = New-Object System.Windows.Forms.ListViewItem($row.Date)
    [void]$it.SubItems.Add($row.Status)
    [void]$it.SubItems.Add($row.Time)
    [void]$it.SubItems.Add([string]$row.Runs)
    [void]$it.SubItems.Add($row.Detail)
    if ($row.Status -eq '已领取') { $it.ForeColor = [System.Drawing.Color]::FromArgb(0,120,80) }
    elseif ($row.Status -eq '失败') { $it.ForeColor = [System.Drawing.Color]::FromArgb(180,60,60) }
    [void]$lv.Items.Add($it)
  }
  $lv.EndUpdate()

  if (Test-Path -LiteralPath $LogFile) {
    $tail = Get-Content -LiteralPath $LogFile -Encoding UTF8 -Tail 40
    $txtLog.Text = ($tail -join "`r`n")
    $txtLog.SelectionStart = $txtLog.Text.Length
    $txtLog.ScrollToCaret()
  }
}

# ---------------- 事件 ----------------
$btnRefresh.Add_Click({ try { Refresh-All } catch { [void][System.Windows.Forms.MessageBox]::Show("刷新失败：$_", '错误') } })

$btnSave.Add_Click({
  $time = $dtp.Value.ToString('HH:mm')
  $jit = [int]$numJit.Value
  Save-Config $time $jit
  $res = Ensure-Task $time $jit
  if ($res.Ok) {
    $tip = if ($jit -gt 0) { "已保存：每天 $time（实际在 ±${jit}s 内随机，任务触发 ${res.Trigger}）" } else { "已保存：每天 $time（任务触发 ${res.Trigger}）" }
    [void][System.Windows.Forms.MessageBox]::Show($tip, '已保存')
  } else {
    [void][System.Windows.Forms.MessageBox]::Show("保存失败（退出码 $($res.Code)）。`n若提示拒绝访问，请点「修复任务权限」后重试。", '错误')
  }
  Refresh-All
})

$btnEnable.Add_Click({
  if (Set-TaskEnabled $true) { Refresh-All }
  else { [void][System.Windows.Forms.MessageBox]::Show("开启失败。`n若提示拒绝访问，请点「修复任务权限」后重试。", '错误') }
})
$btnDisable.Add_Click({
  if (Set-TaskEnabled $false) { Refresh-All } else { [void][System.Windows.Forms.MessageBox]::Show('关闭失败。', '错误') }
})
$btnRun.Add_Click({
  Start-CheckinNow
  [void][System.Windows.Forms.MessageBox]::Show('已触发一次签到（忽略随机延迟），约 5~15 秒后点「刷新」查看结果。', '已执行')
})

$btnAdmin.Add_Click({
  $r = [System.Windows.Forms.MessageBox]::Show(
    "将用管理员权限删除当前计划任务（之后用普通权限重建，以后就能自由开关）。`n`n继续吗？", '修复任务权限',
    [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question)
  if ($r -ne 'Yes') { return }
  try {
    Remove-TaskElevated
    Start-Sleep -Milliseconds 800
    $cfg = Get-Config
    $res = Ensure-Task $cfg.Time $cfg.JitterSeconds
    if ($res.Ok) {
      [void][System.Windows.Forms.MessageBox]::Show('已重建计划任务，现在可自由开关。', '完成')
    } else {
      [void][System.Windows.Forms.MessageBox]::Show("重建失败（退出码 $($res.Code)）。", '错误')
    }
  } catch {
    [void][System.Windows.Forms.MessageBox]::Show('提权被取消：' + $_.Exception.Message, '修复任务权限')
  }
  Refresh-All
})

# 关闭 = 隐藏到托盘
$form.Add_FormClosing({
  param($s, $e)
  if (-not $script:reallyExit) {
    $e.Cancel = $true
    $form.Hide()
    $tray.ShowBalloonTip(1500, '仍在后台运行', '关闭窗口不会退出；右键托盘图标可真正退出。', 'Info')
  }
})

function Show-Panel {
  $form.Show(); $form.WindowState = 'Normal'; [void]$form.Activate()
  try { Refresh-All } catch { }
}

$miOpen.Add_Click({ Show-Panel })
$miRun.Add_Click({ Start-CheckinNow })
$tray.Add_DoubleClick({ Show-Panel })

$miExit.Add_Click({
  $script:reallyExit = $true
  [void](Set-TaskEnabled $false)
  [void](Invoke-Quiet "schtasks /Delete /TN $RetryTask /F")
  $tray.Visible = $false
  $tray.Dispose()
  [System.Windows.Forms.Application]::Exit()
  [System.Environment]::Exit(0)
})

$form.Add_Shown({ try { Refresh-All } catch { } })

$autoTimer = New-Object System.Windows.Forms.Timer
$autoTimer.Interval = 15000
$autoTimer.Add_Tick({ try { Refresh-All } catch { } })
$autoTimer.Start()

if ($AutoClose -gt 0) {
  $timer = New-Object System.Windows.Forms.Timer
  $timer.Interval = ($AutoClose * 1000)
  $timer.Add_Tick({ $timer.Stop(); $script:reallyExit = $true; $form.Close() })
  $timer.Start()
}

if ($BuildOnly) { "controls=$($form.Controls.Count)"; exit 0 }
if ($SmokeTest) {
  Refresh-All
  "bigLabel  = $($lblBig.Text)"
  "subLabel  = $($lblSub.Text)"
  Write-Output ("taskLabel = " + ($lblTask.Text -replace "`r?`n", " | "))
  "histRows  = $($lv.Items.Count)"
  "logChars  = $($txtLog.Text.Length)"
  "config    = $(Get-Config | ConvertTo-Json -Compress)"
  exit 0
}

try {
  [System.Windows.Forms.Application]::Run($form)
} finally {
  try { $tray.Visible = $false; $tray.Dispose() } catch { }
  if ($script:mutex) { try { $script:mutex.ReleaseMutex() } catch { } }
}
