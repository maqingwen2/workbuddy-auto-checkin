<#
  WorkBuddy / 豆包 双签到控制台（WinForms，便携版）
  - 左右两个区域，各自独立：状态 / 开关 / 时间 / 随机浮动 / 立即执行
  - 历史记录合并展示（带来源列），日志预览可按来源过滤
  - 托盘常驻：关闭窗口只隐藏，托盘右键退出才真正退出（同时关闭两个自动任务）
  用法：由「启动.cmd」启动；或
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

$ScriptDir  = Split-Path -Parent $MyInvocation.MyCommand.Path
$RootDir    = Split-Path -Parent $ScriptDir
$DataDir    = Join-Path $RootDir 'data'
$IconDir    = Join-Path $ScriptDir 'icons'
if (-not (Test-Path -LiteralPath $DataDir)) { New-Item -ItemType Directory -Path $DataDir -Force | Out-Null }

# ---------------- 目标定义 ----------------
$Targets = @(
  [pscustomobject]@{
    Key = 'workbuddy'; Name = 'WorkBuddy'; Task = 'WorkBuddyDailyCheckin'; Retry = 'WorkBuddyRetry'
    Script = (Join-Path $ScriptDir 'workbuddy-checkin.ps1'); Config = (Join-Path $ScriptDir 'config.json')
    Log = (Join-Path $DataDir 'checkin.log'); DefTime = '09:00'; DefJitter = 30
  },
  [pscustomobject]@{
    Key = 'doubao'; Name = '豆包'; Task = 'DoubaoDailyCheckin'; Retry = 'DoubaoRetry'
    Script = (Join-Path $ScriptDir 'doubao-checkin.ps1'); Config = (Join-Path $ScriptDir 'doubao.json')
    Log = (Join-Path $DataDir 'doubao.log'); DefTime = '09:30'; DefJitter = 60
  }
)

function Get-Target([string]$key) { $Targets | Where-Object { $_.Key -eq $key } | Select-Object -First 1 }

function Invoke-Capture {
  param([string]$CommandLine)
  $old = $ErrorActionPreference
  $ErrorActionPreference = 'SilentlyContinue'
  try {
    $out = & cmd.exe /c "$CommandLine 2>&1"
    return [pscustomobject]@{ Code = $LASTEXITCODE; Out = (($out | Out-String).Trim()) }
  } catch { return [pscustomobject]@{ Code = -1; Out = "$_" } } finally { $ErrorActionPreference = $old }
}
function Invoke-Quiet { param([string]$CommandLine); return (Invoke-Capture $CommandLine).Code }

function Get-Config($t) {
  $def = [pscustomobject]@{ Time = $t.DefTime; JitterSeconds = $t.DefJitter }
  if (-not (Test-Path -LiteralPath $t.Config)) { return $def }
  try {
    $j = Get-Content -LiteralPath $t.Config -Raw -Encoding UTF8 | ConvertFrom-Json
    if (-not $j.Time) { return $def }
    if ($null -eq $j.JitterSeconds) { $j.JitterSeconds = $t.DefJitter }
    return $j
  } catch { return $def }
}

function Save-Config($t, $time, $jitter) {
  $obj = [pscustomobject]@{ Time = $time; JitterSeconds = [int]$jitter }
  [System.IO.File]::WriteAllText($t.Config, ($obj | ConvertTo-Json), (New-Object System.Text.UTF8Encoding($false)))
}

function Get-TriggerTime($time, $jitter) {
  if ([int]$jitter -le 0) { return $time }
  try { return ([datetime]::ParseExact($time, 'HH:mm', $null)).AddMinutes(-1).ToString('HH:mm') }
  catch { return $time }
}

function Get-RunBlocks([string]$logPath, [string]$source) {
  if (-not (Test-Path -LiteralPath $logPath)) { return @() }
  $blocks = @(); $cur = $null
  foreach ($line in (Get-Content -LiteralPath $logPath -Encoding UTF8)) {
    if ($line -match '^(\d{4}-\d{2}-\d{2}) (\d{2}:\d{2}:\d{2}) \[INFO\] === 开始') {
      if ($cur) { $blocks += $cur }
      $cur = [pscustomobject]@{ Date = $matches[1]; Start = $matches[2]; Result = 'running'; Source = $source }
      continue
    }
    if (-not $cur) { continue }
    if ($line -match '=== 结束（([a-z\-]+)）') { $cur.Result = $matches[1] }
  }
  if ($cur) { $blocks += $cur }
  return @($blocks)
}

function Get-DailySummary($Blocks) {
  $byKey = @{}
  foreach ($b in $Blocks) {
    $k = "$($b.Source)|$($b.Date)"
    if (-not $byKey.ContainsKey($k)) { $byKey[$k] = @() }
    $byKey[$k] = @($byKey[$k]) + $b
  }
  $rows = @()
  foreach ($k in $byKey.Keys) {
    $parts = $k -split '\|'
    $src = $parts[0]; $date = $parts[1]
    $list = @($byKey[$k] | Sort-Object Start)
    $ok = $list | Where-Object { $_.Result -eq 'success' } | Select-Object -First 1
    $claimed = $list | Where-Object { $_.Result -eq 'already-claimed' } | Select-Object -First 1
    $fail = ($list | Where-Object { $_.Result -in @('failed', 'unknown') }).Count
    $status = '未成功'; $time = ''; $detail = ''
    if ($ok) {
      $status = '已领取'; $time = $ok.Start.Substring(0, 5)
      $detail = if ($fail -gt 0) { "共 $($list.Count) 次运行，含 $fail 次失败后成功" } else { "共 $($list.Count) 次运行" }
    } elseif ($claimed) {
      $status = '已领取'; $time = $claimed.Start.Substring(0, 5); $detail = '检测到已领取（无需操作）'
    } elseif ($list.Count -gt 0) {
      $status = '失败'
      $first = $list[0].Start
      if ($first) { $time = $first.Substring(0, 5) }
      $detail = "共 $($list.Count) 次运行均未成功"
    }
    $rows += [pscustomobject]@{ Source = $src; Date = $date; Status = $status; Time = $time; Runs = $list.Count; Detail = $detail }
  }
  return @($rows)
}

function Get-TaskInfo($t) {
  $raw = $null
  $taskFile = Join-Path $env:WINDIR "System32\Tasks\$($t.Task)"
  if (Test-Path -LiteralPath $taskFile) {
    try { $raw = Get-Content -LiteralPath $taskFile -Raw -ErrorAction Stop } catch { $raw = $null }
  }
  if (-not $raw) { return $null }
  try {
    $xml = [xml]$raw
    $enabled = $xml.Task.Settings.Enabled
    return [pscustomobject]@{ Enabled = ($enabled -eq 'true') }
  } catch { return $null }
}

function Ensure-Task($t, $time, $jitter) {
  $trigger = Get-TriggerTime $time $jitter
  $tr = "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File ""$($t.Script)"""
  $rc = Invoke-Quiet "schtasks /Create /TN $($t.Task) /TR ""$tr"" /SC DAILY /ST $trigger /F"
  if ($rc -eq 0) { [void](Invoke-Quiet "schtasks /Change /TN $($t.Task) /ENABLE") }
  return [pscustomobject]@{ Ok = ($rc -eq 0); Trigger = $trigger; Code = $rc }
}

function Set-TaskEnabled($t, [bool]$enable) {
  # 1) 计划任务 COM 接口（不依赖 schtasks 输出、不受本地化影响）
  try {
    $svc = New-Object -ComObject Schedule.Service
    $svc.Connect()
    $task = $svc.GetFolder('\').GetTask($t.Task)
    $task.Enabled = $enable
    return $true
  } catch { }

  # 2) 兜底：schtasks
  $flag = if ($enable) { '/ENABLE' } else { '/DISABLE' }
  return ((Invoke-Quiet "schtasks /Change /TN $($t.Task) $flag") -eq 0)
}

function Start-Run($t) {
  Start-Process -FilePath 'powershell.exe' -ArgumentList @(
    '-NoProfile', '-ExecutionPolicy', 'Bypass', '-WindowStyle', 'Hidden', '-File', "`"$($t.Script)`"", '-Now'
  ) -WindowStyle Hidden
}

function Remove-TaskElevated($t) {
  $cmd = "schtasks /Delete /TN $($t.Task) /F; schtasks /Delete /TN $($t.Retry) /F"
  Start-Process -FilePath 'powershell.exe' `
    -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-WindowStyle', 'Hidden', '-Command', $cmd) `
    -Verb RunAs -Wait
}

# ---------------- 首次安装 ----------------
if ($AutoInstall) {
  foreach ($t in $Targets) {
    $cfg = Get-Config $t
    if (-not (Test-Path -LiteralPath $t.Config)) { Save-Config $t $cfg.Time $cfg.JitterSeconds }
    [void](Ensure-Task $t $cfg.Time $cfg.JitterSeconds)
  }
}

# ---------------- 自检 ----------------
if ($SelfTest) {
  foreach ($t in $Targets) {
    $b = Get-RunBlocks $t.Log $t.Name
    $cfg = Get-Config $t
    $ti = Get-TaskInfo $t
    "{0}: 运行块={1} 配置={2}±{3}s 触发={4} 任务={5}" -f $t.Name, $b.Count, $cfg.Time, $cfg.JitterSeconds,
      (Get-TriggerTime $cfg.Time $cfg.JitterSeconds), $(if ($ti) { "enabled=$($ti.Enabled)" } else { '<无>' })
  }
  exit 0
}

# ---------------- 界面 ----------------
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$script:reallyExit = $false
$script:mutex = $null
# 测试模式（SelfTest/SmokeTest/BuildOnly）不抢单实例锁，便于在控制台运行时做自检
if (-not ($SelfTest -or $SmokeTest -or $BuildOnly)) {
  try {
    $mutexName = if ($env:WB_GUI_TEST -eq '1') { 'Local\WorkBuddyCheckinGUI_TEST' } else { 'Local\WorkBuddyCheckinGUI' }
    $script:mutex = New-Object System.Threading.Mutex($false, $mutexName)
  if (-not $script:mutex.WaitOne(0)) {
    [void][System.Windows.Forms.MessageBox]::Show('控制台已经在运行了，请看右下角托盘图标。', '提示')
    exit 0
  }
} catch { $script:mutex = $null }
}

$font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)
$form = New-Object System.Windows.Forms.Form
$form.Text = 'WorkBuddy / 豆包 每日签到控制台'
$form.Size = New-Object System.Drawing.Size(1200, 780)
$form.StartPosition = 'CenterScreen'
$form.Font = $font
$form.BackColor = [System.Drawing.Color]::FromArgb(246, 247, 249)

$appIconPath = Join-Path $IconDir 'app.ico'
if (Test-Path -LiteralPath $appIconPath) {
  try { $form.Icon = New-Object System.Drawing.Icon $appIconPath } catch { $form.Icon = [System.Drawing.SystemIcons]::Application }
} else { $form.Icon = [System.Drawing.SystemIcons]::Application }

# ---------- 每个目标一个面板 ----------
$panels = @{}
$x = 12
foreach ($t in $Targets) {
  $grp = New-Object System.Windows.Forms.GroupBox
  $grp.Text = " $($t.Name) "
  $grp.SetBounds($x, 10, 578, 196)
  $grp.Anchor = 'Top,Left'

  $lblBig = New-Object System.Windows.Forms.Label
  $lblBig.SetBounds(14, 24, 300, 34)
  $lblBig.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 15, [System.Drawing.FontStyle]::Bold)
  $lblBig.Text = '—'

  $lblSub = New-Object System.Windows.Forms.Label
  $lblSub.SetBounds(16, 60, 540, 20)
  $lblSub.ForeColor = [System.Drawing.Color]::FromArgb(90, 90, 90)
  $lblSub.Text = ''

  $lblTask = New-Object System.Windows.Forms.Label
  $lblTask.SetBounds(330, 16, 230, 40)
  $lblTask.TextAlign = 'TopRight'
  $lblTask.Text = ''

  $lblTime = New-Object System.Windows.Forms.Label
  $lblTime.Text = '时间'
  $lblTime.SetBounds(14, 90, 34, 22)

  $dtp = New-Object System.Windows.Forms.DateTimePicker
  $dtp.Format = 'Time'; $dtp.ShowUpDown = $true
  $dtp.SetBounds(50, 86, 84, 26)
  # 创建时就按配置赋值（避免 Refresh 未跑到时显示“当前时间”）
  try {
    $initCfg = Get-Config $t
    $initTs = [timespan]::Zero
    if ([timespan]::TryParse([string]$initCfg.Time, [ref]$initTs)) {
      $dtp.Value = [datetime]::Today.Add($initTs)
    } else {
      $dtp.Value = [datetime]::Today.Add([timespan]::Parse($t.DefTime))
    }
  } catch {
    try { $dtp.Value = [datetime]::Today.Add([timespan]::Parse($t.DefTime)) } catch { }
  }

  $lblJit = New-Object System.Windows.Forms.Label
  $lblJit.Text = '±'
  $lblJit.SetBounds(140, 90, 16, 22)

  $numJit = New-Object System.Windows.Forms.NumericUpDown
  $numJit.SetBounds(158, 86, 58, 26)
  $numJit.Minimum = 0; $numJit.Maximum = 600; $numJit.Value = $t.DefJitter

  $lblSec = New-Object System.Windows.Forms.Label
  $lblSec.Text = '秒'
  $lblSec.SetBounds(220, 90, 20, 22)

  $btnSave = New-Object System.Windows.Forms.Button
  $btnSave.Text = '保存设置'; $btnSave.SetBounds(248, 85, 82, 28)

  $btnRun = New-Object System.Windows.Forms.Button
  $btnRun.Text = '立即执行'; $btnRun.SetBounds(336, 85, 82, 28)

  $btnEnable = New-Object System.Windows.Forms.Button
  $btnEnable.Text = '开启自动'; $btnEnable.SetBounds(14, 126, 96, 30)

  $btnDisable = New-Object System.Windows.Forms.Button
  $btnDisable.Text = '关闭自动'; $btnDisable.SetBounds(116, 126, 96, 30)

  $btnFix = New-Object System.Windows.Forms.Button
  $btnFix.Text = '修复权限'; $btnFix.SetBounds(218, 126, 96, 30)

  $lblHint = New-Object System.Windows.Forms.Label
  $lblHint.SetBounds(322, 130, 244, 22)
  $lblHint.ForeColor = [System.Drawing.Color]::FromArgb(140, 140, 140)
  $lblHint.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 8)
  $lblHint.Text = '关闭窗口=缩到托盘'

  $grp.Controls.AddRange(@($lblBig, $lblSub, $lblTask, $lblTime, $dtp, $lblJit, $numJit, $lblSec, $btnSave, $btnRun, $btnEnable, $btnDisable, $btnFix, $lblHint))
  $form.Controls.Add($grp)

  $panels[$t.Key] = @{
    Group = $grp; Big = $lblBig; Sub = $lblSub; Task = $lblTask
    Dtp = $dtp; Jit = $numJit; Save = $btnSave; Run = $btnRun
    Enable = $btnEnable; Disable = $btnDisable; Fix = $btnFix
  }
  $x += 590
}

# ---------- 历史 ----------
$lblHist = New-Object System.Windows.Forms.Label
$lblHist.Text = '历史记录（最近 14 天 · 两个来源）'
$lblHist.SetBounds(14, 214, 400, 20)
$form.Controls.Add($lblHist)

$lv = New-Object System.Windows.Forms.ListView
$lv.View = 'Details'; $lv.FullRowSelect = $true; $lv.GridLines = $false
$lv.SetBounds(12, 236, 1160, 250)
$lv.Anchor = 'Top,Left,Right'
[void]$lv.Columns.Add('来源', 90)
[void]$lv.Columns.Add('日期', 100)
[void]$lv.Columns.Add('结果', 70)
[void]$lv.Columns.Add('签到时间', 80)
[void]$lv.Columns.Add('运行次数', 70)
[void]$lv.Columns.Add('说明', 720)
$form.Controls.Add($lv)

# ---------- 日志 ----------
$lblLog = New-Object System.Windows.Forms.Label
$lblLog.Text = '日志预览'
$lblLog.SetBounds(14, 491, 62, 26)
$lblLog.TextAlign = 'MiddleLeft'
$form.Controls.Add($lblLog)

$cboFilter = New-Object System.Windows.Forms.ComboBox
$cboFilter.DropDownStyle = 'DropDownList'
$cboFilter.SetBounds(80, 491, 130, 26)
[void]$cboFilter.Items.AddRange(@('全部', 'WorkBuddy', '豆包'))
$cboFilter.SelectedIndex = 0
$form.Controls.Add($cboFilter)

$lblUpdated = New-Object System.Windows.Forms.Label
$lblUpdated.SetBounds(220, 491, 700, 26)
$lblUpdated.TextAlign = 'MiddleLeft'
$lblUpdated.ForeColor = [System.Drawing.Color]::FromArgb(140, 140, 140)
$lblUpdated.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 8)
$lblUpdated.Text = ''
$form.Controls.Add($lblUpdated)

$txtLog = New-Object System.Windows.Forms.TextBox
$txtLog.Multiline = $true; $txtLog.ReadOnly = $true; $txtLog.ScrollBars = 'Vertical'
$txtLog.SetBounds(12, 522, 1160, 196)
$txtLog.Anchor = 'Top,Left,Right,Bottom'
$txtLog.Font = New-Object System.Drawing.Font('Consolas', 8.5)
$txtLog.BackColor = [System.Drawing.Color]::White
$form.Controls.Add($txtLog)

# ---------- 托盘 ----------
$trayIconOn = Join-Path $IconDir 'tray-on.ico'
$trayIconOff = Join-Path $IconDir 'tray-off.ico'
$tray = New-Object System.Windows.Forms.NotifyIcon
$tray.Text = 'WorkBuddy / 豆包 每日签到'
$tray.Icon = if (Test-Path -LiteralPath $trayIconOff) {
  try { New-Object System.Drawing.Icon $trayIconOff } catch { [System.Drawing.SystemIcons]::Application }
} else { [System.Drawing.SystemIcons]::Application }
$tray.Visible = $true

$menu = New-Object System.Windows.Forms.ContextMenuStrip
$miOpen = New-Object System.Windows.Forms.ToolStripMenuItem
$miOpen.Text = '打开控制台'
$miRunW = New-Object System.Windows.Forms.ToolStripMenuItem
$miRunW.Text = '立即签到 WorkBuddy'
$miRunD = New-Object System.Windows.Forms.ToolStripMenuItem
$miRunD.Text = '立即签到 豆包'
$miSep = New-Object System.Windows.Forms.ToolStripSeparator
$miExit = New-Object System.Windows.Forms.ToolStripMenuItem
$miExit.Text = '退出（并关闭全部自动签到）'
[void]$menu.Items.AddRange(@($miOpen, $miRunW, $miRunD, $miSep, $miExit))
$tray.ContextMenuStrip = $menu

# ---------------- 刷新 ----------------
function Refresh-All {
  $allRows = @()
  $anyEnabled = $false

  foreach ($t in $Targets) {
    $p = $panels[$t.Key]
    $cfg = Get-Config $t
    if (-not $p.Dtp.Focused) { try { $p.Dtp.Value = [datetime]::Today.Add([timespan]::Parse($cfg.Time)) } catch { } }
    if (-not $p.Jit.Focused) { $p.Jit.Value = [int]$cfg.JitterSeconds }

    $ti = Get-TaskInfo $t
    if ($ti) {
      if ($ti.Enabled) {
        $p.Task.Text = "任务：已启用`n$($cfg.Time) ±$($cfg.JitterSeconds)s"
        $p.Task.ForeColor = [System.Drawing.Color]::FromArgb(0, 130, 80)
        $anyEnabled = $true
      } else {
        $p.Task.Text = "任务：已停用`n$($cfg.Time)"
        $p.Task.ForeColor = [System.Drawing.Color]::FromArgb(180, 60, 60)
      }
      $p.Enable.Enabled = -not $ti.Enabled
      $p.Disable.Enabled = $ti.Enabled
    } else {
      $p.Task.Text = '任务：未安装'
      $p.Task.ForeColor = [System.Drawing.Color]::FromArgb(180, 60, 60)
      $p.Enable.Enabled = $true; $p.Disable.Enabled = $false
    }

    $blocks = Get-RunBlocks $t.Log $t.Name
    $rows = Get-DailySummary $blocks
    $allRows += $rows

    $today = (Get-Date).ToString('yyyy-MM-dd')
    $row = $rows | Where-Object { $_.Date -eq $today } | Select-Object -First 1
    if (-not $row) {
      $p.Big.Text = '⏳ 今日尚未签到'; $p.Big.ForeColor = [System.Drawing.Color]::FromArgb(90, 90, 90)
      $p.Sub.Text = '今天还没有运行记录'
    } elseif ($row.Status -eq '已领取') {
      $p.Big.Text = '✅ 今日已签到'; $p.Big.ForeColor = [System.Drawing.Color]::FromArgb(0, 140, 90)
      $p.Sub.Text = "时间 $($row.Time) · $($row.Detail)"
    } else {
      $p.Big.Text = '⚠️ 今日签到失败'; $p.Big.ForeColor = [System.Drawing.Color]::FromArgb(190, 90, 0)
      $p.Sub.Text = "$($row.Time) · $($row.Detail)"
    }
  }

  $tray.Text = 'WorkBuddy / 豆包 签到 · ' + $(if ($anyEnabled) { '自动已开启' } else { '自动已关闭' })
  try {
    $iconPath = if ($anyEnabled) { $trayIconOn } else { $trayIconOff }
    if (Test-Path -LiteralPath $iconPath) { $tray.Icon = New-Object System.Drawing.Icon $iconPath }
  } catch { }

  # 历史表：两个来源合并，按日期倒序穿插展示（同一天内 WorkBuddy 在前）
  $lv.BeginUpdate(); $lv.Items.Clear()
  $merged = @($allRows | Sort-Object `
      @{ Expression = { $_.Date }; Descending = $true }, `
      @{ Expression = { $_.Source }; Descending = $false } | Select-Object -First 28)
  foreach ($r in $merged) {
    $it = New-Object System.Windows.Forms.ListViewItem($r.Source)
    [void]$it.SubItems.Add($r.Date)
    [void]$it.SubItems.Add($r.Status)
    [void]$it.SubItems.Add($r.Time)
    [void]$it.SubItems.Add([string]$r.Runs)
    [void]$it.SubItems.Add($r.Detail)
    if ($r.Status -eq '已领取') { $it.ForeColor = [System.Drawing.Color]::FromArgb(0, 120, 80) }
    elseif ($r.Status -eq '失败') { $it.ForeColor = [System.Drawing.Color]::FromArgb(180, 60, 60) }
    [void]$lv.Items.Add($it)
  }
  $lv.EndUpdate()

  # 日志预览
  $sel = $cboFilter.SelectedItem
  $parts = @()
  foreach ($t in $Targets) {
    if ($sel -ne '全部' -and $sel -ne $t.Name) { continue }
    if (Test-Path -LiteralPath $t.Log) {
      $tail = Get-Content -LiteralPath $t.Log -Encoding UTF8 -Tail 40
      $parts += ("===== {0} =====" -f $t.Name)
      $parts += $tail
    }
  }
  $txtLog.Text = ($parts -join "`r`n")
  $txtLog.SelectionStart = $txtLog.Text.Length
  $txtLog.ScrollToCaret()
  $lblUpdated.Text = '最后刷新 ' + (Get-Date -Format 'HH:mm:ss') + ' · 每 15 秒自动刷新'
}

# ---------------- 事件绑定 ----------------
foreach ($t in $Targets) {
  $p = $panels[$t.Key]
  $tk = $t.Key

  $p.Save.Add_Click({
    $tt = Get-Target $tk; $pp = $panels[$tk]
    $time = $pp.Dtp.Value.ToString('HH:mm'); $jit = [int]$pp.Jit.Value

    # 时间冲突检查：两个目标不能设成同一时刻
    $wb = Get-Target 'workbuddy'; $db = Get-Target 'doubao'
    $wbCfg = Get-Config $wb; $dbCfg = Get-Config $db
    $newWb = if ($tt.Key -eq 'workbuddy') { $time } else { $wbCfg.Time }
    $newDb = if ($tt.Key -eq 'doubao') { $time } else { $dbCfg.Time }

    $saveTime = $time
    if ($newWb -eq $newDb) {
      # 后边那个（豆包）延后半小时
      $fixedDb = ([datetime]::ParseExact($newWb, 'HH:mm', $null)).AddMinutes(30).ToString('HH:mm')
      [void][System.Windows.Forms.MessageBox]::Show(
        "两个签到时间不能相同（都是 $newWb）。`n已自动把「$($db.Name)」调整为 $fixedDb。", '时间冲突')
      $dbJit = [int]$dbCfg.JitterSeconds
      Save-Config $db $fixedDb $dbJit
      [void](Ensure-Task $db $fixedDb $dbJit)
      try { $panels[$db.Key].Dtp.Value = [datetime]::Today.Add([timespan]::Parse($fixedDb)) } catch { }
      if ($tt.Key -eq 'doubao') { $saveTime = $fixedDb }
    }

    Save-Config $tt $saveTime $jit
    $res = Ensure-Task $tt $saveTime $jit
    if ($res.Ok) {
      [void][System.Windows.Forms.MessageBox]::Show("已保存：$($tt.Name) 每天 $saveTime（触发 $($res.Trigger)）", '已保存')
    } else {
      [void][System.Windows.Forms.MessageBox]::Show("保存失败（退出码 $($res.Code)）。若提示拒绝访问，请点「修复权限」。", '错误')
    }
    Refresh-All
  }.GetNewClosure())

  $p.Run.Add_Click({ $tt = Get-Target $tk; Start-Run $tt }.GetNewClosure())

  $p.Enable.Add_Click({
    $tt = Get-Target $tk
    $ok = Set-TaskEnabled $tt $true
    Start-Sleep -Milliseconds 500
    Refresh-All
    $now = Get-TaskInfo $tt
    if (-not $ok -or ($now -and -not $now.Enabled)) {
      [void][System.Windows.Forms.MessageBox]::Show(
        "开启未生效。`n若任务是以管理员身份创建的，请点「修复权限」后再试。", '提示')
    }
  }.GetNewClosure())

  $p.Disable.Add_Click({
    $tt = Get-Target $tk
    if (Set-TaskEnabled $tt $false) { Refresh-All } else {
      [void][System.Windows.Forms.MessageBox]::Show('关闭失败。', '错误')
    }
  }.GetNewClosure())

  $p.Fix.Add_Click({
    $tt = Get-Target $tk; $pp = $panels[$tk]
    $r = [System.Windows.Forms.MessageBox]::Show(
      "将用管理员权限删除 $($tt.Name) 的计划任务，再用普通权限重建。`n继续吗？", '修复权限',
      [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question)
    if ($r -ne 'Yes') { return }
    try {
      Remove-TaskElevated $tt
      Start-Sleep -Milliseconds 800
      $cfg = Get-Config $tt
      $res = Ensure-Task $tt $cfg.Time $cfg.JitterSeconds
      if ($res.Ok) { [void][System.Windows.Forms.MessageBox]::Show('已重建计划任务。', '完成') }
      else { [void][System.Windows.Forms.MessageBox]::Show("重建失败（$($res.Code)）。", '错误') }
    } catch { [void][System.Windows.Forms.MessageBox]::Show('提权被取消：' + $_.Exception.Message, '修复权限') }
    Refresh-All
  }.GetNewClosure())
}

$cboFilter.Add_SelectedIndexChanged({ try { Refresh-All } catch { } })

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
$miRunW.Add_Click({ Start-Run (Get-Target 'workbuddy') })
$miRunD.Add_Click({ Start-Run (Get-Target 'doubao') })
$tray.Add_DoubleClick({ Show-Panel })

$miExit.Add_Click({
  $script:reallyExit = $true
  foreach ($t in $Targets) {
    [void](Set-TaskEnabled $t $false)
    [void](Invoke-Quiet "schtasks /Delete /TN $($t.Retry) /F")
  }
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
  foreach ($t in $Targets) {
    $p = $panels[$t.Key]
    "{0}: big={1} | sub={2} | task={3}" -f $t.Name, $p.Big.Text, $p.Sub.Text, ($p.Task.Text -replace "`r?`n", ' / ')
  }
  foreach ($t in $Targets) {
    "dtp[{0}] = {1}" -f $t.Name, $panels[$t.Key].Dtp.Value.ToString('HH:mm')
  }
  "histRows=$($lv.Items.Count) logChars=$($txtLog.Text.Length)"
  exit 0
}

try {
  [System.Windows.Forms.Application]::Run($form)
} finally {
  try { $tray.Visible = $false; $tray.Dispose() } catch { }
  if ($script:mutex) { try { $script:mutex.ReleaseMutex() } catch { } }
}
