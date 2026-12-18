<#
  豆包 每日签到 - 本地自动化脚本
  流程（实测坐标，2026-12-09 豆包 V 版）：
    唤出窗口：悬浮球(52x52 TOPMOST 靠右) 右键 -> OCR 菜单 -> 「打开豆包窗口」
    签到：账号区(左下) -> 「免费用豆包工作」 -> 右侧网页面板 -> 滚动 OCR -> 「立即签到」
    校验：OCR「签到成功」/「已签到」
  用法：
    powershell -NoProfile -ExecutionPolicy Bypass -File app\doubao-checkin.ps1 [-DryRun] [-Force] [-Now] [-Retry N]
  退出码：0 成功/已领取  1 启动失败  3 无法置前  4 识别失败  5 领取失败
#>
[CmdletBinding()]
param([switch]$DryRun, [switch]$Force, [switch]$Now, [int]$Retry = 0)

$ScriptDir  = Split-Path -Parent $MyInvocation.MyCommand.Path
$RootDir    = Split-Path -Parent $ScriptDir
$DataDir    = Join-Path $RootDir 'data'
$DebugDir   = Join-Path $DataDir 'debug'
$LogFile    = Join-Path $DataDir 'doubao.log'
$ConfigFile = Join-Path $ScriptDir 'doubao.json'
$script:ExePath = $null   # 运行时动态定位，不再写死
$TaskName   = 'DoubaoDailyCheckin'
$RetryTask  = 'DoubaoRetry'
$MaxRetry   = 3

foreach ($d in @($DataDir, $DebugDir)) {
  if (-not (Test-Path -LiteralPath $d)) { New-Item -ItemType Directory -Path $d -Force | Out-Null }
}

. "$ScriptDir\lib\common.ps1"

$script:LogFile = $LogFile

function Get-Config { Get-SignConfig -Path $ConfigFile -DefTime '09:30' -DefJitter 60 }
# 菜单项「免费用豆包工作」的 OCR 容错匹配：实测会被读成「击兔0包工作」等
function Find-DoubaoMenuItem($lines) {
  $strict = Find-Line $lines @('免', '豆包', '工')
  if ($strict) { return $strict }
  $best = $null; $bestScore = 0
  foreach ($ln in $lines) {
    $n = [string]$ln.Norm
    if (-not $n -or $n.Length -gt 12) { continue }
    if ($n -match '订阅|登录|账号|退出|设置|更新|帮助|外观|升级|签到|额度') { continue }
    $score = 0
    foreach ($ch in @('免', '费', '用', '豆', '包', '工', '作')) { if ($n.Contains($ch)) { $score++ } }
    if ($score -ge 3 -and $bestScore -lt $score) { $bestScore = $score; $best = $ln }
  }
  return $best
}

# 菜单是否已展开（靠其它菜单项判断）——用于避免重复点击账号区把菜单关掉
function Test-MenuOpen($lines) {
  foreach ($ln in $lines) {
    $n = [string]$ln.Norm
    if (-not $n -or $n.Length -gt 14) { continue }
    if ($n -match '订阅|登录|添加账号|退出|外观设置|检查更新|帮助与更多') { return $true }
  }
  return $false
}
function Get-AppWindow {
  $h = [WB]::FindByTitleContains('豆包', 600, 400)
  if ($h -ne [IntPtr]::Zero) { return $h }
  return [IntPtr]::Zero
}

# 通过悬浮球右键菜单唤出主窗口
function Show-MainWindow {
  $ball = [WB]::FindFloatBall(40, 90, 120)
  if ($ball -eq [IntPtr]::Zero) { Write-Log '找不到豆包悬浮球' 'WARN'; return $false }

  $r = New-Object WB+RECT
  [void][WB]::GetWindowRect($ball, [ref]$r)
  $cx = [int](($r.Left + $r.Right) / 2); $cy = [int](($r.Top + $r.Bottom) / 2)
  Write-Log ("悬浮球 ({0},{1})，右键唤出菜单" -f $cx, $cy)

  [WB]::Esc()
  Start-Sleep -Milliseconds 150
  [void][WB]::ForceForeground($ball)
  [WB]::RightClickAt($cx, $cy)
  Start-Sleep -Milliseconds 1200

  # 菜单在球的左上方，取一块覆盖区域
  $mx = $cx - 240; $my = $cy - 300; $mw = 300; $mh = 340
  $lines = Get-OcrRegion $mx $my $mw $mh
  $hit = Find-Line $lines @('打开', '豆包')
  if (-not $hit) { $hit = Find-Line $lines @('豆包', '窗') }
  if (-not $hit) { $hit = Find-Line $lines @('打', '包') }
  if (-not $hit) { $hit = Find-Line $lines @('豆', '窗') }
  if (-not $hit -and $lines.Count -gt 0) {
    $hit = ($lines | Sort-Object CY | Select-Object -First 1)
    Write-Log "菜单首项回退匹配：$($hit.Norm)" 'WARN'
  }
  if (-not $hit) {
    [void](Save-DebugShot $mx $my $mw $mh 'menu' $DebugDir)
    Write-Log '菜单里没识别到「打开豆包窗口」' 'ERROR'
    [WB]::Esc()
    return $false
  }

  Write-Log ("点击菜单项「{0}」({1},{2})" -f $hit.Norm, $hit.CX, $hit.CY)
  [WB]::ClickAt($hit.CX, $hit.CY)
  Start-Sleep -Milliseconds 1200

  for ($i = 0; $i -lt 12; $i++) {
    if (Get-AppWindow -ne [IntPtr]::Zero) { Write-Log ("主窗口已出现（约 {0}s）" -f ($i + 1)); return $true }
    Start-Sleep -Seconds 1
  }
  return $false
}

# 动态定位豆包可执行文件（配置里可显式指定 ExePath 覆盖）
function Get-ExePath {
  if ($script:ExePath) { return $script:ExePath }

  $cfg = Get-Config
  $cfgExe = $null
  if ($cfg.PSObject.Properties.Name -contains 'ExePath') { $cfgExe = $cfg.ExePath }
  if ($cfgExe -and (Test-PathSafe $cfgExe)) {
    $script:ExePath = $cfgExe
    Write-Log ("使用配置中的 ExePath：{0}" -f $script:ExePath)
    return $script:ExePath
  }

  $r = Resolve-ExePath -ProcessName 'Doubao' -NameHints @('豆包', 'Doubao') -ExeNames @('Doubao.exe') -CommonDirs @(
    (Join-Path $env:LOCALAPPDATA 'Doubao\Application'),
    (Join-Path $env:LOCALAPPDATA 'Programs\Doubao'),
    (Join-Path $env:ProgramFiles 'Doubao')
  )
  if ($r) {
    $script:ExePath = $r.Path
    Write-Log ("定位到豆包：{0}（来源 {1}）" -f $r.Path, $r.Source)
    return $script:ExePath
  }
  Write-Log '未能定位豆包可执行文件，将只走悬浮球兜底' 'WARN'
  return $null
}

function Start-App {
  $exe = Get-ExePath
  if (-not $exe) { Write-Log '没有可用的 exe 路径，跳过启动' 'WARN'; return $false }
  Write-Log '豆包主窗口不可见，尝试启动 exe 唤醒（单实例激活）…'
  try { Start-Process -FilePath $exe -WorkingDirectory (Split-Path $exe) }
  catch { Write-Log "启动 exe 失败：$($_.Exception.Message)" 'WARN'; return $false }

  for ($i = 0; $i -lt 15; $i++) {
    Start-Sleep -Seconds 1
    $h = Get-AppWindow
    if ($h -ne [IntPtr]::Zero) {
      Write-Log ("exe 唤醒成功（约 {0}s）" -f ($i + 1))
      return $true
    }
  }
  Write-Log '启动 exe 后 15 秒内未出现主窗口' 'WARN'
  return $false
}

function Register-Retry($nextRetry) {
  Register-RetryTask -ScriptPath (Join-Path $ScriptDir 'doubao-checkin.ps1') -RetryTask $RetryTask `
    -NextRetry $nextRetry -MaxRetry $MaxRetry -DryRun:$DryRun
}
# ---------------- 主流程 ----------------
$cfg = Get-Config
Write-Log "=== 开始$(if($DryRun){'（DryRun）'}) Retry=$Retry Now=$Now ==="

if (-not $Now -and -not $DryRun -and $Retry -eq 0 -and $cfg.JitterSeconds -gt 0) {
  Wait-Jitter $cfg.Time ([int]$cfg.JitterSeconds)
}

$prevFg = [WB]::GetForegroundWindow()

$hwnd = Get-AppWindow
if ($hwnd -eq [IntPtr]::Zero) {
  if ($DryRun) { Write-Log '豆包未运行（DryRun 不启动）' 'WARN'; exit 2 }
  $ok = Start-App
  if (-not $ok) { $ok = Show-MainWindow }
  if (-not $ok) { Write-Log '无法唤出豆包主窗口' 'ERROR'; Register-Retry ($Retry + 1); exit 1 }
  $hwnd = Get-AppWindow
  if ($hwnd -eq [IntPtr]::Zero) {
    Start-Sleep -Seconds 2
    $hwnd = Get-AppWindow
    if ($hwnd -eq [IntPtr]::Zero) { Write-Log '唤出后仍找不到主窗口' 'ERROR'; Register-Retry ($Retry + 1); exit 1 }
  }
}

if (-not [WB]::ForceForeground($hwnd)) {
  # 判定可能误报（应用把焦点给了同进程其它窗口）：继续，靠后续 OCR 验证是否真的可操作
  Write-Log '置前判定为 false，继续尝试操作（以 OCR 结果为准）' 'WARN'
  Start-Sleep -Milliseconds 400
}

# 等窗口尺寸稳定（刚弹出时可能是 0x0）
$r = New-Object WB+RECT
$W = 0; $H = 0
for ($wi = 0; $wi -lt 20; $wi++) {
  [void][WB]::GetWindowRect($hwnd, [ref]$r)
  $W = $r.Right - $r.Left; $H = $r.Bottom - $r.Top
  if ($W -gt 400 -and $H -gt 300) { break }
  if ($wi -eq 0) { Write-Log ("窗口尺寸为 {0}x{1}，等待渲染…" -f $W, $H) 'WARN' }
  Start-Sleep -Milliseconds 300
  $h2 = Get-AppWindow
  if ($h2 -ne [IntPtr]::Zero) { $hwnd = $h2 }
}
if ($W -le 400 -or $H -le 300) {
  Write-Log ("窗口尺寸异常 {0}x{1}，本轮放弃" -f $W, $H) 'ERROR'
  Register-Retry ($Retry + 1)
  exit 4
}
[void][WB]::GetWindowRect($hwnd, [ref]$r)
$W = $r.Right - $r.Left; $H = $r.Bottom - $r.Top
Write-Log ("窗口 {0},{1} 尺寸 {2}x{3}" -f $r.Left, $r.Top, $W, $H)

[WB]::Esc()
Start-Sleep -Milliseconds 200

# 1) 点账号区（左下）；第一次点击常只唤起焦点，必要时再点一次
$accX = $r.Left + 60; $accY = $r.Top + $H - 42
$menuRegion = @{ X1 = $r.Left; X2 = $r.Left + 320; Y1 = $r.Top + $H - 380; Y2 = $r.Top + $H }

# 预热点击：Chromium 窗口从非激活变为激活时，第一次点击会被吞掉
[WB]::ClickAt(($r.Left + 120), ($r.Top + 46))
Start-Sleep -Milliseconds 300

$hit = $null
for ($try = 1; $try -le 2; $try++) {
  [WB]::ClickAt($accX, $accY)
  Start-Sleep -Milliseconds 800
  Write-Log ("点击账号区 ({0},{1})，第 {2} 次" -f $accX, $accY, $try)

  for ($mi = 0; $mi -lt 3; $mi++) {
    $lines = Get-OcrRegion $menuRegion.X1 $menuRegion.Y1 ($menuRegion.X2 - $menuRegion.X1) ($menuRegion.Y2 - $menuRegion.Y1)
    $hit = Find-DoubaoMenuItem $lines
    if ($hit) { break }
    Start-Sleep -Milliseconds 350
  }
  if ($hit) { break }
  # 菜单其实已展开（能识别到其它菜单项）→ 绝不能再点账号区，否则会把菜单关掉
  if (Test-MenuOpen $lines) {
    Write-Log '菜单已展开但未匹配到目标项，不再重复点击账号区（避免关闭菜单）' 'WARN'
    break
  }
}

if ($hit) {
  Write-Log ("找到「{0}」({1},{2})" -f $hit.Norm, $hit.CX, $hit.CY)
  $clickX = $hit.CX; $clickY = $hit.CY
} else {
  $clickX = $r.Left + 101; $clickY = $accY - 187
  # 留一张菜单区截图，便于以后排查 OCR 为什么没认出来
  try { [void](Save-DebugShot $menuRegion.X1 $menuRegion.Y1 ($menuRegion.X2 - $menuRegion.X1) ($menuRegion.Y2 - $menuRegion.Y1) 'doubao-menu-fallback' $DebugDir) } catch { }
  Write-Log "未识别到菜单项，回退固定坐标 ($clickX,$clickY)" 'WARN'
}

[WB]::ClickAt($clickX, $clickY)
Start-Sleep -Milliseconds 1500
Write-Log '已点击「免费用豆包工作」，等待右侧面板'

# 3) 等右侧网页面板出现
$panel = @{ X1 = $r.Left + 640; X2 = $r.Right - 10; Y1 = $r.Top + 60; Y2 = $r.Bottom - 10 }
$panelReady = $false
for ($i = 0; $i -lt 15; $i++) {
  $pl = Get-OcrRegion $panel.X1 $panel.Y1 ($panel.X2 - $panel.X1) ($panel.Y2 - $panel.Y1)
  if ((Find-Line $pl @('签到')) -or (Find-Line $pl @('额度'))) { $panelReady = $true; break }
  Start-Sleep -Milliseconds 1000
}
Write-Log ("面板就绪：{0}" -f $panelReady)
if (-not $panelReady) {
  Write-Log '右侧未出现豆包工作面板（可能菜单没点中或页面未加载），本轮按失败处理' 'WARN'
}

# 3.5) 面板没就绪 -> 重走一次菜单流程
if (-not $panelReady) {
  Write-Log '右侧未出现工作面板，重试菜单流程一次' 'WARN'
  Start-Sleep -Seconds 1
  $hit2 = $null
  for ($try2 = 1; $try2 -le 2; $try2++) {
    [WB]::ClickAt($accX, $accY)
    Start-Sleep -Milliseconds 900
    $lines2 = Get-OcrRegion $menuRegion.X1 $menuRegion.Y1 ($menuRegion.X2 - $menuRegion.X1) ($menuRegion.Y2 - $menuRegion.Y1)
    $hit2 = Find-DoubaoMenuItem $lines2
    if ($hit2) { break }
    if (Test-MenuOpen $lines2) {
      Write-Log '重试：菜单已展开但未匹配到目标项，不再重复点击账号区' 'WARN'
      break
    }
  }
  if ($hit2) {
    [WB]::ClickAt($hit2.CX, $hit2.CY)
    Write-Log ("重试：点击「{0}」({1},{2})" -f $hit2.Norm, $hit2.CX, $hit2.CY)
  } else {
    [WB]::ClickAt(($r.Left + 101), ($accY - 187))
    Write-Log '重试：菜单仍未识别，使用兜底坐标' 'WARN'
  }
  for ($pi = 0; $pi -lt 12; $pi++) {
    Start-Sleep -Milliseconds 1000
    $pl2 = Get-OcrRegion $panel.X1 $panel.Y1 ($panel.X2 - $panel.X1) ($panel.Y2 - $panel.Y1)
    if ((Find-Line $pl2 @('签到')) -or (Find-Line $pl2 @('额度'))) { $panelReady = $true; break }
  }
  Write-Log ("重试后面板就绪：{0}" -f $panelReady)
}

# 4) 滚动 + OCR 找「立即签到」
$clicked = $false; $already = $false
$scrollX = $r.Left + 900; $scrollY = $r.Top + 500

$btnX = 0; $btnY = 0
for ($i = 0; $i -lt 6; $i++) {
  [WB]::Move($scrollX, $scrollY)
  Start-Sleep -Milliseconds 150
  $pl = Get-OcrRegion $panel.X1 $panel.Y1 ($panel.X2 - $panel.X1) ($panel.Y2 - $panel.Y1)

  # 严格匹配签到卡片行：短文本且以「每日签到」开头（避免把聊天正文误判成签到行）
  $row = $null
  foreach ($ln in $pl) {
    if ($ln.Norm.Length -le 12 -and $ln.Norm -match '^(每日签到|日签到|每日签到领)') { $row = $ln; break }
  }

  $signedText = Find-Line $pl @('已签到')

  if ($row) {
    # 行右侧的按钮区：有蓝色填充 = 「立即签到」；无蓝色 = 已签到（对勾）
    # 1) 优先用 OCR 文字定位按钮：与签到行同一水平带、位于右侧、短文本且含「签到」
    $btnLine = $null
    foreach ($ln in $pl) {
      if ($ln.Norm.Length -gt 8) { continue }
      if ($ln.Norm -notmatch '签到') { continue }
      if ($ln.Norm -match '^(每日签到|日签到)') { continue }
      if ([math]::Abs($ln.CY - $row.CY) -le 16 -and $ln.CX -gt ($row.CX + 100)) { $btnLine = $ln; break }
    }

    # 2) 文字没读到时的兜底：右侧实心蓝色按钮
    $bx = [int][math]::Max($row.X2 + 40, $row.CX + 150)
    $bxMax = [int]($panel.X2 - 25)
    $bw = [int]($bxMax - $bx)
    $by = [int]($row.CY - 18)
    $blue = $null
    if (-not $btnLine -and $bw -gt 50) { $blue = Get-BlueCentroid $bx $by $bw 36 300 }

    Write-Log ("第{0}屏：行「{1}」({2},{3}) 按钮区({4},{5},{6}) 蓝色={7} 已签到文字={8}" -f `
      ($i+1), $row.Norm, $row.CX, $row.CY, $bx, $by, $bw,
      $(if ($blue) { "$($blue.Count)px@($($blue.CX),$($blue.CY))" } else { '无' }),
      [bool]$signedText)

    if ($btnLine -or $blue) {
      if ($btnLine) { $btnX = $btnLine.CX; $btnY = $btnLine.CY; $src2 = "文字「$($btnLine.Norm)」" }
      else { $btnX = $blue.CX; $btnY = $blue.CY; $src2 = '蓝色按钮' }
      if ($DryRun) { Write-Log ("DryRun：检测到签到按钮（{0}），跳过点击" -f $src2) }
      else {
        [WB]::ClickAt($btnX, $btnY)
        Write-Log ("点击签到按钮 ({0},{1}) 依据：{2}" -f $btnX, $btnY, $src2)
        $clicked = $true
      }
      break
    }

    # 没有蓝色按钮，但存在签到行 -> 今天已签到（按钮变成对勾）
    $already = $true
    break
  }

  if ($signedText) { $already = $true; break }

  Write-Log ("第{0}屏：未找到每日签到行，向下滚动" -f ($i+1))
  [WB]::Wheel(-3)
  Start-Sleep -Milliseconds 900
}

# 5) 校验
$success = $false
if ($clicked) {
  # 点完后结果常常在列表更下方：边走边看（OCR -> 滚动 -> 再 OCR）
  for ($i = 0; $i -lt 5; $i++) {
    Start-Sleep -Milliseconds 700
    $vt = Get-OcrRegion $panel.X1 $panel.Y1 ($panel.X2 - $panel.X1) ($panel.Y2 - $panel.Y1)
    if (Find-Line $vt @('签到成功')) { $success = $true; Write-Log 'OCR 命中：签到成功'; break }
    if (Find-Line $vt @('已签到')) { $success = $true; Write-Log 'OCR 命中：已签到'; break }

    # 再看原签到行右侧是否已没有蓝色按钮（变成灰色对勾）
    $rowNow = $null
    foreach ($ln in $vt) {
      if ($ln.Norm.Length -le 12 -and $ln.Norm -match '^(每日签到|日签到|每日签到领)') { $rowNow = $ln; break }
    }
    if ($rowNow) {
      # 行右侧是否还存在「签到」按钮文字
      $btnNow = $null
      foreach ($ln in $vt) {
        if ($ln.Norm.Length -gt 8) { continue }
        if ($ln.Norm -notmatch '签到') { continue }
        if ($ln.Norm -match '^(每日签到|日签到)') { continue }
        if ([math]::Abs($ln.CY - $rowNow.CY) -le 16 -and $ln.CX -gt ($rowNow.CX + 100)) { $btnNow = $ln; break }
      }
      if ($btnNow) {
        Write-Log ("行右侧仍有按钮「{0}」，未成功" -f $btnNow.Norm) 'WARN'
      } else {
        $bx2 = [int][math]::Max($rowNow.X2 + 40, $rowNow.CX + 150)
        $bw2 = [int]([int]($panel.X2 - 25) - $bx2)
        $blue2 = if ($bw2 -gt 50) { Get-BlueCentroid $bx2 ([int]($rowNow.CY - 18)) $bw2 36 300 } else { $null }
        if (-not $blue2) { $success = $true; Write-Log '签到行右侧已无按钮（变成对勾），判定成功'; break }
      }
    }

    Write-Log ("验证第{0}次未命中，向下滚动继续看" -f ($i + 1))
    [WB]::Move($scrollX, $scrollY)
    Start-Sleep -Milliseconds 150
    [WB]::Wheel(-2)
  }
}

if ($success) {
  Write-Log '签到成功'
  Write-Log '=== 结束（success） ==='
  [void](Invoke-Quiet "schtasks /Delete /TN $RetryTask /F")
  if ($prevFg -ne [IntPtr]::Zero) { [void][WB]::ForceForeground($prevFg) }
  exit 0
}

if ($already) {
  Write-Log '今日已签到，无需操作'
  Write-Log '=== 结束（already-claimed） ==='
  [void](Invoke-Quiet "schtasks /Delete /TN $RetryTask /F")
  if ($prevFg -ne [IntPtr]::Zero) { [void][WB]::ForceForeground($prevFg) }
  exit 0
}

if ($DryRun) {
  Write-Log 'DryRun：未找到签到按钮，结束'
  Write-Log '=== 结束（dry-run） ==='
  if ($prevFg -ne [IntPtr]::Zero) { [void][WB]::ForceForeground($prevFg) }
  exit 4
}

[void](Save-DebugShot $panel.X1 $panel.Y1 ($panel.X2 - $panel.X1) ($panel.Y2 - $panel.Y1) 'doubao-nobtn' $DebugDir)
Write-Log '未找到「立即签到」，按保守策略判失败并重试' 'ERROR'
Register-Retry ($Retry + 1)
Write-Log '=== 结束（failed） ==='
if ($prevFg -ne [IntPtr]::Zero) { [void][WB]::ForceForeground($prevFg) }
exit 5
