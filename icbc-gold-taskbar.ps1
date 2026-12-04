#Requires -Version 5.1
<#
    工行积存金 · 任务栏小挂件
    数据源：工商银行网银公开行情接口
      POST https://mybank.icbc.com.cn/servlet/AsynGetDataServlet
      tranCode=A00622（积存金）
    配置：与脚本同目录的 icbc-gold-taskbar.json，保存刷新间隔与预警线。
    用法：
      powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\icbc-gold-taskbar.ps1
      -Test 参数只取一次行情并打印，不启动界面。
      -SelfTest 构建界面并取一次行情后退出，用于自检。
#>
param([switch]$Test, [switch]$SelfTest, [double]$SelfTestLast = -1, [switch]$SelfTestTrend, [switch]$SelfTestReset)

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 -bor [Net.SecurityProtocolType]::Tls11 -bor [Net.SecurityProtocolType]::Tls

$Script:Url = 'https://mybank.icbc.com.cn/servlet/AsynGetDataServlet'
$Script:Referer = 'https://mybank.icbc.com.cn/icbc/newperbank/perbank3/gold/goldaccrual_query_out.jsp'
$Script:ScriptPath = $MyInvocation.MyCommand.Path
$Script:ConfigPath = Join-Path (Split-Path $Script:ScriptPath -Parent) 'icbc-gold-taskbar.json'
$Script:LastPrice = $null
$Script:DragControlCount = 0
$Script:TrendCells = @($null) * 10
$Script:TrendCount = 0
$trendCellPanels = @()
$Script:IntervalItems = @()
$Script:BorderColor = [Drawing.Color]::FromArgb(72, 72, 84)
$Script:AlertState = 'none'
$Script:AlertFlag = ''

function Load-Config {
    $cfg = [pscustomobject]@{
        IntervalMs = 60000
        HighAlert = $null; LowAlert = $null
        HighAlertOn = $true; LowAlertOn = $true
        Locked = $false; PosX = $null; PosY = $null
    }
    if ([System.IO.File]::Exists($Script:ConfigPath)) {
        try {
            $json = [System.IO.File]::ReadAllText($Script:ConfigPath, [Text.Encoding]::UTF8)
            $raw = $json | ConvertFrom-Json
            if ($null -ne $raw.IntervalMs) {
                $interval = [int]$raw.IntervalMs
                if ($interval -in @(10000, 30000, 60000)) { $cfg.IntervalMs = $interval }
            }
            if ($null -ne $raw.HighAlert) { $cfg.HighAlert = [double]$raw.HighAlert }
            if ($null -ne $raw.LowAlert) { $cfg.LowAlert = [double]$raw.LowAlert }
            # 开关独立于数值保存；旧配置没有该字段时保持默认 true（预警线默认开启）
            if ($null -ne $raw.HighAlertOn) { $cfg.HighAlertOn = [bool]$raw.HighAlertOn }
            if ($null -ne $raw.LowAlertOn) { $cfg.LowAlertOn = [bool]$raw.LowAlertOn }
            if ($null -ne $raw.Locked) { $cfg.Locked = [bool]$raw.Locked }
            if ($null -ne $raw.PosX) { $cfg.PosX = [int]$raw.PosX }
            if ($null -ne $raw.PosY) { $cfg.PosY = [int]$raw.PosY }
        } catch { }
    }
    $cfg
}

function Save-Config {
    $json = $Script:Config | ConvertTo-Json -Compress
    [System.IO.File]::WriteAllText($Script:ConfigPath, $json, (New-Object System.Text.UTF8Encoding($false)))
}

$Script:Config = Load-Config

function Get-IcbcAccumulationGold {
    $req = [System.Net.HttpWebRequest]::Create($Script:Url)
    $req.Method = 'POST'
    $req.ContentType = 'application/x-www-form-urlencoded; charset=UTF-8'
    $req.Referer = $Script:Referer
    $req.UserAgent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'
    $req.Timeout = 15000
    $req.ReadWriteTimeout = 15000
    $body = [Text.Encoding]::UTF8.GetBytes('tranCode=A00622')
    $req.ContentLength = $body.Length
    $stream = $req.GetRequestStream()
    try { $stream.Write($body, 0, $body.Length) } finally { $stream.Dispose() }

    $resp = $req.GetResponse()
    try {
        $reader = New-Object System.IO.StreamReader($resp.GetResponseStream(), [Text.Encoding]::UTF8)
        try { $json = $reader.ReadToEnd() } finally { $reader.Dispose() }
    } finally { $resp.Dispose() }

    $data = $json | ConvertFrom-Json
    if ($data.TranErrorCode) { throw ('工行接口返回错误码：' + $data.TranErrorCode + ' ' + $data.TranErrorDisplayMsg) }
    $rows = @($data.rf)
    if ($rows.Count -eq 0) { throw '工行接口未返回积存金行情' }
    $row = $rows[0]

    [pscustomobject]@{
        Name      = [string]$row.ProductName
        Active    = [double]$row.ActivePrice
        Sell      = [double]$row.SellPrice
        Regular   = [double]$row.RegPrice
        High      = [double]$row.HighPrice
        Low       = [double]$row.LowPrice
        QuoteTime = [string]$data.sysdate
    }
}

if ($Test) {
    $q = Get-IcbcAccumulationGold
    $q | Format-List
    exit 0
}

# ---------- 界面 ----------
$form = New-Object System.Windows.Forms.Form
$form.Text = '工行积存金'
$form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::None
$form.StartPosition = [System.Windows.Forms.FormStartPosition]::Manual
$form.TopMost = $true
$form.ShowInTaskbar = $false
$form.BackColor = [Drawing.Color]::FromArgb(34, 34, 40)
$form.ForeColor = [Drawing.Color]::FromArgb(240, 240, 245)
$form.Width = 190
$form.Height = 104
$workArea = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
$form.Location = New-Object Drawing.Point(($workArea.Right - $form.Width - 8), ($workArea.Bottom - $form.Height - 8))
if ($null -ne $Script:Config.PosX -and $null -ne $Script:Config.PosY) {
    $x = [Math]::Max($workArea.Left, [Math]::Min([int]$Script:Config.PosX, ($workArea.Right - $form.Width)))
    $y = [Math]::Max($workArea.Top, [Math]::Min([int]$Script:Config.PosY, ($workArea.Bottom - $form.Height)))
    $form.Location = New-Object Drawing.Point($x, $y)
}

# 预警边框：无边框窗体上用自绘矩形模拟边框
$borderPanel = New-Object System.Windows.Forms.Panel
$borderPanel.Dock = [System.Windows.Forms.DockStyle]::Fill
$borderPanel.BackColor = [Drawing.Color]::Transparent
$borderPanel.Add_Paint({
    param($sender, $e)
    $pen = New-Object Drawing.Pen($Script:BorderColor, 3)
    try { $e.Graphics.DrawRectangle($pen, 2, 2, ($sender.Width - 4), ($sender.Height - 4)) } finally { $pen.Dispose() }
})

# 左侧 10 格趋势条：新记录先落在底部，逐渐堆满；满格后整体下移，顶部加入最新
$trendStrip = New-Object System.Windows.Forms.Panel
$trendStrip.Location = New-Object Drawing.Point(0, 0)
$trendStrip.Size = New-Object Drawing.Size(8, 104)
for ($i = 0; $i -lt 10; $i++) {
    $cell = New-Object System.Windows.Forms.Panel
    $cell.BackColor = [Drawing.Color]::FromArgb(52, 52, 60)
    $cell.Location = New-Object Drawing.Point(0, (2 + $i * 10))
    $cell.Size = New-Object Drawing.Size(8, 10)
    $trendStrip.Controls.Add($cell)
    $trendCellPanels += $cell
}

$lblPrice = New-Object System.Windows.Forms.Label
$lblPrice.Text = '--.--'
$lblPrice.Font = New-Object Drawing.Font('Microsoft YaHei', 20, [Drawing.FontStyle]::Bold)
$lblPrice.ForeColor = [Drawing.Color]::FromArgb(245, 245, 250)
$lblPrice.Location = New-Object Drawing.Point(20, 7)
$lblPrice.Size = New-Object Drawing.Size(92, 34)

$lblUnit = New-Object System.Windows.Forms.Label
$lblUnit.Text = '元/克'
$lblUnit.Font = New-Object Drawing.Font('Microsoft YaHei', 9)
$lblUnit.ForeColor = [Drawing.Color]::FromArgb(175, 175, 188)
$lblUnit.Location = New-Object Drawing.Point(114, 23)
$lblUnit.Size = New-Object Drawing.Size(40, 18)

$lblDetail = New-Object System.Windows.Forms.Label
$lblDetail.Text = '定期 --.--   赎回 --.--'
$lblDetail.Font = New-Object Drawing.Font('Microsoft YaHei', 9)
$lblDetail.ForeColor = [Drawing.Color]::FromArgb(205, 205, 215)
$lblDetail.Location = New-Object Drawing.Point(20,44)
$lblDetail.Size = New-Object Drawing.Size(158,17)

$lblRange = New-Object System.Windows.Forms.Label
$lblRange.Text = '高 --.--   低 --.--'
$lblRange.Font = New-Object Drawing.Font('Microsoft YaHei', 9)
$lblRange.ForeColor = [Drawing.Color]::FromArgb(205, 205, 215)
$lblRange.Location = New-Object Drawing.Point(20,63)
$lblRange.Size = New-Object Drawing.Size(158,17)

$lblTime = New-Object System.Windows.Forms.Label
$lblTime.Text = '正在获取行情…'
$lblTime.Font = New-Object Drawing.Font('Microsoft YaHei', 8)
$lblTime.ForeColor = [Drawing.Color]::FromArgb(140, 140, 152)
$lblTime.Location = New-Object Drawing.Point(20,83)
$lblTime.Size = New-Object Drawing.Size(158,16)

$form.Controls.Add($borderPanel)
$form.Controls.Add($trendStrip)
$form.Controls.Add($lblPrice)
$form.Controls.Add($lblUnit)
$form.Controls.Add($lblDetail)
$form.Controls.Add($lblRange)
$form.Controls.Add($lblTime)
$borderPanel.SendToBack()
$trendStrip.BringToFront()

# ---------- 托盘图标 ----------
$bmp = New-Object Drawing.Bitmap 16, 16
$g = [Drawing.Graphics]::FromImage($bmp)
$g.Clear([Drawing.Color]::Transparent)
$brush = New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(212, 175, 55))
$g.FillRectangle($brush, 2, 4, 12, 8)
$brush.Dispose()
$g.Dispose()
$icon = [Drawing.Icon]::FromHandle($bmp.GetHicon())
$tray = New-Object System.Windows.Forms.NotifyIcon
$tray.Icon = $icon
$tray.Text = '工行积存金 · 加载中'
$tray.Visible = $true

# ---------- 功能函数 ----------
function Set-Startup {
    param([bool]$Enable)
    $startupFile = Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs\Startup\ICBC Gold Ticker.lnk'
    if ($Enable) {
        $ws = New-Object -ComObject WScript.Shell
        $sc = $ws.CreateShortcut($startupFile)
        $sc.TargetPath = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
        $sc.Arguments = '-NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $Script:ScriptPath + '"'
        $sc.WorkingDirectory = Split-Path $Script:ScriptPath
        $sc.IconLocation = (Join-Path $env:WINDIR 'System32\shell32.dll') + ',21'
        $sc.Save()
    } elseif (Test-Path $startupFile) {
        Remove-Item -LiteralPath $startupFile -Force
    }
}

function Set-LockState {
    param([bool]$Locked)
    $Script:Config.Locked = $Locked
    $cursor = if ($Locked) { [System.Windows.Forms.Cursors]::Default } else { [System.Windows.Forms.Cursors]::SizeAll }
    $form.Cursor = $cursor
    foreach ($c in $form.Controls) { $c.Cursor = $cursor }
    Save-Config
}

function Refresh-MenuChecks {
    foreach ($item in $Script:IntervalItems) {
        $item.Checked = (([int]$item.Tag * 1000) -eq $Script:Config.IntervalMs)
    }
}

function Set-Interval {
    param([int]$Seconds)
    $Script:Config.IntervalMs = $Seconds * 1000
    Save-Config
    $timer.Interval = $Script:Config.IntervalMs
    Refresh-MenuChecks
    $lblTime.Text = ('已设为 {0} 秒刷新' -f $Seconds)
}

function Show-AlertSettings {
    $sf = New-Object System.Windows.Forms.Form
    $sf.Text = '预警线设置'
    $sf.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $sf.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $sf.Size = New-Object Drawing.Size(330, 196)
    $sf.Font = New-Object Drawing.Font('Microsoft YaHei', 9)

    $hint = New-Object System.Windows.Forms.Label
    $hint.Text = '设置后：高于高位显示红框，低于低位显示绿框。'
    $hint.Location = New-Object Drawing.Point(18, 14)
    $hint.Size = New-Object Drawing.Size(295, 18)
    $sf.Controls.Add($hint)

    $base = if ($null -ne $Script:LastPrice) { $Script:LastPrice } else { 800 }
    $chkHigh = New-Object System.Windows.Forms.CheckBox
    $chkHigh.Text = '启用高位预警（元/克）'
    $chkHigh.Location = New-Object Drawing.Point(18, 44)
    $chkHigh.Size = New-Object Drawing.Size(180, 22)
    $chkHigh.Checked = [bool]$Script:Config.HighAlertOn
    $sf.Controls.Add($chkHigh)

    $numHigh = New-Object System.Windows.Forms.NumericUpDown
    $numHigh.Minimum = 0
    $numHigh.Maximum = 99999
    $numHigh.DecimalPlaces = 2
    $numHigh.Location = New-Object Drawing.Point(200, 42)
    $numHigh.Size = New-Object Drawing.Size(105, 22)
    $numHigh.Value = if ($null -ne $Script:Config.HighAlert) { [double]$Script:Config.HighAlert } else { [math]::Round($base + 10, 2) }
    $sf.Controls.Add($numHigh)

    $chkLow = New-Object System.Windows.Forms.CheckBox
    $chkLow.Text = '启用低位预警（元/克）'
    $chkLow.Location = New-Object Drawing.Point(18, 78)
    $chkLow.Size = New-Object Drawing.Size(180, 22)
    $chkLow.Checked = [bool]$Script:Config.LowAlertOn
    $sf.Controls.Add($chkLow)

    $numLow = New-Object System.Windows.Forms.NumericUpDown
    $numLow.Minimum = 0
    $numLow.Maximum = 99999
    $numLow.DecimalPlaces = 2
    $numLow.Location = New-Object Drawing.Point(200, 76)
    $numLow.Size = New-Object Drawing.Size(105, 22)
    $numLow.Value = if ($null -ne $Script:Config.LowAlert) { [double]$Script:Config.LowAlert } else { [math]::Round($base - 10, 2) }
    $sf.Controls.Add($numLow)

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = '保存'
    $btnOk.Location = New-Object Drawing.Point(90, 125)
    $btnOk.Size = New-Object Drawing.Size(75, 25)
    $btnOk.Add_Click({
        # 值始终记录，取消勾选只关闭开关、不清除数值，下次开启沿用
        $Script:Config.HighAlert = [double]$numHigh.Value
        $Script:Config.LowAlert = [double]$numLow.Value
        $Script:Config.HighAlertOn = [bool]$chkHigh.Checked
        $Script:Config.LowAlertOn = [bool]$chkLow.Checked
        Save-Config
        $sf.Close()
        # 修改设置后重置预警显示：边框恢复默认，当前价作为新基线，
        # 不再延续之前挂着的红/绿边框，直到下次真正跨入预警区间。
        Reset-AlertState
    }.GetNewClosure())
    $sf.Controls.Add($btnOk)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = '取消'
    $btnCancel.Location = New-Object Drawing.Point(190, 125)
    $btnCancel.Size = New-Object Drawing.Size(75, 25)
    $btnCancel.Add_Click({ $sf.Close() }.GetNewClosure())
    $sf.Controls.Add($btnCancel)

    $sf.AcceptButton = $btnOk
    $sf.CancelButton = $btnCancel
    [void]$sf.ShowDialog()
}

function Render-Trend {
    for ($i = 0; $i -lt 10; $i++) {
        $c = switch ($Script:TrendCells[$i]) {
            'U' { [Drawing.Color]::FromArgb(255, 70, 70) }
            'D' { [Drawing.Color]::FromArgb(60, 200, 120) }
            'S' { [Drawing.Color]::FromArgb(20, 20, 20) }
            default { [Drawing.Color]::FromArgb(52, 52, 60) }
        }
        $trendCellPanels[$i].BackColor = $c
    }
}

function Add-Trend {
    param([string]$Trend)
    if ($Script:TrendCount -lt 10) {
        $Script:TrendCells[9 - $Script:TrendCount] = $Trend
        $Script:TrendCount++
    } else {
        for ($i = 9; $i -gt 0; $i--) { $Script:TrendCells[$i] = $Script:TrendCells[$i - 1] }
        $Script:TrendCells[0] = $Trend
    }
    Render-Trend
}

function Get-AlertLevel {
    param([double]$Price)
    if ($Script:Config.HighAlertOn -and $null -ne $Script:Config.HighAlert -and $Price -gt [double]$Script:Config.HighAlert) { return 'high' }
    if ($Script:Config.LowAlertOn -and $null -ne $Script:Config.LowAlert -and $Price -lt [double]$Script:Config.LowAlert) { return 'low' }
    return 'none'
}

function Apply-AlertLevel {
    param([string]$Level)
    switch ($Level) {
        'high' { $Script:BorderColor = [Drawing.Color]::FromArgb(255, 70, 70); $Script:AlertFlag = ' · 高位预警' }
        'low'  { $Script:BorderColor = [Drawing.Color]::FromArgb(60, 200, 120); $Script:AlertFlag = ' · 低位预警' }
        default { $Script:BorderColor = [Drawing.Color]::FromArgb(72, 72, 84); $Script:AlertFlag = '' }
    }
    $borderPanel.Invalidate()
}

# 改设置后重置：以当前价作为新基线，清掉当前预警显示，边框回默认；
# 当前已满足的条件不再算新预警，只有价格离开后再跨入才重新上色。
function Reset-AlertState {
    if ($null -ne $Script:LastPrice) { $Script:AlertState = Get-AlertLevel -Price $Script:LastPrice }
    else { $Script:AlertState = 'none' }
    $Script:BorderColor = [Drawing.Color]::FromArgb(72, 72, 84)
    $Script:AlertFlag = ''
    $borderPanel.Invalidate()
    $lblTime.Text = $lblTime.Text -replace ' · (高位|低位)预警$', ''
}

function Update-UI {
    try {
        $q = Get-IcbcAccumulationGold
        # 预警线默认开启：开关已开但从未设过阈值时，按当前价上下 1% 生成初始值并保存
        $needSave = $false
        if ($Script:Config.HighAlertOn -and $null -eq $Script:Config.HighAlert) {
            $Script:Config.HighAlert = [math]::Round($q.Active * 1.01, 2); $needSave = $true
        }
        if ($Script:Config.LowAlertOn -and $null -eq $Script:Config.LowAlert) {
            $Script:Config.LowAlert = [math]::Round($q.Active * 0.99, 2); $needSave = $true
        }
        if ($needSave -and -not $SelfTest) { Save-Config }
        $trend = 'S'
        if ($null -ne $Script:LastPrice) {
            if ($q.Active -gt $Script:LastPrice) { $trend = 'U' }
            elseif ($q.Active -lt $Script:LastPrice) { $trend = 'D' }
        }
        Add-Trend -Trend $trend
        $Script:LastPrice = $q.Active

        # 边框只在预警状态发生转换时更新：从非预警跨入预警才上色，
        # 持续处于同一预警区间不再重复刷新（避免改设置后绿色一直挂着）。
        $level = Get-AlertLevel -Price $q.Active
        if ($level -ne $Script:AlertState) {
            $Script:AlertState = $level
            Apply-AlertLevel -Level $level
        }

        $lblPrice.Text = $q.Active.ToString('0.00')
        $lblDetail.Text = ('定期 {0:N2}   赎回 {1:N2}' -f $q.Regular, $q.Sell)
        $lblRange.Text = ('高 {0:N2}   低 {1:N2}' -f $q.High, $q.Low)
        $shortTime = if ($q.QuoteTime.Length -ge 19) { $q.QuoteTime.Substring(11, 8) } else { $q.QuoteTime }
        $lblTime.Text = '报价 ' + $shortTime + $Script:AlertFlag
        $tray.Text = ('工行积存金 {0:N2} 元/克 {1}' -f $q.Active, $q.QuoteTime)
    } catch {
        $lblTime.Text = '行情获取失败，稍后自动重试'
        $tray.Text = '工行积存金 · 行情暂不可用'
    }
}

# ---------- 右键菜单 ----------
$menu = New-Object System.Windows.Forms.ContextMenuStrip
$mRefresh = $menu.Items.Add('立即刷新')
$mRefresh.Add_Click({ Update-UI })

$mInterval = $menu.Items.Add('刷新间隔')
$intervalMenu = New-Object System.Windows.Forms.ContextMenuStrip
foreach ($sec in @(10, 30, 60)) {
    $item = $intervalMenu.Items.Add(('{0} 秒' -f $sec))
    $item.CheckOnClick = $true
    $item.Tag = $sec
    $Script:IntervalItems += $item
    $item.Add_Click({ Set-Interval -Seconds $sec }.GetNewClosure())
}
$mInterval.DropDown = $intervalMenu

$mAlert = $menu.Items.Add('预警线设置…')
$mAlert.Add_Click({ Show-AlertSettings })

$mToggle = $menu.Items.Add('显示 / 隐藏悬浮条')
$mToggle.Add_Click({ if ($form.Visible) { $form.Hide() } else { $form.Show() } })

$mLock = $menu.Items.Add('固定位置（禁止拖动）')
$mLock.CheckOnClick = $true
$mLock.Checked = [bool]$Script:Config.Locked
$mLock.Add_Click({ Set-LockState -Locked $mLock.Checked })

$startupFile = Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs\Startup\ICBC Gold Ticker.lnk'
$mStart = $menu.Items.Add('开机自动启动')
$mStart.CheckOnClick = $true
$mStart.Checked = (Test-Path $startupFile)
$mStart.Add_Click({ Set-Startup -Enable $mStart.Checked })

$mExit = $menu.Items.Add('退出')
$mExit.Add_Click({ $tray.Visible = $false; [System.Windows.Forms.Application]::Exit() })
$form.ContextMenuStrip = $menu
$tray.ContextMenuStrip = $menu
Refresh-MenuChecks

# ---------- 拖动（窗体与所有子控件都绑定，点在文字上也能拖） ----------
$script:dragging = $false
$dragDown = {
    if ($_.Button -eq [System.Windows.Forms.MouseButtons]::Left -and -not $Script:Config.Locked) {
        $script:dragging = $true
        $p = [System.Windows.Forms.Control]::MousePosition
        $script:dragOffsetX = $form.Left - $p.X
        $script:dragOffsetY = $form.Top - $p.Y
    }
}
$dragMove = {
    if ($script:dragging -and -not $Script:Config.Locked) {
        $p = [System.Windows.Forms.Control]::MousePosition
        $form.Location = New-Object Drawing.Point(($p.X + $script:dragOffsetX), ($p.Y + $script:dragOffsetY))
    }
}
$dragUp = {
    if ($script:dragging) {
        $script:dragging = $false
        $Script:Config.PosX = $form.Left
        $Script:Config.PosY = $form.Top
        Save-Config
    }
}
function Register-Drag {
    param([System.Windows.Forms.Control]$Control)
    $Script:DragControlCount++
    $Control.Add_MouseDown($dragDown)
    $Control.Add_MouseMove($dragMove)
    $Control.Add_MouseUp($dragUp)
    foreach ($child in $Control.Controls) { Register-Drag -Control $child }
}
Register-Drag -Control $form
Set-LockState -Locked ([bool]$Script:Config.Locked)
$form.Add_FormClosing({ $tray.Visible = $false })

$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = $Script:Config.IntervalMs
$timer.Add_Tick({ Update-UI })

if ($SelfTest -and $SelfTestLast -ge 0) { $Script:LastPrice = $SelfTestLast }
if ($SelfTest -and $SelfTestReset) {
    # 构造确定性场景：现价 100，低位预警线 200（当前处于低位预警）
    $Script:LastPrice = 100.0
    $Script:Config.LowAlert = 200.0; $Script:Config.LowAlertOn = $true
    $Script:Config.HighAlert = $null; $Script:Config.HighAlertOn = $false
    $Script:AlertState = 'low'; Apply-AlertLevel -Level 'low'
    $before = if ($Script:BorderColor.ToArgb() -eq [Drawing.Color]::FromArgb(60, 200, 120).ToArgb()) { 'GREEN' } else { 'OTHER' }
    # 修改设置后重置
    Reset-AlertState
    $afterReset = if ($Script:BorderColor.ToArgb() -eq [Drawing.Color]::FromArgb(72, 72, 84).ToArgb()) { 'NORMAL' } else { 'OTHER' }
    $baseline = $Script:AlertState
    # 同一区间再次刷新：状态未变，不应重新上色
    $lvSame = Get-AlertLevel -Price 100.0
    if ($lvSame -ne $Script:AlertState) { $Script:AlertState = $lvSame; Apply-AlertLevel -Level $lvSame }
    $afterStill = if ($Script:BorderColor.ToArgb() -eq [Drawing.Color]::FromArgb(72, 72, 84).ToArgb()) { 'NORMAL' } else { 'RECOLORED' }
    # 价格离开区间（150 仍低于200，用 300 离开）再回到 100：应重新上色
    $lvOut = Get-AlertLevel -Price 300.0
    if ($lvOut -ne $Script:AlertState) { $Script:AlertState = $lvOut; Apply-AlertLevel -Level $lvOut }
    $lvBack = Get-AlertLevel -Price 100.0
    if ($lvBack -ne $Script:AlertState) { $Script:AlertState = $lvBack; Apply-AlertLevel -Level $lvBack }
    $afterReenter = if ($Script:BorderColor.ToArgb() -eq [Drawing.Color]::FromArgb(60, 200, 120).ToArgb()) { 'GREEN' } else { 'OTHER' }
    ('RESET OK; before={0}; afterReset={1}; baseline={2}; afterStill={3}; afterReenter={4}' -f $before, $afterReset, $baseline, $afterStill, $afterReenter)
    $timer.Dispose(); $tray.Visible = $false; $form.Dispose()
    exit 0
}
if ($SelfTest -and $SelfTestTrend) {
    foreach ($t in @('S', 'U', 'D', 'S', 'U', 'D', 'S', 'U', 'D', 'S', 'U', 'D')) { Add-Trend -Trend $t }
} else {
    Update-UI
}
if ($SelfTest) {
    $borderState = if ($Script:BorderColor.ToArgb() -eq [Drawing.Color]::FromArgb(255, 70, 70).ToArgb()) { 'RED' } elseif ($Script:BorderColor.ToArgb() -eq [Drawing.Color]::FromArgb(60, 200, 120).ToArgb()) { 'GREEN' } else { 'NORMAL' }
    $trendText = -join ($Script:TrendCells | ForEach-Object { if ($_ -eq 'U') { 'R' } elseif ($_ -eq 'D') { 'G' } elseif ($_ -eq 'S') { 'K' } else { '-' } })
    $priceClr = if ($lblPrice.ForeColor.ToArgb() -eq [Drawing.Color]::FromArgb(245, 245, 250).ToArgb()) { 'WHITE' } else { 'CHANGED' }
    ('UI OK; width={0}; interval={1}ms; pos={2},{3}; locked={4}; dragctl={5}; price={6}; priceclr={7}; detail={8}; range={9}; time={10}; high={11}(on={12}); low={13}(on={14}); border={15}; trend={16}' -f $form.Width, $timer.Interval, $form.Left, $form.Top, $Script:Config.Locked, $Script:DragControlCount, $lblPrice.Text, $priceClr, $lblDetail.Text, $lblRange.Text, $lblTime.Text, $Script:Config.HighAlert, $Script:Config.HighAlertOn, $Script:Config.LowAlert, $Script:Config.LowAlertOn, $borderState, $trendText)
    $timer.Dispose()
    $tray.Visible = $false
    $form.Dispose()
    exit 0
}
$timer.Start()
[System.Windows.Forms.Application]::Run($form)
