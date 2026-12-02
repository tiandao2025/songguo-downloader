# ============================================================
#  Songguo Super Downloader v18 (aria2 GUI wrapper + yt-dlp video)
#  v18: drop the OwnerDraw progress bar (rows intermittently painted
#  blank), add Open File / Open File Location buttons (double-clicking
#  a finished task opens it too), find finished files by exact name.
#  v17: fix completed downloads being reported as failed (WaitForExit
#  before ExitCode + success inferred from the tool's own log), move
#  tasks.json/download-errors.log to a fixed %LOCALAPPDATA% folder so
#  upgrades never lose the task list, widen the Name column.
#  v16: a Copy-Log button packs version/env info, every task with its
#  failure reason, the raw aria2/yt-dlp log tails and download-errors.log
#  into the clipboard, so the user can paste the whole diagnosis into chat.
#  v15 root-cause fixes: temporary signed links are refused at add time;
#  every (re)start re-validates the link first (fresh redirect / fresh
#  signed URL); GitHub/HF links use 4 connections instead of 16; every
#  failure shows its real reason in the list and in download-errors.log.
#  Multi-task: up to 3 downloads run at once, the rest queue.
#  The task list is persisted to tasks.json and restored on launch.
#  Launch with start-downloader.vbs (no console window).
# ============================================================

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$ScriptDir  = Split-Path -Parent $MyInvocation.MyCommand.Path
$DefaultDir = 'D:\g-工作文件\muse\下载'
$ToolsDir   = Join-Path $ScriptDir 'tools'
$Aria2Url   = 'https://github.com/aria2/aria2/releases/download/release-1.37.0/aria2-1.37.0-win-64bit-build1.zip'
$YtdlpUrl   = 'https://github.com/yt-dlp/yt-dlp/releases/latest/download/yt-dlp.exe'
$FfmpegUrl  = 'https://www.gyan.dev/ffmpeg/builds/ffmpeg-release-essentials.zip'
$MaxRunning = 3

$script:Aria2Exe      = $null
$script:YtdlpExe      = $null
$script:FfmpegExe     = $null
$script:EnsuringTools = $false
$script:Tasks         = New-Object System.Collections.ArrayList
$script:NextTaskId    = 1
$script:CompletePlayer    = $null
$script:LastCompleteSound = [DateTime]::MinValue

$IconPath  = Join-Path $ScriptDir 'icon.ico'
$VbsPath   = Join-Path $ScriptDir 'start-downloader.vbs'
# v17: task records and the error log live in one fixed data folder, NOT
# in the script folder - extracting a new version into a new folder used
# to 'lose' the whole task list. One-time migration copies any existing
# script-folder files over (never overwrites data already there).
$DataDir = Join-Path $env:LOCALAPPDATA 'SongguoDownloader'
try { New-Item -ItemType Directory -Path $DataDir -Force | Out-Null } catch { $DataDir = $ScriptDir }
$TasksFile = Join-Path $DataDir 'tasks.json'
$ErrorLogFile = Join-Path $DataDir 'download-errors.log'
foreach ($migName in @('tasks.json', 'download-errors.log')) {
    try {
        $migSrc = Join-Path $ScriptDir $migName
        $migDst = Join-Path $DataDir $migName
        if (($DataDir -ne $ScriptDir) -and (Test-Path $migSrc) -and (-not (Test-Path $migDst))) {
            Copy-Item $migSrc $migDst -Force
        }
    } catch { }
}
$AppName   = '松果超级下载器'

# ---------------- desktop shortcut (first run only, best effort) ----------------

function Ensure-DesktopShortcut {
    # Create "<desktop>\<AppName>.lnk" once; silently skip on any failure.
    try {
        $desktop = [Environment]::GetFolderPath('Desktop')
        if ([string]::IsNullOrWhiteSpace($desktop)) { return }
        $lnkPath = Join-Path $desktop ($AppName + '.lnk')
        if (Test-Path $lnkPath) { return }
        if (-not (Test-Path $VbsPath)) { return }
        $wscript = Join-Path $env:SystemRoot 'System32\wscript.exe'
        if (-not (Test-Path $wscript)) {
            $cmd = Get-Command 'wscript.exe' -ErrorAction SilentlyContinue
            if ($cmd) { $wscript = $cmd.Source } else { return }
        }
        $wsh = New-Object -ComObject WScript.Shell
        $lnk = $wsh.CreateShortcut($lnkPath)
        $lnk.TargetPath = $wscript
        $lnk.Arguments = '"' + $VbsPath + '"'
        $lnk.WorkingDirectory = $ScriptDir
        if (Test-Path $IconPath) { $lnk.IconLocation = $IconPath + ',0' }
        $lnk.Description = $AppName
        $lnk.Save()
    } catch {
        # best effort only: a failed shortcut must never block the app
    }
}

function Ensure-FolderShortcut {
    # Create "<script folder>\<AppName>.lnk" once; silently skip on any failure.
    # The .vbs launcher cannot carry an icon of its own, so this .lnk is the
    # in-folder entry point that shows the pine-cone icon.
    try {
        $lnkPath = Join-Path $ScriptDir ($AppName + '.lnk')
        if (Test-Path $lnkPath) { return }
        if (-not (Test-Path $VbsPath)) { return }
        $wscript = Join-Path $env:SystemRoot 'System32\wscript.exe'
        if (-not (Test-Path $wscript)) {
            $cmd = Get-Command 'wscript.exe' -ErrorAction SilentlyContinue
            if ($cmd) { $wscript = $cmd.Source } else { return }
        }
        $wsh = New-Object -ComObject WScript.Shell
        $lnk = $wsh.CreateShortcut($lnkPath)
        $lnk.TargetPath = $wscript
        $lnk.Arguments = '"' + $VbsPath + '"'
        $lnk.WorkingDirectory = $ScriptDir
        if (Test-Path $IconPath) { $lnk.IconLocation = $IconPath + ',0' }
        $lnk.Description = $AppName
        $lnk.Save()
    } catch {
        # best effort only: a failed shortcut must never block the app
    }
}

Ensure-DesktopShortcut
Ensure-FolderShortcut

# ---------------- helpers (no UI) ----------------

function Format-Size {
    param([long]$Bytes)
    if ($Bytes -ge 1GB) { return ('{0:N2} GB' -f ($Bytes / 1GB)) }
    if ($Bytes -ge 1MB) { return ('{0:N2} MB' -f ($Bytes / 1MB)) }
    if ($Bytes -ge 1KB) { return ('{0:N2} KB' -f ($Bytes / 1KB)) }
    return ('{0} B' -f $Bytes)
}

function Find-Aria2 {
    # 1) script folder (including the auto-installed "aria2" subfolder)
    $found = Get-ChildItem -Path $ScriptDir -Recurse -Filter 'aria2c.exe' -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($found) { return $found.FullName }
    # 2) %TEMP%\aria2 (the copy he already has)
    $tmpAria = Join-Path $env:TEMP 'aria2'
    if (Test-Path $tmpAria) {
        $found = Get-ChildItem -Path $tmpAria -Recurse -Filter 'aria2c.exe' -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($found) { return $found.FullName }
    }
    # 3) PATH
    $cmd = Get-Command 'aria2c.exe' -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    return $null
}

function Install-Aria2 {
    $zipPath = Join-Path $ScriptDir 'aria2-download.zip'
    $destDir = Join-Path $ScriptDir 'aria2'
    $curlArgs = @('--ssl-no-revoke', '-L', '--retry', '10', '--retry-all-errors', '-o', $zipPath, $Aria2Url)
    Start-Process -FilePath 'curl.exe' -ArgumentList $curlArgs -WindowStyle Hidden -Wait -PassThru | Out-Null
    if (-not (Test-Path $zipPath)) { return $null }
    try {
        Expand-Archive -Path $zipPath -DestinationPath $destDir -Force -ErrorAction Stop
    } catch {
        return $null
    }
    Remove-Item $zipPath -Force -ErrorAction SilentlyContinue
    $found = Get-ChildItem -Path $destDir -Recurse -Filter 'aria2c.exe' -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($found) { return $found.FullName }
    return $null
}

function Find-Ytdlp {
    # 1) tools folder (auto-installed copy)
    $p = Join-Path $ToolsDir 'yt-dlp.exe'
    if (Test-Path $p) { return $p }
    # 2) PATH
    $cmd = Get-Command 'yt-dlp.exe' -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    $cmd = Get-Command 'yt-dlp' -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    return $null
}

function Install-Ytdlp {
    if (-not (Test-Path $ToolsDir)) { New-Item -ItemType Directory -Path $ToolsDir -Force | Out-Null }
    $dest = Join-Path $ToolsDir 'yt-dlp.exe'
    $curlArgs = @('--ssl-no-revoke', '-L', '--retry', '10', '--retry-all-errors', '-o', $dest, $YtdlpUrl)
    Start-Process -FilePath 'curl.exe' -ArgumentList $curlArgs -WindowStyle Hidden -Wait -PassThru | Out-Null
    if ((Test-Path $dest) -and ((Get-Item $dest).Length -gt 1MB)) { return $dest }
    return $null
}

function Find-Ffmpeg {
    # 1) tools folder (auto-installed copy)
    if (Test-Path $ToolsDir) {
        $found = Get-ChildItem -Path $ToolsDir -Recurse -Filter 'ffmpeg.exe' -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($found) { return $found.FullName }
    }
    # 2) PATH
    $cmd = Get-Command 'ffmpeg.exe' -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    return $null
}

function Install-Ffmpeg {
    if (-not (Test-Path $ToolsDir)) { New-Item -ItemType Directory -Path $ToolsDir -Force | Out-Null }
    $zipPath = Join-Path $ToolsDir 'ffmpeg-download.zip'
    $destDir = Join-Path $ToolsDir 'ffmpeg'
    $curlArgs = @('--ssl-no-revoke', '-L', '--retry', '10', '--retry-all-errors', '-o', $zipPath, $FfmpegUrl)
    Start-Process -FilePath 'curl.exe' -ArgumentList $curlArgs -WindowStyle Hidden -Wait -PassThru | Out-Null
    if (-not (Test-Path $zipPath)) { return $null }
    try {
        Expand-Archive -Path $zipPath -DestinationPath $destDir -Force -ErrorAction Stop
    } catch {
        return $null
    }
    Remove-Item $zipPath -Force -ErrorAction SilentlyContinue
    $found = Get-ChildItem -Path $destDir -Recurse -Filter 'ffmpeg.exe' -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($found) { return $found.FullName }
    return $null
}

function Get-DisplayName {
    param([string]$Url)
    $name = ''
    try {
        $u = [Uri]$Url
        if ($u.Segments.Count -gt 0) { $name = [Uri]::UnescapeDataString($u.Segments[$u.Segments.Count - 1]) }
    } catch {
        $name = ''
    }
    if ([string]::IsNullOrWhiteSpace($name)) { $name = $Url }
    if ($name.Length -gt 60) { $name = $name.Substring(0, 60) + '...' }
    return $name
}

function Play-CompleteSound {
    # Completion voice prompt (complete.wav next to this script). Played
    # asynchronously through one shared SoundPlayer; a missing file or any
    # playback error is silently ignored, and several tasks finishing
    # within 3 seconds of each other ring only once.
    try {
        $now = Get-Date
        if (($now - $script:LastCompleteSound).TotalSeconds -lt 3) { return }
        if ($null -eq $script:CompletePlayer) {
            $wav = Join-Path $ScriptDir 'complete.wav'
            if (-not (Test-Path $wav)) { return }
            $script:CompletePlayer = New-Object System.Media.SoundPlayer($wav)
        }
        $script:LastCompleteSound = $now
        $script:CompletePlayer.Play()
    } catch {
        # the sound is a nicety only: never let it disturb the UI
    }
}

function Save-Tasks {
    # Persist the task list to tasks.json (name/type/url/dir/state/percent)
    # so a restart can restore it. Atomic write: a temp file in the same
    # folder is renamed over tasks.json, so a crash mid-write can never
    # leave a half-written file behind. Called after every state change
    # (add / start / finish / fail / stop / remove / progress hits 100%).
    # Any failure is silently ignored: persistence is best effort only and
    # must never disturb the downloads themselves.
    try {
        $rows = @()
        foreach ($t in $script:Tasks) {
            $rows += [PSCustomObject]@{
                Name    = $t.Name
                Type    = $t.Type
                Url     = $t.Url
                Dir     = $t.Dir
                State   = $t.State
                Percent = $t.Percent
                FailReason = $t.FailReason
                FailDetail = $t.FailDetail
            }
        }
        $json = ConvertTo-Json -InputObject @($rows) -Depth 3
        $tmp = $TasksFile + '.tmp'
        [System.IO.File]::WriteAllText($tmp, $json, (New-Object System.Text.UTF8Encoding($false)))
        Move-Item -Path $tmp -Destination $TasksFile -Force
    } catch {
        # best effort only
    }
}

# ---------------- form ----------------

$form = New-Object System.Windows.Forms.Form
$form.Text = $AppName
$form.Size = New-Object System.Drawing.Size(760, 688)
$form.MinimumSize = New-Object System.Drawing.Size(680, 568)
$form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
if (Test-Path $IconPath) {
    try { $form.Icon = New-Object System.Drawing.Icon($IconPath) } catch { }
}

# ---------------- brand rows (logo + site + creator entry) ----------------

$SiteUrl    = 'https://qingsong.ggff.net'
$CreatorUrl = 'https://reeldesire.indevs.in/r/3VNCMGE2'

$picLogo = New-Object System.Windows.Forms.PictureBox
$picLogo.Location = New-Object System.Drawing.Point(12, 8)
$picLogo.Size = New-Object System.Drawing.Size(44, 44)
$picLogo.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
$picLogo.Cursor = [System.Windows.Forms.Cursors]::Hand
$picLogo.BackColor = [System.Drawing.Color]::Transparent
$logoPath = Join-Path $ScriptDir 'logo.png'
if (-not (Test-Path $logoPath)) { $logoPath = Join-Path $ScriptDir 'logo.jpg' }
if (Test-Path $logoPath) {
    try {
        $picLogo.Image = [System.Drawing.Image]::FromFile($logoPath)
    } catch {
        $picLogo.Visible = $false
    }
} else {
    $picLogo.Visible = $false
}
$picLogo.Add_Click({ Start-Process $SiteUrl })
$form.Controls.Add($picLogo)

$lnkSite = New-Object System.Windows.Forms.LinkLabel
$lnkSite.Text = '青松设计官网'
$lnkSite.Location = New-Object System.Drawing.Point(68, 21)
$lnkSite.AutoSize = $true
$lnkSite.Font = New-Object System.Drawing.Font($lnkSite.Font.FontFamily, 13, [System.Drawing.FontStyle]::Bold)
$lnkSite.Add_LinkClicked({ Start-Process $SiteUrl })
$form.Controls.Add($lnkSite)

$picRd = New-Object System.Windows.Forms.PictureBox
$picRd.Location = New-Object System.Drawing.Point(12, 618)
$picRd.Size = New-Object System.Drawing.Size(28, 28)
$picRd.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
$picRd.Cursor = [System.Windows.Forms.Cursors]::Hand
$picRd.BackColor = [System.Drawing.Color]::Transparent
$picRd.Anchor = 'Bottom, Right'
$rdLogoPath = Join-Path $ScriptDir 'rd-logo.png'
if (Test-Path $rdLogoPath) {
    try {
        $picRd.Image = [System.Drawing.Image]::FromFile($rdLogoPath)
    } catch {
        $picRd.Visible = $false
    }
} else {
    $picRd.Visible = $false
}
$picRd.Add_Click({ Start-Process $CreatorUrl })
$form.Controls.Add($picRd)

$lnkCreator = New-Object System.Windows.Forms.LinkLabel
$lnkCreator.Text = '成为夜果短剧创作者，在家拿收益分成'
$lnkCreator.Location = New-Object System.Drawing.Point(12, 622)
$lnkCreator.Anchor = 'Bottom, Right'
$lnkCreator.AutoSize = $true
$lnkCreator.Font = New-Object System.Drawing.Font($lnkCreator.Font.FontFamily, 11, [System.Drawing.FontStyle]::Bold)
$lnkCreator.LinkColor = [System.Drawing.Color]::FromArgb(197, 87, 26)
$lnkCreator.Add_LinkClicked({ Start-Process $CreatorUrl })
$form.Controls.Add($lnkCreator)

# creator entry hugs the bottom-right corner: the text's right edge sits 12px
# from the form's right edge, and the rd logo sits 8px to the left of the text
$creatorTextW = $lnkCreator.PreferredWidth
if ($creatorTextW -le 0) {
    $creatorTextW = [System.Windows.Forms.TextRenderer]::MeasureText($lnkCreator.Text, $lnkCreator.Font).Width
}
$lnkCreator.Location = New-Object System.Drawing.Point(($form.ClientSize.Width - 12 - $creatorTextW), 622)
$picRd.Location = New-Object System.Drawing.Point(($lnkCreator.Location.X - 36), 618)

$lblUrl = New-Object System.Windows.Forms.Label
$lblUrl.Text = '链接（文件直链、或视频页面链接，粘贴到下面）：'
$lblUrl.Location = New-Object System.Drawing.Point(12, 72)
$lblUrl.AutoSize = $true
$form.Controls.Add($lblUrl)

$txtUrl = New-Object System.Windows.Forms.TextBox
$txtUrl.Location = New-Object System.Drawing.Point(12, 94)
$txtUrl.Size = New-Object System.Drawing.Size(724, 24)
$txtUrl.Anchor = 'Top, Left, Right'
$form.Controls.Add($txtUrl)

$lblDir = New-Object System.Windows.Forms.Label
$lblDir.Text = '保存到哪个文件夹：'
$lblDir.Location = New-Object System.Drawing.Point(12, 128)
$lblDir.AutoSize = $true
$form.Controls.Add($lblDir)

$txtDir = New-Object System.Windows.Forms.TextBox
$txtDir.Text = $DefaultDir
$txtDir.Location = New-Object System.Drawing.Point(12, 150)
$txtDir.Size = New-Object System.Drawing.Size(620, 24)
$txtDir.Anchor = 'Top, Left, Right'
$form.Controls.Add($txtDir)

$btnBrowse = New-Object System.Windows.Forms.Button
$btnBrowse.Text = '浏览…'
$btnBrowse.Location = New-Object System.Drawing.Point(640, 149)
$btnBrowse.Size = New-Object System.Drawing.Size(96, 26)
$btnBrowse.Anchor = 'Top, Right'
$form.Controls.Add($btnBrowse)

$btnAddFile = New-Object System.Windows.Forms.Button
$btnAddFile.Text = '下载文件'
$btnAddFile.Location = New-Object System.Drawing.Point(12, 186)
$btnAddFile.Size = New-Object System.Drawing.Size(120, 32)
$form.Controls.Add($btnAddFile)

$btnAddVideo = New-Object System.Windows.Forms.Button
$btnAddVideo.Text = '下载视频'
$btnAddVideo.Location = New-Object System.Drawing.Point(144, 186)
$btnAddVideo.Size = New-Object System.Drawing.Size(120, 32)
$form.Controls.Add($btnAddVideo)

$lblAddHint = New-Object System.Windows.Forms.Label
$lblAddHint.Text = '点按钮 = 添加一个任务并开始，可连续添加；最多同时下 3 个，其余自动排队。'
$lblAddHint.Location = New-Object System.Drawing.Point(276, 194)
$lblAddHint.AutoSize = $true
$form.Controls.Add($lblAddHint)

$list = New-Object System.Windows.Forms.ListView
$list.Location = New-Object System.Drawing.Point(12, 228)
$list.Size = New-Object System.Drawing.Size(724, 296)
$list.Anchor = 'Top, Bottom, Left, Right'
$list.View = [System.Windows.Forms.View]::Details
$list.FullRowSelect = $true
$list.GridLines = $true
$list.MultiSelect = $true
$list.ShowItemToolTips = $true
[void]$list.Columns.Add('名称', 250)
[void]$list.Columns.Add('类型', 44)
[void]$list.Columns.Add('保存目录', 128)
[void]$list.Columns.Add('状态', 182)
[void]$list.Columns.Add('进度', 120)
$list.OwnerDraw = $false
$form.Controls.Add($list)

$btnStopSel = New-Object System.Windows.Forms.Button
$btnStopSel.Text = '停止选中'
$btnStopSel.Location = New-Object System.Drawing.Point(12, 536)
$btnStopSel.Size = New-Object System.Drawing.Size(110, 30)
$btnStopSel.Anchor = 'Bottom, Left'
$form.Controls.Add($btnStopSel)

$btnRemoveSel = New-Object System.Windows.Forms.Button
$btnRemoveSel.Text = '移除选中'
$btnRemoveSel.Location = New-Object System.Drawing.Point(134, 536)
$btnRemoveSel.Size = New-Object System.Drawing.Size(110, 30)
$btnRemoveSel.Anchor = 'Bottom, Left'
$form.Controls.Add($btnRemoveSel)

$btnCopyLog = New-Object System.Windows.Forms.Button
$btnCopyLog.Text = '复制日志'
$btnCopyLog.Location = New-Object System.Drawing.Point(256, 536)
$btnCopyLog.Size = New-Object System.Drawing.Size(110, 30)
$btnCopyLog.Anchor = 'Bottom, Left'
$form.Controls.Add($btnCopyLog)

$btnOpenFile = New-Object System.Windows.Forms.Button
$btnOpenFile.Text = '打开文件'
$btnOpenFile.Location = New-Object System.Drawing.Point(378, 536)
$btnOpenFile.Size = New-Object System.Drawing.Size(100, 30)
$btnOpenFile.Anchor = 'Bottom, Left'
$form.Controls.Add($btnOpenFile)

$btnOpenFolder = New-Object System.Windows.Forms.Button
$btnOpenFolder.Text = '打开文件位置'
$btnOpenFolder.Location = New-Object System.Drawing.Point(490, 536)
$btnOpenFolder.Size = New-Object System.Drawing.Size(110, 30)
$btnOpenFolder.Anchor = 'Bottom, Left'
$form.Controls.Add($btnOpenFolder)

$lblStatus = New-Object System.Windows.Forms.Label
$lblStatus.Text = ''
$lblStatus.Location = New-Object System.Drawing.Point(12, 578)
$lblStatus.Size = New-Object System.Drawing.Size(724, 20)
$lblStatus.Anchor = 'Bottom, Left, Right'
$form.Controls.Add($lblStatus)

# ---------------- UI helpers ----------------

function Get-DiagnosticLog {
    # Pack everything needed to diagnose a failure into one text block for
    # the clipboard: app/env info, aria2 version, every task (url, state,
    # failure reason), each task's raw log tails from this session, the
    # persisted download-errors.log and tasks.json. Every section is size
    # capped so the clipboard text stays paste-able.
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('===== 松果超级下载器 v16 诊断日志 =====')
    [void]$sb.AppendLine('时间: ' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'))
    try { [void]$sb.AppendLine('系统: ' + [Environment]::OSVersion.VersionString + ' / PowerShell ' + $PSVersionTable.PSVersion.ToString()) } catch { }
    [void]$sb.AppendLine('下载器文件夹: ' + $ScriptDir)
    [void]$sb.AppendLine('数据文件夹（任务记录/错误日志）: ' + $DataDir)
    $aria = $script:Aria2Exe
    if (-not $aria) { $aria = Find-Aria2 }
    if ($aria) {
        [void]$sb.AppendLine('aria2 路径: ' + $aria)
        try {
            $ver = & $aria --version 2>$null | Select-Object -First 1
            if ($ver) { [void]$sb.AppendLine('aria2 版本: ' + $ver) }
        } catch { }
    } else {
        [void]$sb.AppendLine('aria2 路径: 没找到')
    }
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('----- 任务列表（共 ' + $script:Tasks.Count + ' 条）-----')
    $n = 0
    foreach ($t in $script:Tasks) {
        $n++
        if ($n -gt 20) { [void]$sb.AppendLine('（其余任务略）'); break }
        [void]$sb.AppendLine(('#' + $n + ' ' + $t.Name))
        [void]$sb.AppendLine('  类型: ' + $t.Type + '  状态: ' + $t.State + '  进度: ' + $t.Percent + '%')
        [void]$sb.AppendLine('  链接: ' + $t.Url)
        [void]$sb.AppendLine('  目录: ' + $t.Dir)
        if (-not [string]::IsNullOrWhiteSpace($t.FailReason)) {
            [void]$sb.AppendLine('  失败原因: ' + $t.FailReason)
        }
        if (-not [string]::IsNullOrWhiteSpace($t.FailDetail)) {
            [void]$sb.AppendLine('  原因详情: ' + $t.FailDetail)
        }
        foreach ($lp in @($t.OutLog, $t.ErrLog)) {
            try {
                if ($lp -and (Test-Path $lp)) {
                    $raw = [System.IO.File]::ReadAllText($lp)
                    if ($raw.Length -gt 2500) { $raw = '…' + $raw.Substring($raw.Length - 2500) }
                    if (-not [string]::IsNullOrWhiteSpace($raw)) {
                        [void]$sb.AppendLine('  --- 本次运行日志 ' + [System.IO.Path]::GetFileName($lp) + '（尾部）---')
                        [void]$sb.AppendLine($raw)
                    }
                }
            } catch { }
        }
        $tailText = [string]$t.Tail
        if (-not [string]::IsNullOrWhiteSpace($tailText)) {
            if ($tailText.Length -gt 2500) { $tailText = '…' + $tailText.Substring($tailText.Length - 2500) }
            [void]$sb.AppendLine('  --- 内存日志尾巴 ---')
            [void]$sb.AppendLine($tailText)
        }
    }
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('----- download-errors.log（尾部）-----')
    try {
        if (Test-Path $ErrorLogFile) {
            $elog = [System.IO.File]::ReadAllText($ErrorLogFile, [System.Text.Encoding]::UTF8)
            if ($elog.Length -gt 8000) { $elog = '…' + $elog.Substring($elog.Length - 8000) }
            [void]$sb.AppendLine($elog)
        } else {
            [void]$sb.AppendLine('（还没有这个文件：还没记录过失败，或用的是旧版本）')
        }
    } catch {
        [void]$sb.AppendLine('（读取失败）')
    }
    [void]$sb.AppendLine('')
    [void]$sb.AppendLine('----- tasks.json -----')
    try {
        if (Test-Path $TasksFile) {
            [void]$sb.AppendLine([System.IO.File]::ReadAllText($TasksFile, [System.Text.Encoding]::UTF8))
        } else {
            [void]$sb.AppendLine('（无）')
        }
    } catch {
        [void]$sb.AppendLine('（读取失败）')
    }
    [void]$sb.AppendLine('===== 日志结束 =====')
    return $sb.ToString()
}

function Set-Status {
    param([string]$Text)
    $lblStatus.Text = $Text
    [System.Windows.Forms.Application]::DoEvents()
}

function Ensure-Aria2 {
    if ($script:Aria2Exe -and (Test-Path $script:Aria2Exe)) { return $true }
    $script:Aria2Exe = Find-Aria2
    if ($script:Aria2Exe) { return $true }
    Set-Status '没找到 aria2，正在自动下载安装（只这一次，约 2.4MB）……'
    $script:Aria2Exe = Install-Aria2
    if (-not $script:Aria2Exe) {
        Set-Status 'aria2 自动安装失败，多半是网络问题。连好网再点一次试试。'
        return $false
    }
    Set-Status 'aria2 装好了。'
    return $true
}

function Ensure-Ytdlp {
    if ($script:YtdlpExe -and (Test-Path $script:YtdlpExe)) { return $true }
    $script:YtdlpExe = Find-Ytdlp
    if ($script:YtdlpExe) { return $true }
    Set-Status '第一次下载视频，先自动备齐 yt-dlp（约 17MB，只下一次）……'
    $script:YtdlpExe = Install-Ytdlp
    if (-not $script:YtdlpExe) {
        Set-Status 'yt-dlp 自动下载失败，多半是网络问题。连好网再点一次「下载视频」试试。'
        return $false
    }
    Set-Status 'yt-dlp 备齐了。'
    return $true
}

function Ensure-Ffmpeg {
    if ($script:FfmpegExe -and (Test-Path $script:FfmpegExe)) { return $true }
    $script:FfmpegExe = Find-Ffmpeg
    if ($script:FfmpegExe) { return $true }
    Set-Status '再备齐 ffmpeg（约 80MB，合并音视频要用，只下一次，慢的话多等会儿）……'
    $script:FfmpegExe = Install-Ffmpeg
    if (-not $script:FfmpegExe) {
        Set-Status 'ffmpeg 自动下载失败，多半是网络问题。连好网再点一次「下载视频」试试。'
        return $false
    }
    Set-Status 'ffmpeg 备齐了。'
    return $true
}

function Ensure-ToolsFor {
    param([string]$Type)
    # Tools are prepared exactly once: the add buttons are disabled while this
    # runs, so no second task can start a parallel install.
    if ($script:EnsuringTools) { return $false }
    $script:EnsuringTools = $true
    $btnAddFile.Enabled = $false
    $btnAddVideo.Enabled = $false
    try {
        if (-not (Ensure-Aria2)) { return $false }
        if ($Type -eq 'video') {
            if (-not (Ensure-Ytdlp)) { return $false }
            if (-not (Ensure-Ffmpeg)) { return $false }
            # yt-dlp calls aria2c by name, so put aria2's folder on PATH for this session
            $ariaDir = Split-Path -Parent $script:Aria2Exe
            if (($env:Path -split ';') -notcontains $ariaDir) { $env:Path = $ariaDir + ';' + $env:Path }
        }
        return $true
    } finally {
        $script:EnsuringTools = $false
        $btnAddFile.Enabled = $true
        $btnAddVideo.Enabled = $true
    }
}

function Get-Inputs {
    $url = $txtUrl.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($url)) {
        [System.Windows.Forms.MessageBox]::Show('先把链接粘贴到上面的框里。', '提示') | Out-Null
        return $null
    }
    $dir = $txtDir.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($dir)) {
        [System.Windows.Forms.MessageBox]::Show('先选一个保存文件夹。', '提示') | Out-Null
        return $null
    }
    if (-not (Test-Path $dir)) {
        try {
            New-Item -ItemType Directory -Path $dir -Force | Out-Null
        } catch {
            [System.Windows.Forms.MessageBox]::Show('这个文件夹建不了，换一个试试。', '提示') | Out-Null
            return $null
        }
    }
    return @($url, $dir)
}


# ---------------- v15: link health (no UI state) ----------------

function Test-TempSignedUrl {
    # A temporary signed URL is the address AFTER a redirect: GitHub's
    # release-assets host, an S3 presigned URL, a Hugging Face CDN/Xet
    # bridge URL, or anything carrying a signature/expiry query. Such a
    # link dies within about an hour and/or when the exit IP changes, and
    # no resume can ever revive it - the canonical link (the one before
    # the redirect) must be used instead. Returns $null for normal links,
    # otherwise @{ FileName = <name hint or ''> }.
    param([string]$Url)
    try { $u = [Uri]$Url } catch { return $null }
    $hostName = $u.Host.ToLower()
    $query = $u.Query
    $isSignedHost = ($hostName -like '*release-assets.githubusercontent.com') -or `
                    ($hostName -like 'cas-bridge*') -or ($hostName -like 'cdn-lfs*') -or `
                    ($hostName -like '*.s3.amazonaws.com') -or ($hostName -like '*.s3.*.amazonaws.com')
    $hasSigParam = $query -match '(?i)[?&](sig|signature|x-amz-signature|x-amz-expires|se|expires|policy|key-pair-id)='
    if (-not ($isSignedHost -or $hasSigParam)) { return $null }
    $fname = ''
    $decoded = [Uri]::UnescapeDataString($Url)
    $fm = [regex]::Match($decoded, '(?i)filename\*?=(?:UTF-8'')?["'']?([^";&]+)')
    if ($fm.Success) { $fname = $fm.Groups[1].Value.Trim() }
    if ([string]::IsNullOrWhiteSpace($fname)) { $fname = Get-DisplayName $Url }
    return @{ FileName = $fname }
}

function Get-ConnCount {
    # Redirecting / signed-link hosts (GitHub, Hugging Face) reject or
    # throttle aggressive parallel range requests; 16 connections there
    # cause instant 403s. Use 4 for them, 16 everywhere else.
    param([string]$Url)
    try { $h = ([Uri]$Url).Host.ToLower() } catch { return 16 }
    if (($h -eq 'github.com') -or ($h -like '*githubusercontent.com') -or `
        ($h -eq 'huggingface.co') -or ($h -eq 'hf-mirror.com') -or ($h -like '*.hf.co')) { return 4 }
    return 16
}

function Get-HttpReason {
    param([int]$Code)
    switch ($Code) {
        400 { return '服务器拒绝 400：链接格式不对' }
        401 { return '服务器拒绝 401：需要登录/授权' }
        403 { return '服务器拒绝 403：链接已过期或出口 IP 变了' }
        404 { return '文件不存在 404：链接写错或文件已下架' }
        407 { return '代理拒绝 407：代理需要认证或已失效' }
        410 { return '文件已删除 410' }
        429 { return '服务器限流 429：请求太频繁，歇一会儿再试' }
        500 { return '服务器出错 500' }
        502 { return '网关出错 502：多半是代理节点的问题' }
        503 { return '服务器忙 503：稍后再试' }
        default { return ('服务器返回 ' + $Code) }
    }
}

function Resolve-Check {
    # Pre-flight check run before EVERY start/resume of a file task: ask
    # for the link with curl, following redirects, so a fresh signed URL
    # is minted by the server at this moment and dead links fail here
    # with a readable reason instead of inside aria2. HEAD first; some
    # servers refuse HEAD (405/501) or drop it (000), so fall back to a
    # 1-byte range GET before believing a failure.
    param([string]$Url)
    $curl = $null
    $cmd = Get-Command 'curl.exe' -ErrorAction SilentlyContinue
    if ($cmd) { $curl = $cmd.Source }
    if (-not $curl) { return @{ Ok = $true; Code = 0 } }
    $code = 0
    try {
        $out = & $curl -s -I -L --max-redirs 10 --max-time 20 --ssl-no-revoke -o NUL -w '%{http_code}' $Url 2>$null
        $m = [regex]::Match([string]$out, '(\d{3})\s*$')
        if ($m.Success) { $code = [int]$m.Groups[1].Value }
    } catch { $code = 0 }
    if (($code -eq 0) -or ($code -eq 405) -or ($code -eq 501)) {
        try {
            $out2 = & $curl -s -L --max-redirs 10 --max-time 20 --ssl-no-revoke -r 0-0 -o NUL -w '%{http_code}' $Url 2>$null
            $m2 = [regex]::Match([string]$out2, '(\d{3})\s*$')
            if ($m2.Success) { $code = [int]$m2.Groups[1].Value }
        } catch { }
    }
    if (($code -ge 200) -and ($code -lt 400)) { return @{ Ok = $true; Code = $code } }
    if ($code -eq 0) {
        return @{ Ok = $false; Code = 0; Reason = '连不上服务器：网络不通或代理没开/挂了' }
    }
    return @{ Ok = $false; Code = $code; Reason = (Get-HttpReason $code) }
}

function Get-FailReason {
    # Turn a dead task's aria2/yt-dlp log tail into a short reason for the
    # status column plus a full explanation for the tooltip/status bar.
    param($Task, $ExitCode)
    $tail = [string]$Task.Tail
    $short = ''
    $full = ''
    $sm = [regex]::Matches($tail, 'status=(\d{3})')
    if ($sm.Count -gt 0) {
        $code = [int]$sm[$sm.Count - 1].Groups[1].Value
        $full = Get-HttpReason $code
        if ($code -eq 403) {
            $short = '403 链接过期/被拒'
            $full += '。续传前已重新校验过链接；还报 403 就重新粘一次原始链接（不要用浏览器下载列表里复制的那种临时链接），并保持代理出口 IP 别中途切换。'
        } elseif ($code -eq 404) {
            $short = '404 文件不存在'
            $full += '。核对一下链接是不是复制全了、版本文件名对不对。'
        } else {
            $short = $full
        }
        return @{ Short = $short; Full = $full }
    }
    $em = [regex]::Matches($tail, 'errorCode=(\d+)')
    $ecode = -1
    if ($em.Count -gt 0) { $ecode = [int]$em[$em.Count - 1].Groups[1].Value }
    switch ($ecode) {
        2  { $short = '网络超时'; $full = '网络超时：连接太慢或中途断了，检查网络/代理后双击续传。' }
        3  { $short = '404 文件不存在'; $full = '服务器上找不到这个文件（404）：链接写错或文件已下架。' }
        4  { $short = '404 文件不存在'; $full = '服务器上找不到这个文件（多次 404）：链接写错或文件已下架。' }
        5  { $short = '速度太慢被中断'; $full = '下载速度太慢被 aria2 中断：换个网络/代理节点后双击续传。' }
        6  { $short = '网络故障'; $full = '网络故障：检查网络和代理后双击续传。' }
        8  { $short = '服务器不支持续传'; $full = '这个服务器不支持断点续传，只能从头下：先删掉文件夹里的残文件再重新添加。' }
        9  { $short = '磁盘空间不足'; $full = '磁盘空间不足：清理保存盘或换个文件夹。' }
        10 { $short = '残文件对不上'; $full = '已下的残文件和服务器上的文件对不上（文件可能更新过）：删掉文件夹里同名文件和 .aria2 文件后重新添加。' }
        13 { $short = '同名文件已存在'; $full = '保存文件夹里已有同名文件：确认那个就是要下的可直接用，否则改名/删掉后重新添加。' }
        16 { $short = '残文件打不开'; $full = '已下的残文件建不了/打不开（可能被占用或损坏）：关掉占用它的程序，或删掉同名文件和 .aria2 文件后重新添加。' }
        19 { $short = '域名解析失败'; $full = '域名解析失败：网络/DNS 或代理有问题，修好后双击续传。' }
        22 { $short = '服务器返回异常'; $full = '服务器返回了异常响应：多半是临时链接过期或被限流，重新粘原始链接再下。' }
        23 { $short = '跳转次数过多'; $full = '链接跳转次数过多：多半是粘的链接不对，换原始链接再试。' }
        24 { $short = '需要授权'; $full = '服务器要求授权：这个链接需要登录态，普通直链下不了。' }
        29 { $short = '服务器忙 503'; $full = '服务器临时故障（503）：稍后双击续传。' }
    }
    if ($short) { return @{ Short = $short; Full = $full } }
    if ($tail -match '(?i)couldn''t resolve|name or service not known|getaddrinfo') {
        return @{ Short = '域名解析失败'; Full = '域名解析失败：网络/DNS 或代理有问题，修好后双击续传。' }
    }
    if ($tail -match '(?i)no space left|not enough disk') {
        return @{ Short = '磁盘空间不足'; Full = '磁盘空间不足：清理保存盘或换个文件夹。' }
    }
    if ($tail -match '(?i)ssl|tls|certificate') {
        return @{ Short = '证书/代理问题'; Full = 'SSL/证书握手失败：多半是代理在拦截，换节点或关掉 TUN 后双击续传。' }
    }
    if ($tail -match '(?i)connection refused|connection reset|network is unreachable') {
        return @{ Short = '连不上服务器'; Full = '连不上服务器：网络不通或代理没开/挂了，修好后双击续传。' }
    }
    $snippet = ''
    $lines = ($tail -replace "`r", "`n") -split "`n" | Where-Object { $_ -match '(?i)error|exception|failed' }
    if ($lines.Count -gt 0) {
        $snippet = ([string]$lines[$lines.Count - 1]).Trim()
        if ($snippet.Length -gt 110) { $snippet = $snippet.Substring(0, 110) + '…' }
    }
    $short = '下载出错'
    if ($null -ne $ExitCode) { $short += ('（码 ' + $ExitCode + '）') }
    $full = $short
    if ($snippet) { $full += '：' + $snippet }
    $full += '。详情已记进下载器文件夹里的 download-errors.log，把它发回来就能定位。'
    return @{ Short = $short; Full = $full }
}

function Write-ErrorLog {
    # Append the failure (reason + raw log tail) to download-errors.log in
    # the script folder, so the cause survives restarts - the per-run logs
    # in %TEMP% do not.
    param($Task)
    try {
        $tailText = [string]$Task.Tail
        if ($tailText.Length -gt 2000) { $tailText = $tailText.Substring($tailText.Length - 2000) }
        $entry = ('[{0}] {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Task.Name) + "`r`n" +
                 ('URL: ' + $Task.Url) + "`r`n" +
                 ('原因: ' + $Task.FailDetail) + "`r`n" +
                 $tailText + "`r`n----`r`n"
        [System.IO.File]::AppendAllText($ErrorLogFile, $entry, (New-Object System.Text.UTF8Encoding($false)))
    } catch {
        # best effort only
    }
}

# ---------------- tasks ----------------


function Get-TaskFile {
    # Locate a task's downloaded file on disk: exact name match in its
    # folder first (works for resumed / instant-verified files whose
    # timestamp predates this run, and for tasks restored after a
    # restart); otherwise the newest plausible file in that folder.
    param($Task)
    try {
        $exact = Join-Path $Task.Dir $Task.Name
        if (Test-Path $exact -PathType Leaf) { return (Get-Item $exact) }
        $cand = Get-ChildItem -Path $Task.Dir -File -ErrorAction SilentlyContinue |
                Where-Object { $_.Name -notlike '*.aria2' -and $_.Name -notlike '*.part' -and $_.Name -notlike '*.ytdl' } |
                Sort-Object LastWriteTime -Descending |
                Select-Object -First 1
        return $cand
    } catch {
        return $null
    }
}

function New-Task {
    param([string]$Type, [string]$Url, [string]$Dir)
    $id = $script:NextTaskId
    $script:NextTaskId++
    $stamp = '{0}_{1}' -f $PID, $id
    if ($Type -eq 'video') { $typeText = '视频' } else { $typeText = '文件' }
    $task = [PSCustomObject]@{
        Id            = $id
        Type          = $Type
        Url           = $Url
        Dir           = $Dir
        Name          = (Get-DisplayName $Url)
        State         = 'Waiting'
        Proc          = $null
        OutLog        = (Join-Path $env:TEMP ('songguo_dl_' + $stamp + '_out.log'))
        ErrLog        = (Join-Path $env:TEMP ('songguo_dl_' + $stamp + '_err.log'))
        OutPos        = 0
        ErrPos        = 0
        Tail          = ''
        ProgressText  = ''
        Percent       = -1
        StartTime     = $null
        StoppedByUser = $false
        FailReason    = ''
        FailDetail    = ''
        Item          = $null
    }
    [void]$script:Tasks.Add($task)
    $item = New-Object System.Windows.Forms.ListViewItem($task.Name)
    [void]$item.SubItems.Add($typeText)
    [void]$item.SubItems.Add($Dir)
    [void]$item.SubItems.Add('等待')
    [void]$item.SubItems.Add('')
    $item.Tag = $task
    $task.Item = $item
    [void]$list.Items.Add($item)
    return $task
}

function Update-TaskRow {
    param($Task)
    $item = $Task.Item
    if ($null -eq $item) { return }
    switch ($Task.State) {
        'Waiting' { $item.SubItems[3].Text = '等待' }
        'Running' { $item.SubItems[3].Text = '下载中' }
        'Done'    { $item.SubItems[3].Text = '完成' }
        'Failed'  {
            if ([string]::IsNullOrWhiteSpace($Task.FailReason)) {
                $item.SubItems[3].Text = '失败（双击可续传）'
            } else {
                $item.SubItems[3].Text = '失败：' + $Task.FailReason
            }
        }
        'Stopped' { $item.SubItems[3].Text = '已停止（双击可续传）' }
    }
    if (-not [string]::IsNullOrWhiteSpace($Task.FailDetail)) {
        $item.ToolTipText = $Task.Name + "`n" + $Task.FailDetail + "`n" + $Task.Url
    } else {
        $item.ToolTipText = $Task.Name + "`n" + $Task.Url
    }
    $item.SubItems[4].Text = $Task.ProgressText
}

function Restore-Tasks {
    # Rebuild the list from tasks.json (written by Save-Tasks). Finished
    # tasks come back as finished; anything unfinished (was downloading,
    # queued, failed or stopped) comes back as Stopped so a double-click
    # resumes it from its partial file - nothing is auto-started here.
    # A missing or damaged file just means an empty list: startup never
    # fails because of it. Returns how many tasks were restored.
    $count = 0
    try {
        if (-not (Test-Path $TasksFile)) { return 0 }
        $json = [System.IO.File]::ReadAllText($TasksFile, [System.Text.Encoding]::UTF8)
        if ([string]::IsNullOrWhiteSpace($json)) { return 0 }
        $rows = @($json | ConvertFrom-Json)
        foreach ($r in $rows) {
            if ($null -eq $r) { continue }
            $url = [string]$r.Url
            if ([string]::IsNullOrWhiteSpace($url)) { continue }
            $type = 'file'
            if ($r.Type -eq 'video') { $type = 'video' }
            $dir = [string]$r.Dir
            if ([string]::IsNullOrWhiteSpace($dir)) { $dir = $DefaultDir }
            $task = New-Task -Type $type -Url $url -Dir $dir
            if (-not [string]::IsNullOrWhiteSpace([string]$r.Name)) {
                $task.Name = [string]$r.Name
                $task.Item.Text = $task.Name
            }
            try { $task.FailReason = [string]$r.FailReason } catch { }
            try { $task.FailDetail = [string]$r.FailDetail } catch { }
            if ($r.State -eq 'Done') {
                $task.State = 'Done'
                $task.Percent = 100
                $task.ProgressText = '100%'
            } elseif (($r.State -eq 'Failed') -and (-not [string]::IsNullOrWhiteSpace($task.FailReason))) {
                $task.State = 'Failed'
                $pct = -1.0
                try { $pct = [double]$r.Percent } catch { $pct = -1.0 }
                if (($pct -ge 0) -and ($pct -lt 100)) {
                    $task.Percent = $pct
                    $task.ProgressText = $pct.ToString('0.##', [System.Globalization.CultureInfo]::InvariantCulture) + '%'
                }
            } else {
                $task.State = 'Stopped'
                $pct = -1.0
                try { $pct = [double]$r.Percent } catch { $pct = -1.0 }
                if (($pct -ge 0) -and ($pct -lt 100)) {
                    $task.Percent = $pct
                    $task.ProgressText = $pct.ToString('0.##', [System.Globalization.CultureInfo]::InvariantCulture) + '%'
                }
            }
            Update-TaskRow $task
            $count++
        }
    } catch {
        # a damaged tasks.json must never block startup
    }
    return $count
}

function Start-Task {
    param($Task)
    Remove-Item $Task.OutLog -Force -ErrorAction SilentlyContinue
    Remove-Item $Task.ErrLog -Force -ErrorAction SilentlyContinue
    $Task.OutPos = 0
    $Task.ErrPos = 0
    $Task.Tail = ''
    $Task.ProgressText = ''
    $Task.Percent = 0
    $Task.StartTime = Get-Date
    $Task.StoppedByUser = $false
    $Task.FailReason = ''
    $Task.FailDetail = ''
    if ($Task.Type -eq 'video') {
        $outTemplate = Join-Path $Task.Dir '%(title)s.%(ext)s'
        $exe = $script:YtdlpExe
        $argString = '-f "bv*+ba/b" --merge-output-format mp4 --ffmpeg-location "' + $script:FfmpegExe + '" --downloader aria2c --downloader-args "aria2c:--check-certificate=false -x 8 -s 8 -k 1M" --no-playlist -o "' + $outTemplate + '" "' + $Task.Url + '"'
    } else {
        $exe = $script:Aria2Exe
        # v15: a stored temporary signed link can never resume - refuse it
        # here too (tasks restored from an old tasks.json may carry one).
        $temp = Test-TempSignedUrl $Task.Url
        if ($null -ne $temp) {
            $Task.State = 'Failed'
            $Task.Percent = -1
            $Task.FailReason = '临时链接已过期'
            $Task.FailDetail = '这条链接是跳转后的临时签名链接（约 1 小时过期、还绑出口 IP），存下来续传永远是失败。请删掉这条任务，改粘原始链接：GitHub 用 github.com/<作者>/<仓库>/releases/download/<版本>/' + $temp.FileName + ' 这种没跳转之前的地址；Hugging Face 用 huggingface.co 或 hf-mirror.com 的 resolve 地址。'
            $Task.ProgressText = $Task.FailReason
            Set-Status ('失败：' + $Task.Name + ' - ' + $Task.FailReason + '。请改粘原始链接重新添加。')
            Update-TaskRow $Task
            Save-Tasks
            Write-ErrorLog $Task
            return
        }
        # v15: re-validate before every start/resume - following the
        # redirect here mints a fresh signed URL for aria2, and a dead
        # link fails now with a readable reason.
        Set-Status ('正在校验链接（拿最新地址）：' + $Task.Name + ' …')
        $check = Resolve-Check $Task.Url
        if (-not $check.Ok) {
            $Task.State = 'Failed'
            $Task.Percent = -1
            $Task.FailReason = $check.Reason
            $Task.FailDetail = $check.Reason + '（开始下载前的链接校验就没通过，所以没启动下载）。修好后双击这一行会重新校验再续传。'
            $Task.ProgressText = $Task.FailReason
            Set-Status ('失败：' + $Task.Name + ' - ' + $check.Reason)
            Update-TaskRow $Task
            Save-Tasks
            Write-ErrorLog $Task
            return
        }
        $conn = Get-ConnCount $Task.Url
        $argString = '--check-certificate=false -x ' + $conn + ' -s ' + $conn + ' -k 1M -c --max-tries=10 --retry-wait=3 --connect-timeout=15 --timeout=30 --file-allocation=none --summary-interval=1 -d "' + $Task.Dir + '" "' + $Task.Url + '"'
    }
    try {
        $Task.Proc = Start-Process -FilePath $exe -ArgumentList $argString -PassThru -WindowStyle Hidden -RedirectStandardOutput $Task.OutLog -RedirectStandardError $Task.ErrLog
        $Task.State = 'Running'
    } catch {
        $Task.Proc = $null
        $Task.State = 'Failed'
        $Task.Percent = -1
        $Task.FailReason = '启动失败'
        $Task.FailDetail = '启动失败：' + $_.Exception.Message
        $Task.ProgressText = '启动失败'
        Set-Status ('启动失败：' + $_.Exception.Message)
    }
    Update-TaskRow $Task
    Save-Tasks
}

function Read-TaskLog {
    param($Task, [string]$Path, [string]$Kind)
    if (-not (Test-Path $Path)) { return }
    $fs = $null
    try {
        $fs = New-Object System.IO.FileStream($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        if ($Kind -eq 'out') { $pos = $Task.OutPos } else { $pos = $Task.ErrPos }
        if ($pos -gt $fs.Length) { $pos = 0 }
        $count = [int]($fs.Length - $pos)
        if ($count -le 0) { return }
        [void]$fs.Seek($pos, [System.IO.SeekOrigin]::Begin)
        $buffer = New-Object byte[] $count
        $read = $fs.Read($buffer, 0, $count)
        if ($read -le 0) { return }
        if ($Kind -eq 'out') { $Task.OutPos = $pos + $read } else { $Task.ErrPos = $pos + $read }
        $text = [System.Text.Encoding]::UTF8.GetString($buffer, 0, $read)
        if ($text) {
            $Task.Tail += $text
            if ($Task.Tail.Length -gt 8192) { $Task.Tail = $Task.Tail.Substring($Task.Tail.Length - 8192) }
        }
    } catch {
        # file busy etc. - just try again on the next tick
    } finally {
        if ($fs) { $fs.Dispose() }
    }
}

function Update-TaskProgress {
    param($Task)
    # Scan the log tail line by line, starting from the LAST line: the first
    # progress line found from the end is the newest one. (Taking the first
    # match instead would pin the display to the 0% line printed at startup.)
    $tail = $Task.Tail -replace "`r", "`n"
    $lines = $tail -split "`n"
    for ($i = $lines.Count - 1; $i -ge 0; $i--) {
        $line = $lines[$i]
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        # aria2 file progress: [#id 1.2MiB/9.6MiB(12%) CN:16 DL:5.6MiB ETA:1s]
        $am = [regex]::Match($line, '\((\d+(?:\.\d+)?)%\)')
        if ($am.Success) {
            $Task.Percent = [double]$am.Groups[1].Value
            $text = $am.Groups[1].Value + '%'
            $sm = [regex]::Match($line, 'DL:([0-9.]+[A-Za-z]+)')
            if ($sm.Success) { $text += ' - ' + $sm.Groups[1].Value + '/s' }
            $Task.ProgressText = $text
            return
        }
        # yt-dlp progress: [download]  45.2% of 100.00MiB at 5.00MiB/s ETA 00:11
        $ym = [regex]::Match($line, '\[download\]\s+(\d+(?:\.\d+)?)%')
        if ($ym.Success) {
            $Task.Percent = [double]$ym.Groups[1].Value
            $text = $ym.Groups[1].Value + '%'
            $sm = [regex]::Match($line, 'at\s+([0-9.]+\s*[A-Za-z]+/s)')
            if ($sm.Success) { $text += ' - ' + $sm.Groups[1].Value }
            $Task.ProgressText = $text
            return
        }
    }
}

function Finish-Task {
    param($Task)
    # PS 5.1 quirk (proven by the 2026-12-02 diagnostic log: aria2 printed
    # 'Download complete' / stat OK, yet the task was marked Failed): with
    # redirected output, ExitCode stays $null unless WaitForExit() runs
    # first. Call it, and if the code is STILL unknown, believe the tool's
    # own log / the finished file on disk instead of guessing 'failed'.
    try { [void]$Task.Proc.WaitForExit() } catch { }
    Read-TaskLog $Task $Task.OutLog 'out'
    Read-TaskLog $Task $Task.ErrLog 'err'
    $code = $null
    try { $code = $Task.Proc.ExitCode } catch { }
    $Task.Proc = $null
    $succeeded = ($code -eq 0)
    if ((-not $succeeded) -and ($null -eq $code) -and (-not $Task.StoppedByUser)) {
        $tailText = [string]$Task.Tail
        if (($tailText -match 'Download complete:') -or ($tailText -match '\(OK\):download completed') -or ($tailText -match '\[download\]\s+100%')) {
            $succeeded = $true
        } else {
            $exactPath = Join-Path $Task.Dir $Task.Name
            if ((Test-Path $exactPath -PathType Leaf) -and (-not (Test-Path ($exactPath + '.aria2')))) {
                $succeeded = $true
            } else {
                $cand = Get-ChildItem -Path $Task.Dir -File -ErrorAction SilentlyContinue |
                        Where-Object { $_.Name -notlike '*.aria2' -and $_.Name -notlike '*.part' -and $_.Name -notlike '*.ytdl' -and $_.LastWriteTime -ge $Task.StartTime } |
                        Sort-Object LastWriteTime -Descending |
                        Select-Object -First 1
                if ($cand -and (-not (Test-Path ($cand.FullName + '.aria2')))) { $succeeded = $true }
            }
        }
    }
    if ($Task.StoppedByUser) {
        $Task.State = 'Stopped'
    } elseif ($succeeded) {
        $Task.State = 'Done'
        $Task.Percent = 100
        Play-CompleteSound
        $f = Get-TaskFile $Task
        if ((-not $f) -or ($f.LastWriteTime -lt $Task.StartTime)) {
            $timed = Get-ChildItem -Path $Task.Dir -File -ErrorAction SilentlyContinue |
                 Where-Object { $_.Name -notlike '*.aria2' -and $_.Name -notlike '*.part' -and $_.Name -notlike '*.ytdl' -and $_.LastWriteTime -ge $Task.StartTime } |
                 Sort-Object LastWriteTime -Descending |
                 Select-Object -First 1
            if ($timed) { $f = $timed }
        }
        if ($f) {
            $Task.Name = $f.Name
            $Task.Item.Text = $f.Name
            $Task.ProgressText = Format-Size $f.Length
            Set-Status ('完成：' + $f.FullName + '（大小 ' + $f.Length + ' 字节）')
        } else {
            $Task.ProgressText = '100%'
            Set-Status '一个任务下载完成了。'
        }
    } else {
        $Task.State = 'Failed'
        $reason = Get-FailReason $Task $code
        $Task.FailReason = $reason.Short
        $Task.FailDetail = $reason.Full
        if ($Task.Percent -lt 0) { $Task.ProgressText = $reason.Short }
        Set-Status ('失败：' + $Task.Name + ' - ' + $reason.Full)
        Write-ErrorLog $Task
    }
    Update-TaskRow $Task
    Save-Tasks
}

function Kill-TaskTree {
    param($Task)
    # taskkill /T takes down the whole tree: a video task's yt-dlp plus the
    # aria2c / ffmpeg children it spawned (killing yt-dlp alone orphans them).
    if (($null -ne $Task.Proc) -and (-not $Task.Proc.HasExited)) {
        try {
            Start-Process -FilePath 'taskkill.exe' -ArgumentList ('/PID ' + $Task.Proc.Id + ' /T /F') -WindowStyle Hidden -Wait -ErrorAction Stop
        } catch {
            try { $Task.Proc.Kill() } catch { }
        }
    }
}

function Pump-Tasks {
    $running = @($script:Tasks | Where-Object { $_.State -eq 'Running' }).Count
    foreach ($t in $script:Tasks) {
        if ($running -ge $MaxRunning) { break }
        if ($t.State -eq 'Waiting') {
            Start-Task $t
            if ($t.State -eq 'Running') { $running++ }
        }
    }
}

# ---------------- events ----------------

$btnBrowse.Add_Click({
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = '选一个保存下载文件的文件夹'
    if (Test-Path $txtDir.Text) { $dlg.SelectedPath = $txtDir.Text }
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $txtDir.Text = $dlg.SelectedPath
    }
})

$btnAddFile.Add_Click({
    $inputs = Get-Inputs
    if ($null -eq $inputs) { return }
    $temp = Test-TempSignedUrl $inputs[0]
    if ($null -ne $temp) {
        [System.Windows.Forms.MessageBox]::Show(('你粘的是一条临时签名链接（跳转之后的那种地址，约 1 小时就过期、还绑出口 IP），用它下载中途一断就永远续不上，这正是以前老失败的原因。' + "`r`n`r`n" + '请改粘跳转之前的原始链接：' + "`r`n" + '· GitHub：github.com/<作者>/<仓库>/releases/download/<版本>/' + $temp.FileName + "`r`n" + '· Hugging Face：huggingface.co 或 hf-mirror.com 上的 resolve 地址'), '这条链接不能用') | Out-Null
        return
    }
    $task = New-Task -Type 'file' -Url $inputs[0] -Dir $inputs[1]
    Save-Tasks
    $task.Item.SubItems[3].Text = '准备工具…'
    [System.Windows.Forms.Application]::DoEvents()
    if (-not (Ensure-ToolsFor 'file')) {
        $task.State = 'Failed'
        $task.FailReason = '工具未备齐'
        $task.FailDetail = 'aria2 没备齐（自动下载失败，多半是网络问题），连好网双击这一行重试。'
        $task.ProgressText = '工具未备齐'
        Update-TaskRow $task
        Save-Tasks
        return
    }
    $task.State = 'Waiting'
    Update-TaskRow $task
    $txtUrl.Clear()
    [void]$txtUrl.Focus()
    Set-Status '任务已添加。'
    Pump-Tasks
})

$btnAddVideo.Add_Click({
    $inputs = Get-Inputs
    if ($null -eq $inputs) { return }
    $task = New-Task -Type 'video' -Url $inputs[0] -Dir $inputs[1]
    Save-Tasks
    $task.Item.SubItems[3].Text = '准备工具…'
    [System.Windows.Forms.Application]::DoEvents()
    if (-not (Ensure-ToolsFor 'video')) {
        $task.State = 'Failed'
        $task.FailReason = '工具未备齐'
        $task.FailDetail = 'yt-dlp / ffmpeg 没备齐（自动下载失败，多半是网络问题），连好网双击这一行重试。'
        $task.ProgressText = '工具未备齐'
        Update-TaskRow $task
        Save-Tasks
        return
    }
    $task.State = 'Waiting'
    Update-TaskRow $task
    $txtUrl.Clear()
    [void]$txtUrl.Focus()
    Set-Status '视频任务已添加。（提醒：YouTube 等国外站点要先开代理的全局/TUN 模式；B站、抖音可直接下。）'
    Pump-Tasks
})

$btnStopSel.Add_Click({
    $sel = @($list.SelectedItems)
    if ($sel.Count -eq 0) { Set-Status '先在列表里点选要停止的任务。'; return }
    foreach ($item in $sel) {
        $t = $item.Tag
        if ($t.State -eq 'Running') {
            $t.StoppedByUser = $true
            Kill-TaskTree $t
            $t.Proc = $null
            $t.State = 'Stopped'
            Update-TaskRow $t
        } elseif ($t.State -eq 'Waiting') {
            $t.State = 'Stopped'
            Update-TaskRow $t
        }
    }
    Save-Tasks
    Set-Status '已停止选中的任务。已经下好的部分不会丢，双击那一行可以接着下。'
    Pump-Tasks
})

$btnRemoveSel.Add_Click({
    $sel = @($list.SelectedItems)
    if ($sel.Count -eq 0) { Set-Status '先在列表里点选要移除的任务。'; return }
    foreach ($item in $sel) {
        $t = $item.Tag
        if ($t.State -eq 'Running') {
            $t.StoppedByUser = $true
            Kill-TaskTree $t
            $t.Proc = $null
        }
        Remove-Item $t.OutLog -Force -ErrorAction SilentlyContinue
        Remove-Item $t.ErrLog -Force -ErrorAction SilentlyContinue
        [void]$script:Tasks.Remove($t)
        $list.Items.Remove($item)
    }
    Save-Tasks
    Set-Status '已移除选中的任务（已下载的文件没动）。'
    Pump-Tasks
})

$btnCopyLog.Add_Click({
    try {
        $log = Get-DiagnosticLog
        [System.Windows.Forms.Clipboard]::SetText($log)
        Set-Status '日志已复制到剪贴板。去聊天里粘贴（Ctrl+V）发回来就行，我照着修。'
    } catch {
        # clipboard busy etc.: fall back to a file the user can attach instead
        try {
            $fallback = Join-Path $ScriptDir 'diagnostic-log.txt'
            [System.IO.File]::WriteAllText($fallback, (Get-DiagnosticLog), (New-Object System.Text.UTF8Encoding($false)))
            Set-Status ('复制没成功，日志已存成文件：' + $fallback + '，把这个文件发回来也行。')
        } catch {
            Set-Status '日志也没存成，截个图发回来吧。'
        }
    }
})

$btnOpenFile.Add_Click({
    $sel = @($list.SelectedItems)
    if ($sel.Count -eq 0) { Set-Status '先在列表里点选一个任务。'; return }
    $t = $sel[0].Tag
    $f = Get-TaskFile $t
    if ($f) {
        Start-Process $f.FullName
        Set-Status ('已打开：' + $f.FullName)
    } else {
        Set-Status '没找到这个任务的文件，可能还没下完，或已被移动/删除。'
    }
})

$btnOpenFolder.Add_Click({
    $sel = @($list.SelectedItems)
    if ($sel.Count -eq 0) { Set-Status '先在列表里点选一个任务。'; return }
    $t = $sel[0].Tag
    $f = Get-TaskFile $t
    if ($f) {
        Start-Process 'explorer.exe' -ArgumentList ('/select,"' + $f.FullName + '"')
    } elseif (Test-Path $t.Dir) {
        Start-Process 'explorer.exe' -ArgumentList ('"' + $t.Dir + '"')
    } else {
        Set-Status '保存文件夹不存在了。'
    }
})

$list.Add_DoubleClick({
    if ($list.SelectedItems.Count -eq 0) { return }
    $t = $list.SelectedItems[0].Tag
    if ($t.State -eq 'Done') {
        $f = Get-TaskFile $t
        if ($f) {
            Start-Process $f.FullName
            Set-Status ('已打开：' + $f.FullName)
        } else {
            Set-Status '没找到这个任务的文件，可能已被移动/删除。'
        }
        return
    }
    if (($t.State -eq 'Failed') -or ($t.State -eq 'Stopped')) {
        $t.State = 'Waiting'
        $t.ProgressText = ''
        $t.Percent = -1
        $t.FailReason = ''
        $t.FailDetail = ''
        Update-TaskRow $t
        Save-Tasks
        Set-Status '已重新排队，马上接着下（续传）。'
        Pump-Tasks
    }
})

$form.Add_FormClosing({
    foreach ($t in @($script:Tasks)) {
        if ($t.State -eq 'Running') {
            $t.StoppedByUser = $true
            Kill-TaskTree $t
            $t.State = 'Stopped'
        }
    }
    Save-Tasks
})

$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 600
$timer.Add_Tick({
    foreach ($t in @($script:Tasks)) {
        if (($t.State -eq 'Running') -and ($null -ne $t.Proc)) {
            Read-TaskLog $t $t.OutLog 'out'
            Read-TaskLog $t $t.ErrLog 'err'
            if ($t.Proc.HasExited) {
                Finish-Task $t
            } else {
                $wasPct = $t.Percent
                Update-TaskProgress $t
                Update-TaskRow $t
                if (($wasPct -lt 100) -and ($t.Percent -ge 100)) { Save-Tasks }
            }
        }
    }
    Pump-Tasks
})
$timer.Start()

$restoredCount = Restore-Tasks
if ($restoredCount -gt 0) {
    Set-Status ('已恢复上次的 ' + $restoredCount + ' 条任务记录；没下完的双击那一行就能接着下（续传）。')
} else {
    Set-Status '粘链接，点「下载文件」或「下载视频」添加任务；双击已完成的任务 = 打开文件，双击失败的 = 续传。'
}

[void]$form.ShowDialog()
