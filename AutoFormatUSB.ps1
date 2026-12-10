<#
  AutoFormatUSB.ps1 — 視窗開著時，插入的 USB 隨身碟會自動格式化；關掉視窗就停止。
  請用同資料夾的 AutoFormat.bat 啟動（會自動要求系統管理員權限）。

  可選參數（可加在 bat 後面，例如  AutoFormat.bat -FileSystem NTFS -Label LAB）：
    -FileSystem exFAT|FAT32|NTFS   預設 exFAT（FAT32 只能用在 32GB 以下）
    -Label      "USB"              磁碟標籤（exFAT 最多 15 字、FAT32 最多 11 字）
    -MaxSizeGB  256                超過這個容量的 USB 磁碟會略過（避免誤格外接硬碟），0 = 不限制
    -DelaySeconds 3                偵測到後倒數幾秒再格式化，期間拔掉就取消

  安全機制：
    * 只處理 BusType = USB 的磁碟，排除開機碟 / 系統碟 / 唯讀碟
    * 開啟當下已插著的 USB 磁碟不會動，只處理之後新插入的
    * 根目錄有 .noformat 檔案的隨身碟會略過

  紀錄（放在腳本同一個資料夾）：
    format_history.csv  每一顆的格式化結果，可直接用 Excel 開
    log.txt             詳細執行紀錄
#>
[CmdletBinding()]
param(
    [ValidateSet('exFAT', 'FAT32', 'NTFS')]
    [string]$FileSystem = 'exFAT',
    [string]$Label = 'USB',
    [int]$MaxSizeGB = 256,
    [int]$DelaySeconds = 3,
    [int]$PollSeconds = 2,
    [string]$ScriptDir = $PSScriptRoot
)

$ErrorActionPreference = 'Stop'
$LogFile     = Join-Path $ScriptDir 'log.txt'
$HistoryFile = Join-Path $ScriptDir 'format_history.csv'
$script:Count = 0

function Write-Log([string]$Msg, [string]$Color = 'Gray') {
    $line = '[{0}] {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Msg
    Add-Content -Path $LogFile -Value $line -Encoding UTF8
    Write-Host $line -ForegroundColor $Color
}

# 寫一筆格式化紀錄到 CSV（UTF-8 with BOM，Excel 開中文不會亂碼）
function Add-History($Disk, [string]$Result, [string]$Letter = '', [string]$Note = '') {
    [pscustomobject]@{
        時間       = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        結果       = $Result
        型號       = $Disk.FriendlyName
        序號       = ("$($Disk.SerialNumber)").Trim()
        容量GB     = [math]::Round($Disk.Size / 1GB, 1)
        檔案系統   = $FileSystem
        標籤       = $Label
        磁碟機代號 = $Letter
        備註       = $Note
        電腦       = $env:COMPUTERNAME
    } | Export-Csv -Path $HistoryFile -Append -NoTypeInformation -Encoding UTF8
}

function Update-Title {
    $host.UI.RawUI.WindowTitle = "USB 自動格式化 — 執行中（本次已格式化 $script:Count 顆）— 按 Ctrl+C 停止"
}

function Test-Admin {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    ([Security.Principal.WindowsPrincipal]$id).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Test-HasNoFormatMarker($Disk) {
    foreach ($p in @(Get-Partition -DiskNumber $Disk.Number -ErrorAction SilentlyContinue)) {
        if ($p.DriveLetter -and (Test-Path ("{0}:\.noformat" -f $p.DriveLetter))) { return $true }
    }
    return $false
}

function Format-UsbDisk($Disk) {
    $n = $Disk.Number
    $sizeGB = [math]::Round($Disk.Size / 1GB, 1)
    $name = "'$($Disk.FriendlyName)' ${sizeGB}GB"

    if ($Disk.Size -le 0)                { Write-Log "略過 ${name}：沒有媒體" 'DarkGray'; return }
    if ($Disk.IsBoot -or $Disk.IsSystem) { Write-Log "略過 ${name}：開機/系統碟" 'Yellow'; Add-History $Disk '略過' '' '開機/系統碟'; return }
    if ($Disk.IsReadOnly)                { Write-Log "略過 ${name}：唯讀" 'Yellow'; Add-History $Disk '略過' '' '唯讀'; return }
    if ($MaxSizeGB -gt 0 -and $sizeGB -gt $MaxSizeGB) {
        Write-Log "略過 ${name}：超過 ${MaxSizeGB}GB 上限" 'Yellow'; Add-History $Disk '略過' '' "超過 ${MaxSizeGB}GB"; return
    }
    if (Test-HasNoFormatMarker $Disk)    { Write-Log "略過 ${name}：根目錄有 .noformat" 'Yellow'; Add-History $Disk '略過' '' '.noformat 白名單'; return }

    Write-Log "偵測到 ${name}，$DelaySeconds 秒後格式化（現在拔掉可取消）…" 'Cyan'
    for ($i = $DelaySeconds; $i -gt 0; $i--) {
        Write-Host "  $i..." -ForegroundColor Cyan
        [console]::Beep(880, 200); Start-Sleep -Milliseconds 800
    }

    $Disk = Get-Disk -Number $n -ErrorAction SilentlyContinue
    if (-not $Disk -or $Disk.BusType -ne 'USB') { Write-Log "取消：${name} 已被移除" 'Yellow'; return }

    try {
        if ($Disk.IsOffline) { Set-Disk -Number $n -IsOffline $false }
        if ($Disk.PartitionStyle -ne 'RAW') {
            Clear-Disk -Number $n -RemoveData -RemoveOEM -Confirm:$false
        }
        Initialize-Disk -Number $n -PartitionStyle MBR -ErrorAction SilentlyContinue
        # 不分配磁碟機代號 → 不會跳出檔案總管 / 「需要格式化」視窗（拔掉重插就會有代號）
        $part = New-Partition -DiskNumber $n -UseMaximumSize
        $part | Format-Volume -FileSystem $FileSystem -NewFileSystemLabel $Label -Confirm:$false -Force | Out-Null
        $script:Count++
        Write-Log "完成：${name}  ($FileSystem, '$Label')  [本次第 $script:Count 顆]，可以拔了" 'Green'
        Add-History $Disk '成功'
        Update-Title
        [console]::Beep(1500, 120); [console]::Beep(1500, 120); [console]::Beep(2000, 300)
    } catch {
        Write-Log "失敗：${name} — $($_.Exception.Message)" 'Red'
        Add-History $Disk '失敗' '' $_.Exception.Message
        [console]::Beep(300, 700)
    }
}

# ---------- main ----------
if (-not (Test-Admin)) {
    Write-Host '需要系統管理員權限，請用 AutoFormat.bat 啟動。' -ForegroundColor Red
    exit 1
}

# 視窗置頂
try {
    Add-Type -Namespace Win32 -Name Native -MemberDefinition @'
[DllImport("kernel32.dll")] public static extern IntPtr GetConsoleWindow();
[DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);
[DllImport("user32.dll")] public static extern IntPtr GetSystemMenu(IntPtr hWnd, bool bRevert);
[DllImport("user32.dll")] public static extern bool DeleteMenu(IntPtr hMenu, uint uPosition, uint uFlags);
'@
    $hwnd = [Win32.Native]::GetConsoleWindow()
    # HWND_TOPMOST = -1, SWP_NOSIZE | SWP_NOMOVE = 0x3
    [Win32.Native]::SetWindowPos($hwnd, [IntPtr](-1), 0, 0, 0, 0, 0x3) | Out-Null
    # 停用右上角 X（SC_CLOSE = 0xF060），強制用 Ctrl+C 結束，才能把自動播放設定還原
    [Win32.Native]::DeleteMenu([Win32.Native]::GetSystemMenu($hwnd, $false), 0xF060, 0x0) | Out-Null
} catch { }

# 暫時關閉 Windows「自動播放」，避免每插一顆就開一個檔案總管
$AutoplayKey    = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\AutoplayHandlers'
$AutoplayBackup = Join-Path $ScriptDir 'autoplay_backup.txt'
if (-not (Test-Path $AutoplayBackup)) {   # 上次若異常結束，備份檔還在，就沿用舊的原始值
    $orig = (Get-ItemProperty -Path $AutoplayKey -Name DisableAutoplay -ErrorAction SilentlyContinue).DisableAutoplay
    if ($null -eq $orig) { $orig = 0 }
    Set-Content -Path $AutoplayBackup -Value $orig
}
if (-not (Test-Path $AutoplayKey)) { New-Item -Path $AutoplayKey -Force | Out-Null }
Set-ItemProperty -Path $AutoplayKey -Name DisableAutoplay -Value 1 -Type DWord

Update-Title
Write-Host '==================================================' -ForegroundColor Magenta
Write-Host '  USB 自動格式化 — 執行中' -ForegroundColor Magenta
Write-Host "  設定：$FileSystem / 標籤 '$Label' / 上限 ${MaxSizeGB}GB / 倒數 ${DelaySeconds}s" -ForegroundColor Magenta
Write-Host '  按 Ctrl+C 停止（停止時會自動恢復「自動播放」）' -ForegroundColor Magenta
Write-Host "  紀錄：$HistoryFile" -ForegroundColor Magenta
Write-Host '==================================================' -ForegroundColor Magenta

$known = @{}
Get-Disk | Where-Object BusType -eq 'USB' | ForEach-Object { $known[$_.UniqueId] = $true }
Write-Log "開始監看，忽略目前已插入的 $($known.Count) 顆 USB 磁碟" 'White'
[console]::Beep(1200, 150); [console]::Beep(1600, 150)

try {
    while ($true) {
        $current = @(Get-Disk -ErrorAction SilentlyContinue | Where-Object BusType -eq 'USB')
        $ids = @{}
        foreach ($d in $current) {
            $ids[$d.UniqueId] = $true
            if (-not $known.ContainsKey($d.UniqueId)) {
                $known[$d.UniqueId] = $true
                Start-Sleep -Seconds 1   # 等系統掛載完成
                Format-UsbDisk $d
            }
        }
        # 拔掉的從清單移除，下次再插就會再格式化
        foreach ($k in @($known.Keys)) { if (-not $ids.ContainsKey($k)) { $known.Remove($k) } }
        Start-Sleep -Seconds $PollSeconds
    }
} finally {
    if (Test-Path $AutoplayBackup) {
        $orig = [int](Get-Content $AutoplayBackup | Select-Object -First 1)
        Set-ItemProperty -Path $AutoplayKey -Name DisableAutoplay -Value $orig -Type DWord
        Remove-Item $AutoplayBackup -Force
    }
    Write-Log "停止監看，本次共格式化 $script:Count 顆，已恢復自動播放設定" 'White'
}
