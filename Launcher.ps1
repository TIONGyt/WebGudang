#Requires -Version 5.1
<#
  WebGudang Desktop Launcher GUI (PowerShell WinForms)
  - Deteksi otomatis Node.js, NPM, Git, node_modules, dan struktur data/
  - Unduh versi portable otomatis ke folder tools\node\ dan tools\git\
  - Organisir seluruh data otomatis di dalam folder data\
  - Start / Stop server WebGudang (http://localhost:3000)
  - Update Git: Upload (Push) & Download (Pull) langsung dari Launcher
#>

[CmdletBinding()]
param()

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$Script:RootDir        = Split-Path -Parent $MyInvocation.MyCommand.Path
$Script:ToolsDir       = Join-Path $Script:RootDir "tools"
$Script:ToolsNodeDir   = Join-Path $Script:ToolsDir "node"
$Script:ToolsGitDir    = Join-Path $Script:ToolsDir "git"
$Script:DataDir        = Join-Path $Script:RootDir "data"
$Script:DataConfigDir  = Join-Path $Script:DataDir "config"
$Script:DataBackupsDir = Join-Path $Script:DataDir "backups"
$Script:DataLogsDir    = Join-Path $Script:DataDir "logs"
$Script:DataExportsDir = Join-Path $Script:DataDir "exports"
$Script:GitConfigFile  = Join-Path $Script:DataConfigDir "git-sync.json"
$Script:LogFile        = Join-Path $Script:DataLogsDir "launcher.log"
$Script:ServerProcess  = $null

$Script:NodePortableVer = "v22.14.0"
$Script:MinGitUrl       = "https://github.com/git-for-windows/git/releases/download/v2.47.1.windows.2/MinGit-2.47.1.2-64-bit.zip"

function Ensure-OrganizedDirs {
    $dirs = @(
        $Script:ToolsDir,
        $Script:ToolsNodeDir,
        $Script:ToolsGitDir,
        $Script:DataDir,
        (Join-Path $Script:DataDir "users"),
        (Join-Path $Script:DataDir "master"),
        (Join-Path $Script:DataDir "gudang"),
        $Script:DataBackupsDir,
        $Script:DataConfigDir,
        $Script:DataLogsDir,
        $Script:DataExportsDir
    )
    foreach ($d in $dirs) {
        if (-not (Test-Path $d)) {
            New-Item -ItemType Directory -Path $d -Force | Out-Null
        }
    }
}

function Mask-Secrets([string]$Text) {
    if ([string]::IsNullOrEmpty($Text)) { return "" }
    return [regex]::Replace($Text, "https://[^@\s]+@", "https://***@")
}

function Write-LauncherLog([string]$Tag, [string]$Message) {
    Ensure-OrganizedDirs
    $safe = Mask-Secrets $Message
    $stamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    $line = "[$stamp] [$Tag] $safe"
    Add-Content -Path $Script:LogFile -Value $line -Encoding UTF8
    if ($Script:LogBox -and -not $Script:LogBox.IsDisposed) {
        $Script:LogBox.AppendText("$line`r`n")
        $Script:LogBox.SelectionStart = $Script:LogBox.Text.Length
        $Script:LogBox.ScrollToCaret()
    }
}

function Ensure-GitIgnore {
    $ignorePath = Join-Path $Script:RootDir ".gitignore"
    $required = @("node_modules/", "tools/", "data/config/git-sync.json", "data/logs/", ".env")
    $existing = @()
    if (Test-Path $ignorePath) {
        $existing = Get-Content -Path $ignorePath -Encoding UTF8
    }
    $updated = New-Object System.Collections.ArrayList
    foreach ($l in $existing) { [void]$updated.Add($l) }
    $changed = $false
    foreach ($req in $required) {
        if ($updated -notcontains $req) {
            [void]$updated.Add($req)
            $changed = $true
        }
    }
    if ($changed -or -not (Test-Path $ignorePath)) {
        Set-Content -Path $ignorePath -Value $updated -Encoding UTF8
    }
}

function Find-PortableNode {
    if (-not (Test-Path $Script:ToolsNodeDir)) { return $null }
    $direct = Join-Path $Script:ToolsNodeDir "node.exe"
    if (Test-Path $direct) { return $direct }
    $found = Get-ChildItem -Path $Script:ToolsNodeDir -Filter "node.exe" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($found) { return $found.FullName }
    return $null
}

function Find-PortableGit {
    if (-not (Test-Path $Script:ToolsGitDir)) { return $null }
    $candidates = @(
        (Join-Path $Script:ToolsGitDir "cmd\git.exe"),
        (Join-Path $Script:ToolsGitDir "bin\git.exe"),
        (Join-Path $Script:ToolsGitDir "git.exe")
    )
    foreach ($c in $candidates) {
        if (Test-Path $c) { return $c }
    }
    $found = Get-ChildItem -Path $Script:ToolsGitDir -Filter "git.exe" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($found) { return $found.FullName }
    return $null
}

function Resolve-NodeExe {
    $portable = Find-PortableNode
    if ($portable) { return @{ Path = $portable; Source = "Portable (tools\node)" } }
    $cmd = Get-Command node -ErrorAction SilentlyContinue
    if ($cmd) { return @{ Path = $cmd.Source; Source = "Sistem" } }
    return $null
}

function Resolve-NpmCmd {
    $portableNode = Find-PortableNode
    if ($portableNode) {
        $dir = Split-Path -Parent $portableNode
        $npm = Join-Path $dir "npm.cmd"
        if (Test-Path $npm) { return @{ Path = $npm; Source = "Portable (tools\node)" } }
    }
    $cmd = Get-Command npm.cmd -ErrorAction SilentlyContinue
    if (-not $cmd) { $cmd = Get-Command npm -ErrorAction SilentlyContinue }
    if ($cmd) { return @{ Path = $cmd.Source; Source = "Sistem" } }
    return $null
}

function Resolve-GitExe {
    $portable = Find-PortableGit
    if ($portable) { return @{ Path = $portable; Source = "Portable (tools\git)" } }
    $cmd = Get-Command git -ErrorAction SilentlyContinue
    if ($cmd) { return @{ Path = $cmd.Source; Source = "Sistem" } }
    return $null
}

function Invoke-ProcessCapture([string]$FilePath, [string[]]$Arguments, [string]$WorkingDir = $Script:RootDir) {
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $FilePath
    $psi.WorkingDirectory = $WorkingDir
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $escaped = $Arguments | ForEach-Object {
        if ($_ -match '[\s"]') { '"' + ($_ -replace '"', '\"') + '"' } else { $_ }
    }
    $psi.Arguments = ($escaped -join " ")
    $proc = New-Object System.Diagnostics.Process
    $proc.StartInfo = $psi
    [void]$proc.Start()
    $stdout = $proc.StandardOutput.ReadToEnd()
    $stderr = $proc.StandardError.ReadToEnd()
    $proc.WaitForExit()
    return @{
        ExitCode = $proc.ExitCode
        StdOut   = $stdout.Trim()
        StdErr   = $stderr.Trim()
    }
}

function Download-PortableNode {
    Ensure-OrganizedDirs
    $arch = if ([Environment]::Is64BitOperatingSystem) { "x64" } else { "x86" }
    $zipName = "node-$($Script:NodePortableVer)-win-$arch.zip"
    $url = "https://nodejs.org/dist/$($Script:NodePortableVer)/$zipName"
    $zipPath = Join-Path $Script:ToolsNodeDir $zipName
    Write-LauncherLog "TOOLS" "Mengunduh Node.js Portable ($($Script:NodePortableVer)) ke tools\node\..."
    [System.Windows.Forms.Application]::DoEvents()
    try {
        Invoke-WebRequest -Uri $url -OutFile $zipPath -UseBasicParsing
        Expand-Archive -Path $zipPath -DestinationPath $Script:ToolsNodeDir -Force
        Remove-Item -Path $zipPath -Force -ErrorAction SilentlyContinue
        Write-LauncherLog "TOOLS" "Node.js Portable berhasil dipasang di tools\node\."
        return $true
    } catch {
        Write-LauncherLog "ERROR" "Gagal mengunduh Node.js Portable: $($_.Exception.Message)"
        return $false
    }
}

function Download-PortableGit {
    Ensure-OrganizedDirs
    $zipPath = Join-Path $Script:ToolsGitDir "MinGit-portable.zip"
    Write-LauncherLog "TOOLS" "Mengunduh MinGit Portable ke tools\git\..."
    [System.Windows.Forms.Application]::DoEvents()
    try {
        Invoke-WebRequest -Uri $Script:MinGitUrl -OutFile $zipPath -UseBasicParsing
        Expand-Archive -Path $zipPath -DestinationPath $Script:ToolsGitDir -Force
        Remove-Item -Path $zipPath -Force -ErrorAction SilentlyContinue
        Write-LauncherLog "TOOLS" "MinGit Portable berhasil dipasang di tools\git\."
        return $true
    } catch {
        Write-LauncherLog "ERROR" "Gagal mengunduh MinGit Portable: $($_.Exception.Message)"
        return $false
    }
}

function Organize-DataFolder {
    Ensure-OrganizedDirs
    $moved = 0
    $legacyBackup = Join-Path $Script:RootDir "backup"
    if (Test-Path $legacyBackup) {
        Get-ChildItem -Path $legacyBackup -Filter "*.sqlite" -ErrorAction SilentlyContinue | ForEach-Object {
            $dst = Join-Path $Script:DataBackupsDir $_.Name
            if (-not (Test-Path $dst)) {
                Move-Item -Path $_.FullName -Destination $dst -Force
                $moved++
            } else {
                Remove-Item -Path $_.FullName -Force -ErrorAction SilentlyContinue
            }
        }
        if ((Get-ChildItem -Path $legacyBackup -ErrorAction SilentlyContinue | Measure-Object).Count -eq 0) {
            Remove-Item -Path $legacyBackup -Force -ErrorAction SilentlyContinue
        }
    }
    Write-LauncherLog "DATA" "Organisasi folder data\ selesai ($moved file cadangan dipindahkan ke data\backups\)."
}

function Load-GitConfig {
    Ensure-OrganizedDirs
    $default = [PSCustomObject]@{
        repoUrl   = ""
        branch    = "main"
        userName  = "Admin Gudang"
        userEmail = "admin@webgudang.local"
        token     = ""
    }
    if (-not (Test-Path $Script:GitConfigFile)) { return $default }
    try {
        $raw = Get-Content -Path $Script:GitConfigFile -Raw -Encoding UTF8 | ConvertFrom-Json
        return [PSCustomObject]@{
            repoUrl   = [string]($raw.repoUrl)
            branch    = if ($raw.branch) { [string]$raw.branch } else { "main" }
            userName  = if ($raw.userName) { [string]$raw.userName } else { "Admin Gudang" }
            userEmail = if ($raw.userEmail) { [string]$raw.userEmail } else { "admin@webgudang.local" }
            token     = [string]($raw.token)
        }
    } catch {
        return $default
    }
}

function Save-GitConfig($RepoUrl, $Branch, $UserName, $UserEmail, $Token) {
    Ensure-OrganizedDirs
    Ensure-GitIgnore
    $prev = Load-GitConfig
    $obj = [PSCustomObject]@{
        repoUrl   = $RepoUrl.Trim()
        branch    = if ($Branch.Trim()) { $Branch.Trim() } else { "main" }
        userName  = if ($UserName.Trim()) { $UserName.Trim() } else { "Admin Gudang" }
        userEmail = if ($UserEmail.Trim()) { $UserEmail.Trim() } else { "admin@webgudang.local" }
        token     = if ($Token.Trim()) { $Token.Trim() } else { $prev.token }
    }
    $obj | ConvertTo-Json -Depth 4 | Set-Content -Path $Script:GitConfigFile -Encoding UTF8
    Write-LauncherLog "GIT" "Konfigurasi Git disimpan ke data\config\git-sync.json (branch: $($obj.branch))."
    return $obj
}

function Build-AuthGitUrl([string]$RepoUrl, [string]$Token) {
    $clean = $RepoUrl.Trim()
    if ([string]::IsNullOrWhiteSpace($Token) -or -not $clean.StartsWith("https://")) {
        return $clean
    }
    try {
        $uri = [System.UriBuilder]$clean
        $uri.UserName = "x-access-token"
        $uri.Password = $Token.Trim()
        return $uri.Uri.AbsoluteUri
    } catch {
        return $clean
    }
}

function Invoke-GitUpload([string]$CommitMessage) {
    $git = Resolve-GitExe
    if (-not $git) {
        Write-LauncherLog "GIT" "Git belum terdeteksi. Mengunduh MinGit Portable ke tools\git\..."
        if (-not (Download-PortableGit)) { return }
        $git = Resolve-GitExe
    }
    $cfg = Load-GitConfig
    if ([string]::IsNullOrWhiteSpace($cfg.repoUrl)) {
        [System.Windows.Forms.MessageBox]::Show("Isi dan simpan URL Repository Git terlebih dahulu.", "WebGudang Launcher", "OK", "Warning") | Out-Null
        return
    }
    Ensure-GitIgnore
    Write-LauncherLog "GIT" "Memulai Upload (Push) ke branch $($cfg.branch)..."
    [System.Windows.Forms.Application]::DoEvents()

    if (-not (Test-Path (Join-Path $Script:RootDir ".git"))) {
        $r = Invoke-ProcessCapture $git.Path @("init", "-b", $cfg.branch)
        if ($r.StdOut) { Write-LauncherLog "GIT" $r.StdOut }
    }
    [void](Invoke-ProcessCapture $git.Path @("config", "user.name", $cfg.userName))
    [void](Invoke-ProcessCapture $git.Path @("config", "user.email", $cfg.userEmail))
    [void](Invoke-ProcessCapture $git.Path @("add", "-A"))

    $msg = if ([string]::IsNullOrWhiteSpace($CommitMessage)) {
        "Update WebGudang $((Get-Date).ToString('yyyy-MM-dd HH:mm:ss'))"
    } else {
        $CommitMessage.Trim()
    }
    $cRes = Invoke-ProcessCapture $git.Path @("commit", "-m", $msg)
    if ($cRes.ExitCode -ne 0 -and ($cRes.StdOut + $cRes.StdErr) -notmatch "nothing to commit") {
        Write-LauncherLog "ERROR" "Git commit gagal: $($cRes.StdErr) $($cRes.StdOut)"
        return
    } elseif ($cRes.StdOut) {
        Write-LauncherLog "GIT" $cRes.StdOut
    }

    $remCheck = Invoke-ProcessCapture $git.Path @("remote", "set-url", "origin", $cfg.repoUrl)
    if ($remCheck.ExitCode -ne 0) {
        [void](Invoke-ProcessCapture $git.Path @("remote", "add", "origin", $cfg.repoUrl))
    }

    $pushUrl = Build-AuthGitUrl $cfg.repoUrl $cfg.token
    $pRes = Invoke-ProcessCapture $git.Path @("push", "-u", $pushUrl, "HEAD:$($cfg.branch)")
    if ($pRes.ExitCode -eq 0) {
        Write-LauncherLog "GIT" "Upload (Push) ke Git BERHASIL ke branch $($cfg.branch)."
        [System.Windows.Forms.MessageBox]::Show("Upload (Push) ke Git berhasil!", "WebGudang Launcher", "OK", "Information") | Out-Null
    } else {
        Write-LauncherLog "ERROR" "Upload (Push) gagal: $($pRes.StdErr) $($pRes.StdOut)"
        [System.Windows.Forms.MessageBox]::Show("Upload ke Git gagal. Periksa log di bagian bawah.", "WebGudang Launcher", "OK", "Error") | Out-Null
    }
}

function Invoke-GitDownload {
    $git = Resolve-GitExe
    if (-not $git) {
        Write-LauncherLog "GIT" "Git belum terdeteksi. Mengunduh MinGit Portable ke tools\git\..."
        if (-not (Download-PortableGit)) { return }
        $git = Resolve-GitExe
    }
    $cfg = Load-GitConfig
    if ([string]::IsNullOrWhiteSpace($cfg.repoUrl)) {
        [System.Windows.Forms.MessageBox]::Show("Isi dan simpan URL Repository Git terlebih dahulu.", "WebGudang Launcher", "OK", "Warning") | Out-Null
        return
    }
    Ensure-GitIgnore
    Write-LauncherLog "GIT" "Memulai Download (Pull) dari branch $($cfg.branch)..."
    [System.Windows.Forms.Application]::DoEvents()

    if (-not (Test-Path (Join-Path $Script:RootDir ".git"))) {
        [void](Invoke-ProcessCapture $git.Path @("init", "-b", $cfg.branch))
    }
    $remCheck = Invoke-ProcessCapture $git.Path @("remote", "set-url", "origin", $cfg.repoUrl)
    if ($remCheck.ExitCode -ne 0) {
        [void](Invoke-ProcessCapture $git.Path @("remote", "add", "origin", $cfg.repoUrl))
    }

    $pullUrl = Build-AuthGitUrl $cfg.repoUrl $cfg.token
    $fRes = Invoke-ProcessCapture $git.Path @("fetch", $pullUrl, $cfg.branch)
    if ($fRes.ExitCode -ne 0) {
        Write-LauncherLog "ERROR" "Git fetch gagal: $($fRes.StdErr) $($fRes.StdOut)"
        [System.Windows.Forms.MessageBox]::Show("Download dari Git gagal. Periksa log di bagian bawah.", "WebGudang Launcher", "OK", "Error") | Out-Null
        return
    }
    $pRes = Invoke-ProcessCapture $git.Path @("pull", "--ff-only", $pullUrl, $cfg.branch)
    if ($pRes.ExitCode -eq 0) {
        Write-LauncherLog "GIT" "Download (Pull) dari Git BERHASIL: $($pRes.StdOut)"
        [System.Windows.Forms.MessageBox]::Show("Download (Pull) dari Git berhasil!", "WebGudang Launcher", "OK", "Information") | Out-Null
    } else {
        Write-LauncherLog "ERROR" "Git pull gagal: $($pRes.StdErr) $($pRes.StdOut)"
        [System.Windows.Forms.MessageBox]::Show("Pull gagal (kemungkinan ada konflik lokal). Periksa log di bagian bawah.", "WebGudang Launcher", "OK", "Error") | Out-Null
    }
}

function Start-WebGudangServer {
    if ($Script:ServerProcess -and -not $Script:ServerProcess.HasExited) {
        Write-LauncherLog "SERVER" "Server WebGudang sudah berjalan (PID: $($Script:ServerProcess.Id))."
        return
    }
    Organize-DataFolder
    $node = Resolve-NodeExe
    if (-not $node) {
        Write-LauncherLog "SERVER" "Node.js tidak terdeteksi. Mengunduh Node.js Portable ke tools\node\..."
        if (-not (Download-PortableNode)) { return }
        $node = Resolve-NodeExe
    }
    $npm = Resolve-NpmCmd
    $nodeDir = Split-Path -Parent $node.Path
    $env:PATH = "$nodeDir;$env:PATH"

    if (-not (Test-Path (Join-Path $Script:RootDir "node_modules\express"))) {
        if ($npm) {
            Write-LauncherLog "NPM" "Folder node_modules belum lengkap. Menjalankan npm install..."
            [System.Windows.Forms.Application]::DoEvents()
            $res = Invoke-ProcessCapture $npm.Path @("install")
            if ($res.ExitCode -ne 0) {
                Write-LauncherLog "ERROR" "npm install gagal: $($res.StdErr)"
                return
            }
            Write-LauncherLog "NPM" "Instalasi paket selesai."
        }
    }

    $tsxCli = Join-Path $Script:RootDir "node_modules\tsx\dist\cli.mjs"
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $node.Path
    $psi.WorkingDirectory = $Script:RootDir
    $psi.Arguments = if (Test-Path $tsxCli) { "`"$tsxCli`" server.ts" } else { "server.ts" }
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.EnvironmentVariables["PORT"] = "3000"

    try {
        $Script:ServerProcess = [System.Diagnostics.Process]::Start($psi)
        Write-LauncherLog "SERVER" "WebGudang dijalankan (PID: $($Script:ServerProcess.Id)) pada http://localhost:3000"
    } catch {
        Write-LauncherLog "ERROR" "Gagal menjalankan server: $($_.Exception.Message)"
    }
}

function Stop-WebGudangServer {
    if ($Script:ServerProcess -and -not $Script:ServerProcess.HasExited) {
        try {
            $Script:ServerProcess.Kill()
            $Script:ServerProcess.WaitForExit(3000) | Out-Null
            Write-LauncherLog "SERVER" "Server WebGudang dihentikan."
        } catch {
            Write-LauncherLog "ERROR" "Gagal menghentikan server: $($_.Exception.Message)"
        }
    }
    $Script:ServerProcess = $null
}

# Detect Windows OS Light / Dark System Theme automatically
$IsDarkMode = $false
try {
    $regVal = Get-ItemProperty -Path "HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize" -Name "AppsUseLightTheme" -ErrorAction Stop
    $IsDarkMode = ($regVal.AppsUseLightTheme -eq 0)
} catch {
    $IsDarkMode = $false
}

$C_Bg      = if ($IsDarkMode) { [System.Drawing.Color]::FromArgb(15, 23, 42) }   else { [System.Drawing.Color]::FromArgb(248, 250, 252) }
$C_Card    = if ($IsDarkMode) { [System.Drawing.Color]::FromArgb(23, 33, 52) }   else { [System.Drawing.Color]::White }
$C_Text    = if ($IsDarkMode) { [System.Drawing.Color]::FromArgb(241, 245, 249) } else { [System.Drawing.Color]::FromArgb(15, 23, 42) }
$C_Muted   = if ($IsDarkMode) { [System.Drawing.Color]::FromArgb(148, 163, 184) } else { [System.Drawing.Color]::FromArgb(100, 116, 139) }
$C_InputBg = if ($IsDarkMode) { [System.Drawing.Color]::FromArgb(15, 23, 42) }   else { [System.Drawing.Color]::White }
$C_Accent  = [System.Drawing.Color]::FromArgb(37, 99, 235)
$C_Green   = [System.Drawing.Color]::FromArgb(22, 163, 74)
$C_Red     = [System.Drawing.Color]::FromArgb(220, 38, 38)

Ensure-OrganizedDirs
Ensure-GitIgnore

# Build WinForms Window
$Form = New-Object System.Windows.Forms.Form
$Form.Text = "WebGudang Desktop Launcher & Git Manager"
$Form.Size = New-Object System.Drawing.Size(860, 740)
$Form.StartPosition = "CenterScreen"
$Form.BackColor = $C_Bg
$Form.ForeColor = $C_Text
$Form.Font = New-Object System.Drawing.Font("Segoe UI", 9.5)
$Form.MinimumSize = New-Object System.Drawing.Size(820, 680)

# Header
$LblTitle = New-Object System.Windows.Forms.Label
$LblTitle.Text = "WebGudang — Desktop Launcher, Portable Tools & Git Sync"
$LblTitle.Font = New-Object System.Drawing.Font("Segoe UI Semibold", 13)
$LblTitle.Location = New-Object System.Drawing.Point(18, 14)
$LblTitle.AutoSize = $true
$Form.Controls.Add($LblTitle)

$LblSub = New-Object System.Windows.Forms.Label
$LblSub.Text = "Tools portable terorganisir di tools\ · Data otomatis terorganisir di data\ · Login default: admin / admin123"
$LblSub.ForeColor = $C_Muted
$LblSub.Location = New-Object System.Drawing.Point(18, 42)
$LblSub.AutoSize = $true
$Form.Controls.Add($LblSub)

# Group 1: Server & Runtime
$GrpServer = New-Object System.Windows.Forms.GroupBox
$GrpServer.Text = "1. Server WebGudang & Deteksi Aplikasi (tools\ dan data\)"
$GrpServer.Location = New-Object System.Drawing.Point(18, 72)
$GrpServer.Size = New-Object System.Drawing.Size(808, 178)
$GrpServer.BackColor = $C_Card
$GrpServer.ForeColor = $C_Text
$Form.Controls.Add($GrpServer)

$LblStatus = New-Object System.Windows.Forms.Label
$LblStatus.Location = New-Object System.Drawing.Point(14, 26)
$LblStatus.Size = New-Object System.Drawing.Size(780, 78)
$LblStatus.Font = New-Object System.Drawing.Font("Consolas", 9)
$LblStatus.ForeColor = $C_Text
$GrpServer.Controls.Add($LblStatus)

function Make-Button([string]$Text, [int]$X, [int]$Y, [int]$W, [int]$H, $BgColor) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $Text
    $b.Location = New-Object System.Drawing.Point($X, $Y)
    $b.Size = New-Object System.Drawing.Size($W, $H)
    $b.FlatStyle = "Flat"
    $b.FlatAppearance.BorderSize = 0
    $b.BackColor = $BgColor
    $b.ForeColor = [System.Drawing.Color]::White
    $b.Cursor = [System.Windows.Forms.Cursors]::Hand
    return $b
}

$BtnStart   = Make-Button "Jalankan WebGudang" 14 114 155 34 $C_Accent
$BtnStop    = Make-Button "Hentikan Server" 177 114 125 34 $C_Red
$BtnOpen    = Make-Button "Buka Browser" 310 114 112 34 $C_Green
$BtnDlNode  = Make-Button "Unduh Node Portable" 430 114 148 34 ([System.Drawing.Color]::FromArgb(71, 85, 105))
$BtnDlGit   = Make-Button "Unduh Git Portable" 586 114 136 34 ([System.Drawing.Color]::FromArgb(71, 85, 105))
$BtnOrg     = Make-Button "Rapikan" 730 114 66 34 ([System.Drawing.Color]::FromArgb(71, 85, 105))
$GrpServer.Controls.AddRange(@($BtnStart, $BtnStop, $BtnOpen, $BtnDlNode, $BtnDlGit, $BtnOrg))

# Group 2: Git Upload & Download (Exclusively in Launcher)
$GrpGit = New-Object System.Windows.Forms.GroupBox
$GrpGit.Text = "2. Update Git — Upload (Push) & Download (Pull)"
$GrpGit.Location = New-Object System.Drawing.Point(18, 260)
$GrpGit.Size = New-Object System.Drawing.Size(808, 245)
$GrpGit.BackColor = $C_Card
$GrpGit.ForeColor = $C_Text
$Form.Controls.Add($GrpGit)

function Add-Field($Parent, [string]$Label, [int]$X, [int]$Y, [int]$W, [bool]$IsPassword = $false) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $Label
    $l.Location = New-Object System.Drawing.Point($X, $Y)
    $l.AutoSize = $true
    $l.ForeColor = $C_Muted
    $Parent.Controls.Add($l)

    $t = New-Object System.Windows.Forms.TextBox
    $t.Location = New-Object System.Drawing.Point($X, ($Y + 18))
    $t.Size = New-Object System.Drawing.Size($W, 25)
    $t.BackColor = $C_InputBg
    $t.ForeColor = $C_Text
    if ($IsPassword) { $t.UseSystemPasswordChar = $true }
    $Parent.Controls.Add($t)
    return $t
}

$cfg = Load-GitConfig
$TxtRepo   = Add-Field $GrpGit "URL Repository (HTTPS)" 14 24 440
$TxtBranch = Add-Field $GrpGit "Branch" 466 24 120
$TxtToken  = Add-Field $GrpGit "Personal Access Token (opsional)" 598 24 196 $true

$TxtUser   = Add-Field $GrpGit "Nama Git" 14 78 210
$TxtEmail  = Add-Field $GrpGit "Email Git" 236 78 240
$BtnSaveGit = Make-Button "Simpan Konfigurasi Git" 490 94 175 30 ([System.Drawing.Color]::FromArgb(71, 85, 105))
$BtnRefresh = Make-Button "Cek Status" 675 94 119 30 ([System.Drawing.Color]::FromArgb(71, 85, 105))
$GrpGit.Controls.AddRange(@($BtnSaveGit, $BtnRefresh))

$TxtRepo.Text   = $cfg.repoUrl
$TxtBranch.Text = $cfg.branch
$TxtUser.Text   = $cfg.userName
$TxtEmail.Text  = $cfg.userEmail

$LblGitInfo = New-Object System.Windows.Forms.Label
$LblGitInfo.Location = New-Object System.Drawing.Point(14, 134)
$LblGitInfo.Size = New-Object System.Drawing.Size(780, 22)
$LblGitInfo.ForeColor = $C_Muted
$LblGitInfo.Font = New-Object System.Drawing.Font("Consolas", 8.8)
$GrpGit.Controls.Add($LblGitInfo)

$TxtCommit   = Add-Field $GrpGit "Pesan Commit (untuk Upload ke Git)" 14 162 440
$BtnGitPush  = Make-Button "Upload ke Git (Push)" 466 178 160 34 $C_Accent
$BtnGitPull  = Make-Button "Download dari Git (Pull)" 634 178 160 34 $C_Green
$GrpGit.Controls.AddRange(@($BtnGitPush, $BtnGitPull))

# Group 3: Log Console
$GrpLog = New-Object System.Windows.Forms.GroupBox
$GrpLog.Text = "3. Log Launcher & Git (data\logs\launcher.log)"
$GrpLog.Location = New-Object System.Drawing.Point(18, 514)
$GrpLog.Size = New-Object System.Drawing.Size(808, 175)
$GrpLog.BackColor = $C_Card
$GrpLog.ForeColor = $C_Text
$Form.Controls.Add($GrpLog)

$Script:LogBox = New-Object System.Windows.Forms.TextBox
$Script:LogBox.Multiline = $true
$Script:LogBox.ReadOnly = $true
$Script:LogBox.ScrollBars = "Vertical"
$Script:LogBox.Location = New-Object System.Drawing.Point(12, 22)
$Script:LogBox.Size = New-Object System.Drawing.Size(784, 140)
$Script:LogBox.BackColor = [System.Drawing.Color]::FromArgb(15, 23, 42)
$Script:LogBox.ForeColor = [System.Drawing.Color]::FromArgb(226, 232, 240)
$Script:LogBox.Font = New-Object System.Drawing.Font("Consolas", 8.8)
$GrpLog.Controls.Add($Script:LogBox)

function Refresh-AllStatus {
    $node = Resolve-NodeExe
    $npm  = Resolve-NpmCmd
    $git  = Resolve-GitExe
    $hasDeps = Test-Path (Join-Path $Script:RootDir "node_modules\express")
    $srvState = if ($Script:ServerProcess -and -not $Script:ServerProcess.HasExited) {
        "BERJALAN (PID $($Script:ServerProcess.Id)) -> http://localhost:3000"
    } else {
        "BERHENTI"
    }
    $nodeInfo = if ($node) { "$($node.Source) ($($node.Path))" } else { "BELUM TERDETEKSI - klik Unduh Node Portable" }
    $npmInfo  = if ($npm)  { $npm.Source } else { "BELUM TERDETEKSI" }
    $gitInfo  = if ($git)  { "$($git.Source) ($($git.Path))" } else { "BELUM TERDETEKSI - klik Unduh Git Portable" }
    $depInfo  = if ($hasDeps) { "Terpasang" } else { "Belum (otomatis dipasang saat Jalankan)" }

    $LblStatus.Text = "Server  : $srvState`r`nNode.js : $nodeInfo`r`nNPM     : $npmInfo   |   node_modules: $depInfo`r`nGit CLI : $gitInfo"

    if ($git -and (Test-Path (Join-Path $Script:RootDir ".git"))) {
        $br = (Invoke-ProcessCapture $git.Path @("rev-parse", "--abbrev-ref", "HEAD")).StdOut
        $lc = (Invoke-ProcessCapture $git.Path @("log", "-1", "--pretty=format:%h %s")).StdOut
        $st = (Invoke-ProcessCapture $git.Path @("status", "--short")).StdOut
        $cnt = if ($st) { ($st -split "`r?`n").Count } else { 0 }
        $LblGitInfo.Text = "Branch: $br | Perubahan lokal: $cnt file | Commit terakhir: $lc"
    } else {
        $LblGitInfo.Text = "Repository Git lokal belum diinisialisasi. Isi URL repo lalu klik Upload atau Download."
    }
}

$BtnStart.Add_Click({ Start-WebGudangServer; Refresh-AllStatus })
$BtnStop.Add_Click({ Stop-WebGudangServer; Refresh-AllStatus })
$BtnOpen.Add_Click({ Start-Process "http://localhost:3000" })
$BtnDlNode.Add_Click({ Download-PortableNode | Out-Null; Refresh-AllStatus })
$BtnDlGit.Add_Click({ Download-PortableGit | Out-Null; Refresh-AllStatus })
$BtnOrg.Add_Click({ Organize-DataFolder; Refresh-AllStatus })

$BtnSaveGit.Add_Click({
    Save-GitConfig $TxtRepo.Text $TxtBranch.Text $TxtUser.Text $TxtEmail.Text $TxtToken.Text | Out-Null
    $TxtToken.Text = ""
    Refresh-AllStatus
})
$BtnRefresh.Add_Click({ Refresh-AllStatus })
$BtnGitPush.Add_Click({
    Save-GitConfig $TxtRepo.Text $TxtBranch.Text $TxtUser.Text $TxtEmail.Text $TxtToken.Text | Out-Null
    $TxtToken.Text = ""
    Invoke-GitUpload $TxtCommit.Text
    Refresh-AllStatus
})
$BtnGitPull.Add_Click({
    Save-GitConfig $TxtRepo.Text $TxtBranch.Text $TxtUser.Text $TxtEmail.Text $TxtToken.Text | Out-Null
    $TxtToken.Text = ""
    Invoke-GitDownload
    Refresh-AllStatus
})

$Form.Add_Shown({
    Organize-DataFolder
    Refresh-AllStatus
    Write-LauncherLog "READY" "WebGudang Desktop Launcher siap digunakan."
})
$Form.Add_FormClosing({
    Stop-WebGudangServer
})

[void]$Form.ShowDialog()
