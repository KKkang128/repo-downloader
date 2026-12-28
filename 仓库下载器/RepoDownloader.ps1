# =====================================================================
# 仓库下载器 (Repo Releases Downloader)
# 功能：添加 / 删除仓库地址，列出仓库，点击即可下载该仓库最新 Release
# 运行环境：Windows PowerShell 5.1（系统自带，无需安装任何依赖）
# =====================================================================
param(
    [string]$Probe = '',
    [string]$TestDownload = '',
    [string]$TestPause = '',
    [string]$TestPicker = '',
    [string]$TestDest = '',
    [switch]$SelfTest,
    [switch]$Headless,
    [switch]$AllowMulti
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Off
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }

# ------------------------- 单实例保护 -------------------------
# 「备注 / 记住的下载文件 重启后恢复原样」的真正原因：同时开着多个窗口，
# 后关闭的那个窗口会用它自己启动时载入的旧数据整体覆盖数据文件。
# 因此正式版禁止多开；自检与测试参数不受此限制。
$SCRIPT:Mutex = $null
if (-not ($AllowMulti -or $SelfTest -or $Headless -or $Probe -or $TestDownload -or $TestPause -or $TestPicker -or $TestDest)) {
    try {
        $mx = New-Object System.Threading.Mutex($false, 'Local\RepoDownloader_SingleInstance')
        $got = $false
        try { $got = $mx.WaitOne(0, $false) } catch [System.Threading.AbandonedMutexException] { $got = $true }
        if ($got) {
            $SCRIPT:Mutex = $mx
        } else {
            $mx.Dispose()
            try { Add-Type -AssemblyName System.Windows.Forms } catch { }
            [System.Windows.Forms.MessageBox]::Show('仓库下载器 已经在运行了。' + "`n" + '请先关掉已经打开的那个窗口，再重新打开。' + "`n`n" + '（同时开多个窗口会互相覆盖备注、记住的下载文件等设置，所以这里已自动阻止。）', $APP_TITLE, 'OK', 'Information') | Out-Null
            exit 0
        }
    } catch { }
}

# ------------------------- 路径与常量 -------------------------
if ($PSScriptRoot) { $APP_ROOT = $PSScriptRoot }
else {
    $APP_ROOT = $null
    try {
        $exeDir = Split-Path -Parent ([System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName)
        if ($exeDir) { $APP_ROOT = $exeDir }
    } catch { }
    if (-not $APP_ROOT) { $APP_ROOT = (Get-Location).Path }
}
$APP_TITLE   = '仓库下载器'
$DATA_DIR    = Join-Path $env:LOCALAPPDATA 'RepoDownloader'
$DATA_FILE   = Join-Path $DATA_DIR 'repos.json'
$PREF_FILE   = Join-Path $DATA_DIR 'pref.txt'
$PREFS_FILE  = Join-Path $DATA_DIR 'prefs.json'
# 下载目录：.NET Framework 的 GetFolderPath 不支持 Downloads，需按注册表/常见位置逐个探测
function Resolve-DownloadsFolder {
    $cands = New-Object System.Collections.Generic.List[string]
    try {
        $guid = '{374DE290-123F-4565-9164-39C4925E467A}'
        $reg = (Get-ItemProperty -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders' -ErrorAction SilentlyContinue).$guid
        if ($reg) { $cands.Add([Environment]::ExpandEnvironmentVariables([string]$reg)) }
    } catch { }
    if ($env:USERPROFILE) { $cands.Add((Join-Path $env:USERPROFILE 'Downloads')) }
    try { $cands.Add((Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Downloads')) } catch { }
    if ($env:LOCALAPPDATA) { $cands.Add((Join-Path $env:LOCALAPPDATA 'Downloads')) }
    foreach ($c in $cands) {
        if ($c -and (Test-Path -LiteralPath $c)) { return $c }
    }
    foreach ($c in $cands) { if ($c) { return $c } }
    return [Environment]::GetFolderPath('MyDocuments')
}
$DL_ROOT     = Join-Path (Resolve-DownloadsFolder) $APP_TITLE
function Get-DlRoot {
    try { if ($SCRIPT:PREFS -and $SCRIPT:PREFS.dlRoot) { return [string]$SCRIPT:PREFS.dlRoot } } catch { }
    return $DL_ROOT
}
$ICON_FILE   = Join-Path $APP_ROOT 'app.ico'
$VERSION     = '1.0.0'

# ------------------------- 纯逻辑函数 -------------------------
function ConvertTo-RepoIdentity {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    $s = $Text.Trim()
    $s = ($s -split '[#?]')[0].Trim().TrimEnd('/')
    if ([string]::IsNullOrWhiteSpace($s)) { return $null }

    $patterns = @(
        '^(?:https?://)(?:www\.)?github\.com/(?<o>[A-Za-z0-9._\-]+)/(?<r>[A-Za-z0-9._\-]+?)(?:\.git)?(?:/.*)?$',
        '^(?:www\.)?github\.com/(?<o>[A-Za-z0-9._\-]+)/(?<r>[A-Za-z0-9._\-]+?)(?:\.git)?(?:/.*)?$',
        '^(?:ssh://)?(?:git@|www\.)github\.com[:/](?<o>[A-Za-z0-9._\-]+)/(?<r>[A-Za-z0-9._\-]+?)(?:\.git)?(?:/.*)?$',
        '^(?:https?://)?github(?<ignore>\.)com/(?<o>[A-Za-z0-9._\-]+)/(?<r>[A-Za-z0-9._\-]+?)(?:\.git)?(?:/.*)?$',
        '^(?<o>[A-Za-z0-9._\-]+)/(?<r>[A-Za-z0-9._\-]+?)(?:\.git)?$'
    )
    foreach ($p in $patterns) {
        if ($s -match $p) {
            $o = $Matches['o']; $r = $Matches['r']
            if ([string]::IsNullOrWhiteSpace($o) -or [string]::IsNullOrWhiteSpace($r)) { continue }
            if ($o -imatch '^(repos|org|settings|login|topics|sponsors)$') { continue }
            return [pscustomobject]@{ Owner = $o; Repo = $r; FullName = ('{0}/{1}' -f $o, $r) }
        }
    }
    return $null
}

function Select-LatestAsset {
    param(
        [array]$Assets,
        [string]$Owner = '',
        [string]$Repo = '',
        [string]$Tag = ''
    )
    $list = @($Assets | Where-Object { $null -ne $_ })
    if ($list.Count -eq 0) { return $null }

    $scored = New-Object System.Collections.Generic.List[object]
    foreach ($a in $list) {
        $n = [string]$a.name
        if ([string]::IsNullOrWhiteSpace($n)) { continue }
        $ln = $n.ToLowerInvariant()
        $s = 0
        if ($ln -match '(win64|win-64|win_x64|win-x64|windows-x64|windows_amd64|x64-windows|pc-windows|x86_64-w64|amd64-win|-win\b)') { $s += 260 }
        elseif ($ln -match '(windows|win\d{2,3}|win32|-win\.|\.win\b)') { $s += 150 }
        if ($ln -match '(linux|macos|osx|darwin|android|ubuntu|debian|redhat|freebsd|solaris)') { $s -= 70 }
        if ($ln -match '(arm64|aarch64|armv7|armel|armhf|riscv|mips|powerpc|ppc64|s390x|i686|i386|386)') { $s -= 95 }
        if ($ln -match '(sha256|sha512|md5|checksum|digest|attestation|\.sig$|\.asc$|\.minisig|sbom)') { $s -= 200 }
        if ($ln -match '(source(?:s)?[._-]?(?:zip|tar)|_source|-src\b)') { $s -= 120 }
        if ($ln -match '(\.exe|\.msi)$') { $s += 30 }
        if ($ln -match '(\.zip|\.7z|\.rar)$') { $s += 18 }
        if ($ln -match '(\.tar\.gz|\.tgz|\.tar\.xz)$') { $s += 4 }
        if ($Repo -and $ln -match [regex]::Escape($Repo.ToLowerInvariant())) { $s += 22 }
        if ($Owner -and $ln -match [regex]::Escape($Owner.ToLowerInvariant())) { $s += 6 }
        $size = 0
        try { $size = [long]$a.size } catch { $size = 0 }
        $scored.Add([pscustomobject]@{ Name = $n; Url = [string]$a.browser_download_url; Size = $size; Score = $s })
    }
    if ($scored.Count -eq 0) { return $null }
    $best = $scored | Sort-Object -Property @{Expression = 'Score'; Descending = $true }, @{Expression = 'Size'; Descending = $true } | Select-Object -First 1
    return $best
}

function Get-SizeText {
    param($Bytes)
    $b = 0
    try { $b = [double]$Bytes } catch { $b = 0 }
    if ($b -le 0) { return '-' }
    if ($b -ge 1GB) { return ('{0:N2} GB' -f ($b / 1GB)) }
    if ($b -ge 1MB) { return ('{0:N2} MB' -f ($b / 1MB)) }
    if ($b -ge 1KB) { return ('{0:N1} KB' -f ($b / 1KB)) }
    return ('{0} B' -f [int]$b)
}

function Get-SafeFileName {
    param([string]$Name)
    if ([string]::IsNullOrWhiteSpace($Name)) { return 'download.bin' }
    $invalid = [System.IO.Path]::GetInvalidFileNameChars()
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $Name.ToCharArray()) {
        if ([Array]::IndexOf($invalid, $ch) -ge 0 -or [int]$ch -lt 32) { [void]$sb.Append('_') } else { [void]$sb.Append($ch) }
    }
    $out = $sb.ToString().Trim().TrimEnd('.')
    if ([string]::IsNullOrWhiteSpace($out)) { $out = 'download.bin' }
    if ($out.Length -gt 150) { $out = $out.Substring(0, 150) }
    return $out
}

function New-UniquePath {
    param([string]$Directory, [string]$FileName)
    $target = Join-Path $Directory $FileName
    if (-not (Test-Path -LiteralPath $target)) { return $target }
    $base = [System.IO.Path]::GetFileNameWithoutExtension($FileName)
    $ext = [System.IO.Path]::GetExtension($FileName)
    $i = 2
    while ($i -le 999) {
        $candidate = Join-Path $Directory ('{0} ({1}){2}' -f $base, $i, $ext)
        if (-not (Test-Path -LiteralPath $candidate)) { return $candidate }
        $i++
    }
    return (Join-Path $Directory ('{0}_{1}{2}' -f $base, (Get-Date -Format 'HHmmss'), $ext))
}

# 代理加速镜像（国内可访问的加速前缀），实测 gh-proxy.com 与 ghproxy.net 可用
$MIRRORS = @('https://gh-proxy.com/', 'https://ghproxy.net/')

function Get-DownloadCandidates {
    param([string]$Url, [string]$Mode = 'auto', [string]$Pref = '')
    $u = [string]$Url
    $direct = @( @{ Url = $u; Prefix = 'DIRECT' } )
    $prox = New-Object System.Collections.Generic.List[object]
    foreach ($m in $MIRRORS) { $prox.Add(@{ Url = ($m + $u); Prefix = $m }) }
    # 上次成功的镜像排到最前，减少每次重试时间
    if ($Pref -and $Pref -ne 'DIRECT') {
        foreach ($p in $prox.ToArray()) {
            if ([string]$p.Prefix -eq $Pref) { $prox.Remove($p); $prox.Insert(0, $p); break }
        }
    }
    if ($Mode -eq 'direct') { return $direct }
    if ($Mode -eq 'proxy')  { return @($prox.ToArray() + $direct) }
    return @($direct + $prox.ToArray())
}

function Read-Prefs {
    $out = @{ netMode = 'auto'; dlRoot = ''; jobs = 1 }
    try {
        if (Test-Path -LiteralPath $PREFS_FILE) {
            $txt = [System.IO.File]::ReadAllText($PREFS_FILE, [System.Text.Encoding]::UTF8)
            if (-not [string]::IsNullOrWhiteSpace($txt)) {
                $obj = ConvertFrom-Json $txt
                $v = ([string]$obj.netMode).ToLowerInvariant()
                if ($v -eq 'direct' -or $v -eq 'proxy' -or $v -eq 'auto') { $out.netMode = $v }
                # 保存目录：只在目录仍然存在时采用，避免目录被删后一直报错
                $d = [string]$obj.dlRoot
                if ($d -and (Test-Path -LiteralPath $d)) { $out.dlRoot = $d }
                $j = 1
                try { $j = [int]$obj.jobs } catch { $j = 1 }
                if ($j -lt 1 -or $j -gt 5) { $j = 1 }
                $out.jobs = $j
            }
        }
    } catch { }
    return $out
}

function Write-Prefs {
    param([hashtable]$P)
    try {
        if (-not (Test-Path -LiteralPath $DATA_DIR)) { New-Item -ItemType Directory -Path $DATA_DIR -Force | Out-Null }
        $json = ConvertTo-Json ([pscustomobject]$P) -Depth 4
        [System.IO.File]::WriteAllText($PREFS_FILE, $json, (New-Object System.Text.UTF8Encoding($true)))
        return $true
    } catch { return $false }
}

# ------------------------- 后台任务脚本（独立于主会话） -------------------------
$SCRIPT:JobBody = {
    param($Task, $Out)

    function Set-Tls {
        try {
            $cur = [Net.ServicePointManager]::SecurityProtocol
            $want = $cur -bor [Net.SecurityProtocolType]::Tls12
            try { $t13 = [Net.SecurityProtocolType]'Tls13'; $want = $want -bor $t13 } catch { }
            [Net.ServicePointManager]::SecurityProtocol = $want
        } catch { }
    }
    function Get-ApiJson {
        param([string]$Url)
        $req = [System.Net.HttpWebRequest]::Create($Url)
        $req.UserAgent = 'Repo-Downloader/1.0'
        $req.Accept = 'application/vnd.github+json'
        $req.Timeout = 25000
        $req.ReadWriteTimeout = 40000
        $req.AllowAutoRedirect = $true
        try { $req.Headers.Add('X-GitHub-Api-Version', '2022-11-28') } catch { }
        $resp = $req.GetResponse()
        $rem = -1
        try { $v = $resp.Headers['X-RateLimit-Remaining']; if ($v) { $rem = [int]$v } } catch { }
        $sr = New-Object System.IO.StreamReader($resp.GetResponseStream(), [System.Text.Encoding]::UTF8)
        $txt = $sr.ReadToEnd()
        $sr.Dispose(); $resp.Close()
        return @{ Data = (ConvertFrom-Json $txt); Remaining = $rem }
    }
    function Get-SizeText {
        param($Bytes)
        $b = 0
        try { $b = [double]$Bytes } catch { $b = 0 }
        if ($b -le 0) { return '-' }
        if ($b -ge 1GB) { return ('{0:N2} GB' -f ($b / 1GB)) }
        if ($b -ge 1MB) { return ('{0:N2} MB' -f ($b / 1MB)) }
        if ($b -ge 1KB) { return ('{0:N1} KB' -f ($b / 1KB)) }
        return ('{0} B' -f [int]$b)
    }
    function Get-ErrText {
        param($Err)
        $t = ''
        try { if ($Err.Exception.InnerException) { $Err = $Err.Exception.InnerException } elseif ($Err.Exception) { $Err = $Err.Exception } } catch { }
        try { $t = [string]$Err.Message } catch { $t = '未知错误' }
        try {
            if ($Err.Response -and $Err.Response.StatusCode) { $t = ('HTTP {0} · {1}' -f [int]$Err.Response.StatusCode, $t) }
        } catch { }
        if ([string]::IsNullOrWhiteSpace($t)) { $t = '未知错误' }
        return $t
    }

    try { Set-Tls } catch { }

    if ($Task.Kind -eq 'query') {
        try {
            # 查询通道：先直连，直连被拒（403/超时等）再自动走镜像，全部随本机网络环境自适应
            $bases = @('https://api.github.com', 'https://gh-proxy.com/https://api.github.com', 'https://ghproxy.net/https://api.github.com')
            $rel = $null; $rem = -1; $lastErr = $null
            foreach ($b in $bases) {
                try {
                    $r = Get-ApiJson -Url ($b + ('/repos/{0}/{1}/releases/latest' -f $Task.Owner, $Task.Repo))
                    $rel = $r.Data; $rem = $r.Remaining
                    break
                } catch {
                    $lastErr = $_
                    $is404 = $false
                    try { if ($_.Exception.Response -and [int]$_.Exception.Response.StatusCode -eq 404) { $is404 = $true } } catch { }
                    if ($is404) {
                        # 该版本不是正式版时会 404，退回取 releases 列表里的最新一条
                        try {
                            $r2 = Get-ApiJson -Url ($b + ('/repos/{0}/{1}/releases' -f $Task.Owner, $Task.Repo))
                            $rem = $r2.Remaining
                            $arr = @($r2.Data)
                            if ($arr.Count -gt 0) { $rel = $arr[0] }
                            break
                        } catch { $lastErr = $_ }
                    }
                }
            }
            if ($null -eq $rel) {
                if ($lastErr) {
                    $Out.Enqueue(@{ Type = 'query'; Key = $Task.Key; Ok = $false; Err = (Get-ErrText $lastErr); Remaining = -1 })
                } else {
                    $Out.Enqueue(@{ Type = 'query'; Key = $Task.Key; Ok = $false; Err = '该仓库没有发布任何 Release'; Remaining = $rem })
                }
                return
            }
            $assets = @()
            foreach ($a in @($rel.assets)) {
                if ($null -eq $a) { continue }
                $aName = [string]$a.name
                $aUrl  = [string]$a.browser_download_url
                if ([string]::IsNullOrWhiteSpace($aName) -or [string]::IsNullOrWhiteSpace($aUrl)) { continue }
                $aSize = [long]0
                try { $aSize = [long]$a.size } catch { $aSize = [long]0 }
                # 同时提供 Url 与 browser_download_url 两种键名，避免下游函数读不到下载链接
                $assets += @{ Name = $aName; Url = $aUrl; browser_download_url = $aUrl; Size = $aSize }
            }
            $body = ''
            try { $body = [string]$rel.body } catch { }
            if ($body.Length -gt 20000) { $body = $body.Substring(0, 20000) }
            $Out.Enqueue(@{
                    Type       = 'query'
                    Key        = $Task.Key
                    Ok         = $true
                    Tag        = [string]$rel.tag_name
                    Title      = [string]$rel.name
                    Published  = [string]$rel.published_at
                    Html       = [string]$rel.html_url
                    PreRelease = [bool]$rel.prerelease
                    Assets     = $assets
                    Body       = $body
                    Remaining  = $rem
                })
        } catch {
            $Out.Enqueue(@{ Type = 'query'; Key = $Task.Key; Ok = $false; Err = (Get-ErrText $_); Remaining = -1 })
        }
        return
    }

    if ($Task.Kind -eq 'json') {
        try {
            $req = [System.Net.HttpWebRequest]::Create([string]$Task.Url)
            $req.UserAgent = 'Repo-Downloader/1.0'
            $req.Timeout = 25000
            $req.ReadWriteTimeout = 40000
            $req.AllowAutoRedirect = $true
            $resp = $req.GetResponse()
            $sr = New-Object System.IO.StreamReader($resp.GetResponseStream(), [System.Text.Encoding]::UTF8)
            $txt = $sr.ReadToEnd(); $sr.Dispose(); $resp.Close()
            if ($txt.Length -gt 2000000) { $txt = $txt.Substring(0, 2000000) }
            $found = New-Object System.Collections.Generic.List[object]
            $seen = @{}
            $ms = [regex]::Matches($txt, 'github\.com/(?<o>[A-Za-z0-9._\-]+)/(?<r>[A-Za-z0-9._\-]+?)(?:\.git)?(?=[/\?"\\\s,\]\:]|$)')
            foreach ($x in $ms) {
                $o = $x.Groups['o'].Value; $rr = $x.Groups['r'].Value
                if ($o -imatch '^(repos|org|settings|login|topics|sponsors|features|about|collections|tree|releases?|downloads?|blob|commits?|actions|wiki|issues|discussions|pull|gists)$') { continue }
                $k = ($o + '/' + $rr)
                if ($seen.ContainsKey($k)) { continue }
                $seen[$k] = $true
                $found.Add($k)
            }
            $Out.Enqueue(@{ Type = 'json'; Url = [string]$Task.Url; Ok = $true; Repos = @($found.ToArray()) })
        } catch {
            $Out.Enqueue(@{ Type = 'json'; Url = [string]$Task.Url; Ok = $false; Err = (Get-ErrText $_) })
        }
        return
    }

    if ($Task.Kind -eq 'download') {
        # 候选源由界面层按“网络方式”排好；暂停/终止通过控制文件传递（后台任务在独立运行空间，不能直接共享变量）
        $cands = $Task.Cands
        if (-not $cands) { $cands = @(@{ Url = [string]$Task.Url; Prefix = 'DIRECT' }) }
        $ctrlFile = [string]$Task.CtrlFile
        function Read-Ctrl {
            param([string]$P)
            if (-not $P) { return 'run' }
            $t = ''
            try { if (Test-Path -LiteralPath $P) { $t = ([System.IO.File]::ReadAllText($P)).Trim().ToLowerInvariant() } } catch { }
            if ($t -eq 'pause' -or $t -eq 'stop') { return $t }
            return 'run'
        }

        $errs = @()
        $cancelled = $false
        foreach ($c in $cands) {
            $fs = $null; $resp = $null; $stream = $null
            $got = [long]0; $total = [long]0
            $via = if ([string]$c.Prefix -eq 'DIRECT') { '直连' } else { try { ([uri]([string]$c.Url)).Host } catch { '代理加速' } }
            $buf = New-Object byte[] 65536
            $last = [datetime]::MinValue
            try {
                while ($true) {
                    # 没有活动连接时重新发起请求；已有进度则用 Range 断点续传
                    if (-not $stream) {
                        $req = [System.Net.HttpWebRequest]::Create([string]$c.Url)
                        $req.UserAgent = 'Repo-Downloader/1.0'
                        $req.Timeout = 12000
                        $req.ReadWriteTimeout = 30000
                        $req.AllowAutoRedirect = $true
                        if ($got -gt 0) { try { $req.Headers.Add('Range', ('bytes=' + $got + '-')) } catch { } }
                        $resp = $req.GetResponse()
                        $code = 200
                        try { $code = [int]$resp.StatusCode } catch { }
                        $cl = [long]($resp.ContentLength)
                        if ($cl -lt 0) { $cl = 0 }
                        $stream = $resp.GetResponseStream()
                        if ($got -gt 0 -and $code -eq 206) {
                            # 服务器支持续传：追加写，总量 = 已下 + 剩余
                            $total = $got + $cl
                            $fs = [System.IO.File]::Open($Task.Temp, [System.IO.FileMode]::Append)
                        } else {
                            # 不支持续传或首次连接：从头开始
                            $total = $cl
                            $got = [long]0
                            $fs = [System.IO.File]::Create($Task.Temp)
                        }
                    }

                    $n = $stream.Read($buf, 0, $buf.Length)
                    if ($n -le 0) { break }   # 下载完成
                    $fs.Write($buf, 0, $n)
                    $got += $n

                    $now = Get-Date
                    if (($now - $last).TotalMilliseconds -ge 150) {
                        $last = $now
                        $Out.Enqueue(@{ Type = 'prog'; Id = $Task.Id; Bytes = $got; Total = $total; Via = $via })
                    }

                    # 终止 / 暂停：控制信号来自控制文件，每轮重新读取
                    $ctrl = Read-Ctrl $ctrlFile
                    if ($ctrl -eq 'stop') { $cancelled = $true; break }
                    if ($ctrl -eq 'pause') {
                        # 先把已收数据落盘并断开连接，点继续后用断点续传接着下
                        try { $fs.Flush(); $fs.Dispose() } catch { }
                        $fs = $null
                        try { $stream.Close() } catch { }
                        $stream = $null
                        try { $resp.Close() } catch { }
                        $resp = $null
                        $Out.Enqueue(@{ Type = 'paused'; Id = $Task.Id; Bytes = $got; Total = $total; Via = $via })
                        while ($true) {
                            $ctrl = Read-Ctrl $ctrlFile
                            if ($ctrl -eq 'stop') { $cancelled = $true; break }
                            if ($ctrl -eq 'run') { break }
                            Start-Sleep -Milliseconds 200
                        }
                        if ($cancelled) { break }
                        $last = [datetime]::MinValue
                    }
                }

                if ($cancelled) {
                    try { if ($fs) { $fs.Flush(); $fs.Dispose() } } catch { }
                    try { if ($stream) { $stream.Close() } } catch { }
                    try { if ($resp) { $resp.Close() } } catch { }
                    try { if (Test-Path -LiteralPath $Task.Temp) { Remove-Item -LiteralPath $Task.Temp -Force -ErrorAction SilentlyContinue } } catch { }
                    $Out.Enqueue(@{ Type = 'cancelled'; Id = $Task.Id; Key = $Task.Key })
                    return
                }

                if ($total -gt 0 -and $got -lt $total) { throw ([Exception]::new('下载不完整（' + (Get-SizeText $got) + '/' + (Get-SizeText $total) + '）')) }
                if ($got -le 0) { throw ([Exception]::new('服务器没有返回内容')) }
                $fs.Flush(); $fs.Dispose(); $fs = $null
                $stream.Close(); $stream = $null
                $resp.Close(); $resp = $null
                if (Test-Path -LiteralPath $Task.Dest) { Remove-Item -LiteralPath $Task.Dest -Force -ErrorAction SilentlyContinue }
                Move-Item -LiteralPath $Task.Temp -Destination $Task.Dest -Force
                $final = (Get-Item -LiteralPath $Task.Dest).Length
                try { if ($Task.PrefFile) { [System.IO.File]::WriteAllText($Task.PrefFile, [string]$c.Prefix) } } catch { }
                $Out.Enqueue(@{ Type = 'dl-done'; Id = $Task.Id; Path = $Task.Dest; Bytes = $final; Via = $via })
                return
            } catch {
                try { if ($fs) { $fs.Dispose() } } catch { }
                try { if ($stream) { $stream.Close() } } catch { }
                try { if ($resp) { $resp.Close() } } catch { }
                try { if ($Task.Temp -and (Test-Path -LiteralPath $Task.Temp)) { Remove-Item -LiteralPath $Task.Temp -Force -ErrorAction SilentlyContinue } } catch { }
                $got = [long]0
                $errs += ('[' + $via + '] ' + (Get-ErrText $_))
            }
        }
        $Out.Enqueue(@{ Type = 'err'; Id = $Task.Id; Key = $Task.Key; What = 'download'; Err = ('直连与镜像通道都未成功：' + (($errs | Select-Object -First 2) -join '；')) })
        return
    }
}

# ------------------------- 自检模式 -------------------------
if ($SelfTest) {
    $fail = 0
    $cases = @(
        @{ i = 'jqlang/jq'; o = 'jqlang'; r = 'jq' },
        @{ i = 'https://github.com/spring-projects/spring-boot'; o = 'spring-projects'; r = 'spring-boot' },
        @{ i = 'https://github.com/open-cli-tools/concurrently/releases'; o = 'open-cli-tools'; r = 'concurrently' },
        @{ i = 'https://github.com/microsoft/vscode.git'; o = 'microsoft'; r = 'vscode' },
        @{ i = 'git@github.com:Genymobile/scrcpy.git'; o = 'Genymobile'; r = 'scrcpy' },
        @{ i = ' https://github.com/BurntSushi/ripgrep/tree/main/README.md '; o = 'BurntSushi'; r = 'ripgrep' },
        @{ i = 'not-a-repo'; o = $null; r = $null }
    )
    foreach ($c in $cases) {
        $got = ConvertTo-RepoIdentity -Text $c.i
        if ($null -eq $got) { Write-Host ('PARSE NULL : ' + $c.i) } else { Write-Host ('PARSE      : ' + $c.i + '  ->  ' + $got.FullName) }
    }
    $id = ConvertTo-RepoIdentity -Text 'git@github.com:Genymobile/scrcpy.git'
    Write-Host ('ssh 解析: ' + $(if ($id) { $id.FullName } else { '失败' }))
    $assets = @(
        @{ name = 'sha256sum.txt'; browser_download_url = 'u1'; size = 2302 },
        @{ name = 'jq-linux-amd64'; browser_download_url = 'u2'; size = 2267912 },
        @{ name = 'jq-windows-arm64.exe'; browser_download_url = 'u3'; size = 973312 },
        @{ name = 'jq-windows-amd64.exe'; browser_download_url = 'u4'; size = 1035264 },
        @{ name = 'jq-1.8.2.zip'; browser_download_url = 'u5'; size = 2173796 }
    )
    $best = Select-LatestAsset -Assets $assets -Owner 'jqlang' -Repo 'jq' -Tag 'jq-1.8.2'
    Write-Host ('最优资产: ' + $best.Name + ' / ' + (Get-SizeText $best.Size))
    if ($best.Name -ne 'jq-windows-amd64.exe') { $fail++ }
    $a2 = @(@{ name = 'app-linux.tar.gz'; browser_download_url = 'x'; size = 10 }, @{ name = 'app-win-x64.zip'; browser_download_url = 'y'; size = 20 })
    $b2 = Select-LatestAsset -Assets $a2 -Repo 'app'
    Write-Host ('最优资产2: ' + $b2.Name)
    if ($b2.Name -ne 'app-win-x64.zip') { $fail++ }
    Write-Host ('大小格式: ' + (Get-SizeText 1035264) + ' | ' + (Get-SizeText 2302) + ' | ' + (Get-SizeText 0))
    Write-Host ('文件名清洗: ' + (Get-SafeFileName 'a<b>:c"*d?.txt'))
    if ($fail -gt 0) { Write-Host "SELFTEST FAIL ($fail)"; exit 1 }
    Write-Host 'SELFTEST OK'
    exit 0
}

# ------------------------- 探测模式（验证后台任务链路） -------------------------
if ($Probe) {
    $ident = ConvertTo-RepoIdentity -Text $Probe
    if (-not $ident) { Write-Host "无法解析仓库地址: $Probe"; exit 2 }
    $queue = New-Object System.Collections.Concurrent.ConcurrentQueue[object]
    $task = @{ Kind = 'query'; Owner = $ident.Owner; Repo = $ident.Repo; Key = $ident.FullName }
    $ps = [PowerShell]::Create().AddScript($SCRIPT:JobBody).AddArgument($task).AddArgument($queue)
    $handle = $ps.BeginInvoke()
    $deadline = (Get-Date).AddSeconds(60)
    while (-not $handle.IsCompleted -and (Get-Date) -lt $deadline) { Start-Sleep -Milliseconds 200 }
    $item = $null
    while ($queue.TryDequeue([ref]$item)) {
        if ($item.Type -eq 'query') {
            if ($item.Ok) {
                $best = Select-LatestAsset -Assets $item.Assets -Owner $ident.Owner -Repo $ident.Repo -Tag $item.Tag
                Write-Host ('PROBE OK  ' + $item.Key + '  tag=' + $item.Tag + '  assets=' + @($item.Assets).Count + '  rate_remaining=' + $item.Remaining)
                Write-Host ('PROBE BEST ' + $best.Name + '  ' + (Get-SizeText $best.Size) + '  ' + $best.Url)
            } else {
                Write-Host ('PROBE FAIL ' + $item.Key + ' : ' + $item.Err)
            }
        }
    }
    try { $ps.EndInvoke($handle) | Out-Null; $ps.Dispose() } catch { }
    exit 0
}

# ------------------------- 下载自检模式（走与界面相同的下载链路） -------------------------
if ($TestDownload) {
    $ident = ConvertTo-RepoIdentity -Text $TestDownload
    if (-not $ident) { Write-Host "无法解析仓库地址: $TestDownload"; exit 2 }
    $queue = New-Object System.Collections.Concurrent.ConcurrentQueue[object]

    function Wait-Drain {
        param($Handle, $Q, $Pfx, $Seconds)
        $dl = (Get-Date).AddSeconds($Seconds)
        $rc = 0
        $lastProg = 0
        $lastReport = Get-Date
        while ((Get-Date) -lt $dl) {
            $it = $null
            while ($Q.TryDequeue([ref]$it)) {
                if ($it.Type -eq 'prog') {
                    $lastProg = [long]$it.Bytes
                    if (((Get-Date) - $lastReport).TotalSeconds -ge 10) {
                        $lastReport = Get-Date
                        Write-Host ('  ... 已接收 ' + $lastProg + ' 字节 via=' + $it.Via)
                    }
                    continue
                }
                $rc++
                if ($it.Type -eq 'query') { return @{ Done = $true; Item = $it } }
                if ($it.Type -eq 'dl-done') { return @{ Done = $true; Item = $it } }
                if ($it.Type -eq 'err') { return @{ Done = $true; Item = $it } }
            }
            if ($Handle.IsCompleted) { Start-Sleep -Milliseconds 150; continue }
            Start-Sleep -Milliseconds 100
        }
        return @{ Done = $false; Progress = $lastProg }
    }

    $q1 = [PowerShell]::Create().AddScript($SCRIPT:JobBody).AddArgument(@{ Kind = 'query'; Owner = $ident.Owner; Repo = $ident.Repo; Key = $ident.FullName }).AddArgument($queue)
    $h1 = $q1.BeginInvoke()
    $r1 = Wait-Drain -Handle $h1 -Q $queue -Seconds 90
    if (-not $r1.Done -or $r1.Item.Type -ne 'query' -or -not $r1.Item.Ok) {
        Write-Host ('TD QUERY FAIL: ' + $(if ($r1.Done) { [string]$r1.Item.Err } else { '超时' }))
        try { $q1.EndInvoke($h1) | Out-Null } catch { }
        $q1.Dispose()
        exit 3
    }
    $qi = $r1.Item
    $best = Select-LatestAsset -Assets $qi.Assets -Owner $ident.Owner -Repo $ident.Repo -Tag ([string]$qi.Tag)
    if (-not $best) { Write-Host 'TD NO ASSET'; try { $q1.EndInvoke($h1) | Out-Null } catch { }; $q1.Dispose(); exit 4 }
    Write-Host ('TD QUERY OK  tag=' + $qi.Tag + '  best=' + $best.Name + '  ' + (Get-SizeText $best.Size))
    try { $q1.EndInvoke($h1) | Out-Null } catch { }
    $q1.Dispose()

    $dir = Join-Path $DL_ROOT ('_selftest.' + $ident.Owner + '.' + $ident.Repo)
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $dest = New-UniquePath -Directory $dir -FileName (Get-SafeFileName ([string]$best.Name))
    $taskId = [guid]::NewGuid().ToString('N')
    $ctrlPath = Join-Path $env:TEMP ('qwen_ctrl_' + $taskId + '.txt')
    try { [System.IO.File]::WriteAllText($ctrlPath, 'run') } catch { }
    $prefSrc = ''
    try { if (Test-Path -LiteralPath $PREF_FILE) { $prefSrc = ([System.IO.File]::ReadAllText($PREF_FILE)).Trim() } } catch { }
    $cands = Get-DownloadCandidates -Url ([string]$best.Url) -Mode 'auto' -Pref $prefSrc
    Write-Host ('TD CANDIDATES=' + $cands.Count)
    $q2 = [PowerShell]::Create().AddScript($SCRIPT:JobBody).AddArgument(@{ Kind = 'download'; Id = $taskId; Key = $ident.FullName; Url = [string]$best.Url; Dest = $dest; Temp = ($dest + '.part'); Cands = $cands; CtrlFile = $ctrlPath }).AddArgument($queue)
    $h2 = $q2.BeginInvoke()
    $r2 = Wait-Drain -Handle $h2 -Q $queue -Seconds 300
    if (-not $r2.Done) { Write-Host 'TD DOWNLOAD TIMEOUT'; try { $q2.Stop() } catch { }; try { $q2.EndInvoke($h2) | Out-Null } catch { }; $q2.Dispose(); exit 5 }
    try { $q2.EndInvoke($h2) | Out-Null } catch { }
    $q2.Dispose()
    if ($r2.Item.Type -eq 'err') { Write-Host ('TD DOWNLOAD FAIL: ' + [string]$r2.Item.Err); exit 6 }
    $p = [string]$r2.Item.Path
    if (-not (Test-Path -LiteralPath $p)) { Write-Host ('TD MISSING FILE: ' + $p); exit 7 }
    $len = (Get-Item -LiteralPath $p).Length
    if ($len -le 0) { Write-Host ('TD EMPTY FILE: ' + $p); exit 8 }
    Write-Host ('TD DOWNLOAD OK  bytes=' + $len + '  ' + (Get-SizeText $len) + '  path=' + $p)
    exit 0
}

# ------------------------- 暂停 / 终止自检（无窗口） -------------------------
if ($TestPause) {
    $ident = ConvertTo-RepoIdentity -Text $TestPause
    if (-not $ident) { Write-Host "无法解析仓库地址: $TestPause"; exit 2 }
    $q0 = New-Object System.Collections.Concurrent.ConcurrentQueue[object]
    $h0 = [PowerShell]::Create().AddScript($SCRIPT:JobBody).AddArgument(@{ Kind = 'query'; Owner = $ident.Owner; Repo = $ident.Repo; Key = $ident.FullName }).AddArgument($q0).BeginInvoke()
    $best = $null; $qi2 = $null
    $end0 = (Get-Date).AddSeconds(90)
    while ((Get-Date) -lt $end0 -and -not $qi2) {
        $it = $null
        while ($q0.TryDequeue([ref]$it)) { if ($it.Type -eq 'query') { $qi2 = $it } }
        Start-Sleep -Milliseconds 120
    }
    if (-not $qi2 -or -not $qi2.Ok) { Write-Host ('TP QUERY FAIL ' + $(if ($qi2) { [string]$qi2.Err } else { '超时' })); exit 3 }
    $best = Select-LatestAsset -Assets $qi2.Assets -Owner $ident.Owner -Repo $ident.Repo -Tag ([string]$qi2.Tag)
    if (-not $best) { Write-Host 'TP NO ASSET'; exit 4 }
    # 暂停要来得及发出信号，挑一个体积适中的较大文件来测
    $asset = $best
    $pickSize = [long]$best.Size
    foreach ($a in @($qi2.Assets)) {
        if ($null -eq $a) { continue }
        $s = [long]0
        try { $s = [long]$a.Size } catch { $s = 0 }
        if ($s -ge 1572864 -and $s -le 12582912 -and ($s -gt $pickSize -or $pickSize -lt 1572864)) { $asset = $a; $pickSize = $s }
    }
    $best = $asset
    Write-Host ('TP 目标文件 ' + $best.Name + ' ' + (Get-SizeText $best.Size))

    $dir = Join-Path $env:TEMP 'qwen_pause_test'
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }

    function Run-Ctrl-Test {
        param([string]$Mode, $Asset, [string]$Dir)
        $dest = New-UniquePath -Directory $Dir -FileName (Get-SafeFileName ([string]$Asset.Name))
        $id = [guid]::NewGuid().ToString('N')
        $ctrl = Join-Path $Dir ('ctrl_' + $id + '.txt')
        [System.IO.File]::WriteAllText($ctrl, 'run')
        $qq = New-Object System.Collections.Concurrent.ConcurrentQueue[object]
        $cands = Get-DownloadCandidates -Url ([string]$Asset.Url) -Mode 'auto' -Pref ''
        $ps = [PowerShell]::Create().AddScript($SCRIPT:JobBody).AddArgument(@{ Kind = 'download'; Id = $id; Key = 'x/y'; Url = [string]$Asset.Url; Dest = $dest; Temp = ($dest + '.part'); Cands = $cands; CtrlFile = $ctrl }).AddArgument($qq)
        $hh = $ps.BeginInvoke()
        $actDone = $false; $actBytes = 0; $pausedBytes = -1; $finalType = ''; $resumed = $false
        $end = (Get-Date).AddSeconds(180)
        while ((Get-Date) -lt $end) {
            $it = $null
            while ($qq.TryDequeue([ref]$it)) {
                if ($it.Type -eq 'prog') {
                    $actBytes = [long]$it.Bytes
                    if ($actBytes -gt 512 -and -not $actDone) {
                        [System.IO.File]::WriteAllText($ctrl, $Mode)
                        $actDone = $true
                        Write-Host ('  发出 ' + $Mode + ' 信号（此时已下 ' + $actBytes + ' 字节）')
                    }
                }
                elseif ($it.Type -eq 'paused') { $pausedBytes = [long]$it.Bytes; Write-Host ('  收到已暂停，保留 ' + $pausedBytes + ' 字节'); }
                elseif ($it.Type -eq 'cancelled') { $finalType = 'cancelled' }
                elseif ($it.Type -eq 'dl-done') { $finalType = 'dl-done' }
                elseif ($it.Type -eq 'err') { $finalType = 'err：' + [string]$it.Err }
            }
            if ($finalType) { break }
            # 收到已暂停后，发出继续信号验证断点续传
            if ($Mode -eq 'pause' -and $pausedBytes -ge 0 -and -not $resumed) {
                $resumed = $true
                [System.IO.File]::WriteAllText($ctrl, 'run')
                Write-Host ('  发出继续信号，从 ' + $pausedBytes + ' 字节续传')
            }
            Start-Sleep -Milliseconds 120
        }
        try { $ps.EndInvoke($hh) | Out-Null } catch { }
        try { $ps.Dispose() } catch { }
        $part = $dest + '.part'
        $partKept = (Test-Path -LiteralPath $part)
        $fileKept = (Test-Path -LiteralPath $dest)
        $sz = 0; if ($fileKept) { $sz = (Get-Item -LiteralPath $dest).Length }
        return @{ Final = $finalType; Paused = $pausedBytes; Part = $partKept; File = $fileKept; Size = $sz }
    }

    Write-Host 'TP 用例一：下载中暂停 → 继续 → 完成'
    $r1 = Run-Ctrl-Test -Mode 'pause' -Asset $best -Dir $dir
    $ok1 = ($r1.Final -eq 'dl-done' -and $r1.Paused -gt 0 -and $r1.Size -gt 0)
    Write-Host ('  结果：' + $r1.Final + '  暂停时字节=' + $r1.Paused + '  完成大小=' + $r1.Size + '  → ' + $(if ($ok1) { '通过' } else { '不通过' }))

    Write-Host 'TP 用例二：下载中终止 → 中断且不留半成品'
    $r2 = Run-Ctrl-Test -Mode 'stop' -Asset $best -Dir $dir
    $ok2 = ($r2.Final -eq 'cancelled' -and -not $r2.Part)
    Write-Host ('  结果：' + $r2.Final + '  残留分片=' + $(if ($r2.Part) { '有' } else { '无' }) + '  → ' + $(if ($ok2) { '通过' } else { '不通过' }))

    if ($ok1 -and $ok2) { Write-Host 'TP OK'; exit 0 }
    Write-Host 'TP FAIL'; exit 5
}

# =====================================================================
# 图形界面
# =====================================================================
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

# 输入框灰色提示（占位符）：.NET Framework 的 TextBox 没有 PlaceholderText，改用系统 cue banner
if (-not ('GHDrv.CueBanner' -as [type])) {
    try {
        Add-Type -Namespace GHDrv -Name CueBanner -MemberDefinition @'
[DllImport("user32.dll", CharSet = CharSet.Unicode)]
public static extern IntPtr SendMessage(IntPtr hWnd, int Msg, IntPtr wParam, string lParam);
'@
    } catch { }
}
function Set-CueBanner {
    param($Ctl, [string]$Text)
    try { [void][GHDrv.CueBanner]::SendMessage($Ctl.Handle, 0x1701, [IntPtr]::Zero, $Text) } catch { }
}

$SCRIPT:repos = New-Object System.Collections.Generic.List[object]
$SCRIPT:cache = @{}
$SCRIPT:QUEUE = New-Object System.Collections.Concurrent.ConcurrentQueue[object]
$SCRIPT:JOBS = New-Object System.Collections.Generic.List[object]
$SCRIPT:act = @{}
$SCRIPT:dlId = ''
$SCRIPT:q = New-Object System.Collections.Generic.List[object]
$SCRIPT:armed = ''
$SCRIPT:clickArmTime = $null
$SCRIPT:pendingDownload = @{}
$SCRIPT:pendingNote = @{}
$SCRIPT:rate = -1
$SCRIPT:PREFS = Read-Prefs
$SCRIPT:ERRLOG = Join-Path $DATA_DIR 'error.log'
try { if (-not (Test-Path -LiteralPath $DATA_DIR)) { New-Item -ItemType Directory -Path $DATA_DIR -Force | Out-Null } } catch { }

# ------------------------- 数据持久化 -------------------------
function Read-ReposFile {
    if (-not (Test-Path -LiteralPath $DATA_FILE)) { return @() }
    try {
        $txt = [System.IO.File]::ReadAllText($DATA_FILE, [System.Text.Encoding]::UTF8)
        if ([string]::IsNullOrWhiteSpace($txt)) { return @() }
        $obj = ConvertFrom-Json $txt
        $out = @()
        foreach ($it in @($obj.repos)) {
            if ($null -eq $it) { continue }
            $id = ConvertTo-RepoIdentity -Text ([string]$it.FullName)
            if (-not $id) { continue }
            $note = ''
            try { if ($null -ne $it.Note) { $note = [string]$it.Note } } catch { }
            $pin = ''
            try { if ($null -ne $it.PinnedAsset) { $pin = [string]$it.PinnedAsset } } catch { }
            $out += [pscustomobject]@{ FullName = $id.FullName; Owner = $id.Owner; Repo = $id.Repo; Added = [string]$it.Added; Note = $note; PinnedAsset = $pin }
        }
        return $out
    } catch { return @() }
}

function Write-ReposFile {
    if (-not (Test-Path -LiteralPath $DATA_DIR)) { New-Item -ItemType Directory -Path $DATA_DIR -Force | Out-Null }
    $list = @($SCRIPT:repos | ForEach-Object {
            [pscustomobject]@{
                FullName    = $_.FullName
                Owner       = $_.Owner
                Repo        = $_.Repo
                Added       = $_.Added
                Note        = [string]$_.Note
                PinnedAsset = [string]$_.PinnedAsset
            }
        })
    $payload = [pscustomobject]@{ version = $VERSION; updated = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'); repos = $list }
    $json = ConvertTo-Json $payload -Depth 6
    [System.IO.File]::WriteAllText($DATA_FILE, $json, (New-Object System.Text.UTF8Encoding($true)))
    return $true
}

# ------------------------- 后台任务调度 -------------------------
function New-Job {
    param([hashtable]$Task)
    $ps = [PowerShell]::Create().AddScript($SCRIPT:JobBody).AddArgument($Task).AddArgument($SCRIPT:QUEUE)
    $h = $ps.BeginInvoke()
    $jid = ''
    try { if ($Task.ContainsKey('Id')) { $jid = [string]$Task.Id } } catch { }
    $SCRIPT:JOBS.Add([pscustomobject]@{ Instance = $ps; Handle = $h; Start = (Get-Date); Last = (Get-Date); Name = $Task.Kind; Id = $jid })
}

function Stop-AllJobs {
    # 注意：本环境下对 List[object] 变量套用 @() 会抛 ArgumentException，故直接遍历
    foreach ($j in $SCRIPT:JOBS) {
        try { $j.Instance.Stop() } catch { }
        try { $j.Instance.Dispose() } catch { }
    }
    $SCRIPT:JOBS.Clear()
}

# ------------------------- 界面构建 -------------------------
$form = New-Object System.Windows.Forms.Form
$form.Text = $APP_TITLE
$form.ClientSize = New-Object System.Drawing.Size(1024, 664)
$form.MinimumSize = New-Object System.Drawing.Size(880, 560)
$form.StartPosition = 'CenterScreen'
$form.BackColor = [System.Drawing.Color]::White
try { $form.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9.5, [System.Drawing.FontStyle]::Regular) } catch { }
if (Test-Path -LiteralPath $ICON_FILE) { try { $form.Icon = [System.Drawing.Icon]::ExtractAssociatedIcon($ICON_FILE) } catch { } }
if (-not $form.Icon) { try { $form.Icon = [System.Drawing.Icon]::ExtractAssociatedIcon([System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName) } catch { } }

$lblTitle = New-Object System.Windows.Forms.Label
$lblTitle.Text = '仓库下载器'
$lblTitle.SetBounds(16, 12, 400, 28)
$lblTitle.ForeColor = [System.Drawing.Color]::FromArgb(31, 35, 40)
try { $lblTitle.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 15, [System.Drawing.FontStyle]::Bold) } catch { }

$lblSub = New-Object System.Windows.Forms.Label
$lblSub.SetBounds(18, 42, 992, 20)
$lblSub.Anchor = 'Top, Left, Right'
$lblSub.ForeColor = [System.Drawing.Color]::FromArgb(110, 119, 129)

$lblInput = New-Object System.Windows.Forms.Label
$lblInput.Text = '仓库地址'
$lblInput.SetBounds(16, 76, 60, 22)

$txtRepo = New-Object System.Windows.Forms.TextBox
$txtRepo.SetBounds(82, 72, 590, 26)
$txtRepo.Anchor = 'Top, Left, Right'
$txtRepo.Font = $null
try { $txtRepo.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 10.5) } catch { }
$CUE_TEXT = '支持：作者/仓库 · 仓库主页链接 · JSON 网址（自动识别其中的仓库）'
$txtRepo.Add_HandleCreated({ Set-CueBanner -Ctl $txtRepo -Text $CUE_TEXT })

$btnAdd = New-Object System.Windows.Forms.Button
$btnAdd.Text = '添加仓库'
$btnAdd.SetBounds(682, 70, 120, 30)
$btnAdd.Anchor = 'Top, Right'
$btnAdd.BackColor = [System.Drawing.Color]::FromArgb(46, 160, 67)
$btnAdd.ForeColor = 'White'
$btnAdd.FlatStyle = 'Flat'

$btnDel = New-Object System.Windows.Forms.Button
$btnDel.Text = '删除仓库'
$btnDel.SetBounds(810, 70, 120, 30)
$btnDel.Anchor = 'Top, Right'
$btnDel.BackColor = [System.Drawing.Color]::FromArgb(207, 34, 46)
$btnDel.ForeColor = 'White'
$btnDel.FlatStyle = 'Flat'

$btnSelAll = New-Object System.Windows.Forms.Button
$btnSelAll.Text = '全选'
$btnSelAll.SetBounds(16, 106, 58, 26)
$btnSelAll.FlatStyle = 'Flat'
$btnSelAll.BackColor = [System.Drawing.Color]::FromArgb(240, 243, 246)

$btnSelInv = New-Object System.Windows.Forms.Button
$btnSelInv.Text = '反选'
$btnSelInv.SetBounds(80, 106, 58, 26)
$btnSelInv.FlatStyle = 'Flat'
$btnSelInv.BackColor = [System.Drawing.Color]::FromArgb(240, 243, 246)

$lblJobs = New-Object System.Windows.Forms.Label
$lblJobs.Text = '同时下载'
$lblJobs.SetBounds(152, 110, 74, 20)

$cmbJobs = New-Object System.Windows.Forms.ComboBox
$cmbJobs.SetBounds(228, 106, 56, 26)
$cmbJobs.DropDownStyle = 'DropDownList'
foreach ($jn in 1..5) { [void] $cmbJobs.Items.Add([string]$jn) }
$cmbJobs.SelectedIndex = 0

$lblHint = New-Object System.Windows.Forms.Label
$lblHint.SetBounds(300, 110, 270, 20)
$lblHint.ForeColor = [System.Drawing.Color]::FromArgb(110, 119, 129)
try { $lblHint.AutoEllipsis = $true } catch { }

$btnDlRoot = New-Object System.Windows.Forms.Button
$btnDlRoot.Text = '选择保存目录'
$btnDlRoot.SetBounds(584, 106, 110, 26)
$btnDlRoot.Anchor = 'Top, Right'
$btnDlRoot.FlatStyle = 'Flat'
$btnDlRoot.BackColor = [System.Drawing.Color]::FromArgb(240, 243, 246)

$tt = New-Object System.Windows.Forms.ToolTip

$chkOpen = New-Object System.Windows.Forms.CheckBox
$chkOpen.Text = '完成后打开文件夹'
$chkOpen.SetBounds(700, 108, 150, 22)
$chkOpen.Anchor = 'Top, Right'
$chkOpen.Checked = $true

$btnRefreshAll = New-Object System.Windows.Forms.Button
$btnRefreshAll.Text = '检查更新'
$btnRefreshAll.SetBounds(858, 105, 82, 26)
$btnRefreshAll.Anchor = 'Top, Right'
$btnRefreshAll.FlatStyle = 'Flat'
$btnRefreshAll.BackColor = [System.Drawing.Color]::FromArgb(240, 243, 246)

$list = New-Object System.Windows.Forms.ListView
$list.View = 'Details'
$list.FullRowSelect = $true
$list.GridLines = $true
$list.HideSelection = $false
$list.MultiSelect = $true
$list.CheckBoxes = $true
$list.AllowDrop = $true
$list.SetBounds(16, 140, 992, 384)
$list.Anchor = 'Top, Bottom, Left, Right'
[void] $list.Columns.Add('仓库', 195)
[void] $list.Columns.Add('备注', 125)
[void] $list.Columns.Add('最新版本', 145)
[void] $list.Columns.Add('发布时间', 100)
[void] $list.Columns.Add('下载文件', 215)
[void] $list.Columns.Add('大小', 78)
[void] $list.Columns.Add('状态', 128)
try { $list.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 10) } catch { }

$ctx = New-Object System.Windows.Forms.ContextMenuStrip
$m1 = $ctx.Items.Add('下载选中仓库（最新版本）')
$m2 = $ctx.Items.Add('选择要下载的文件…')
$m3 = $ctx.Items.Add('取消记住的文件')
$m4 = $ctx.Items.Add('编辑备注…')
$m5 = $ctx.Items.Add('查看版本说明')
[void] $ctx.Items.Add('-')
$m6 = $ctx.Items.Add('在浏览器中打开仓库')
[void] $ctx.Items.Add('-')
$mvUp = $ctx.Items.Add('上移一行（调整顺序）')
$mvDn = $ctx.Items.Add('下移一行（调整顺序）')
[void] $ctx.Items.Add('-')
$m7 = $ctx.Items.Add('删除该仓库')

$bar = New-Object System.Windows.Forms.ProgressBar
$bar.SetBounds(16, 534, 596, 20)
$bar.Anchor = 'Bottom, Left, Right'
$bar.Minimum = 0
$bar.Maximum = 100

$btnPause = New-Object System.Windows.Forms.Button
$btnPause.Text = '暂停'
$btnPause.SetBounds(624, 532, 78, 24)
$btnPause.Anchor = 'Bottom, Right'
$btnPause.Enabled = $false
$btnPause.FlatStyle = 'Flat'
$btnPause.BackColor = [System.Drawing.Color]::FromArgb(255, 243, 205)

$btnResume = New-Object System.Windows.Forms.Button
$btnResume.Text = '继续'
$btnResume.SetBounds(708, 532, 78, 24)
$btnResume.Anchor = 'Bottom, Right'
$btnResume.Enabled = $false
$btnResume.FlatStyle = 'Flat'
$btnResume.BackColor = [System.Drawing.Color]::FromArgb(210, 236, 255)

$btnStop = New-Object System.Windows.Forms.Button
$btnStop.Text = '终止'
$btnStop.SetBounds(792, 532, 78, 24)
$btnStop.Anchor = 'Bottom, Right'
$btnStop.Enabled = $false
$btnStop.FlatStyle = 'Flat'
$btnStop.BackColor = [System.Drawing.Color]::FromArgb(255, 225, 225)

$lblRate = New-Object System.Windows.Forms.Label
$lblRate.Text = ''
$lblRate.SetBounds(878, 536, 130, 20)
$lblRate.Anchor = 'Bottom, Right'
$lblRate.ForeColor = [System.Drawing.Color]::FromArgb(110, 119, 129)
$lblRate.TextAlign = 'MiddleRight'

$lblStatus = New-Object System.Windows.Forms.Label
$lblStatus.Text = '就绪。'
$lblStatus.SetBounds(16, 562, 992, 22)
$lblStatus.Anchor = 'Bottom, Left, Right'
$lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(55, 65, 81)

$btnDownload = New-Object System.Windows.Forms.Button
$btnDownload.Text = '下载选中仓库'
$btnDownload.SetBounds(16, 592, 150, 34)
$btnDownload.Anchor = 'Bottom, Left'
$btnDownload.BackColor = [System.Drawing.Color]::FromArgb(9, 105, 218)
$btnDownload.ForeColor = 'White'
$btnDownload.FlatStyle = 'Flat'

$btnPick = New-Object System.Windows.Forms.Button
$btnPick.Text = '选择要下载的文件…'
$btnPick.SetBounds(174, 592, 158, 34)
$btnPick.Anchor = 'Bottom, Left'
$btnPick.FlatStyle = 'Flat'
$btnPick.BackColor = [System.Drawing.Color]::FromArgb(240, 243, 246)

$btnNote = New-Object System.Windows.Forms.Button
$btnNote.Text = '查看版本说明'
$btnNote.SetBounds(340, 592, 130, 34)
$btnNote.Anchor = 'Bottom, Left'
$btnNote.FlatStyle = 'Flat'
$btnNote.BackColor = [System.Drawing.Color]::FromArgb(240, 243, 246)

$btnRemark = New-Object System.Windows.Forms.Button
$btnRemark.Text = '编辑备注…'
$btnRemark.SetBounds(478, 592, 110, 34)
$btnRemark.Anchor = 'Bottom, Left'
$btnRemark.FlatStyle = 'Flat'
$btnRemark.BackColor = [System.Drawing.Color]::FromArgb(240, 243, 246)

$btnOpen = New-Object System.Windows.Forms.Button
$btnOpen.Text = '打开下载目录'
$btnOpen.SetBounds(596, 592, 120, 34)
$btnOpen.Anchor = 'Bottom, Left'
$btnOpen.FlatStyle = 'Flat'
$btnOpen.BackColor = [System.Drawing.Color]::FromArgb(240, 243, 246)

$btnClear = New-Object System.Windows.Forms.Button
$btnClear.Text = '清空输入框'
$btnClear.SetBounds(724, 592, 100, 34)
$btnClear.Anchor = 'Bottom, Left'
$btnClear.FlatStyle = 'Flat'
$btnClear.BackColor = [System.Drawing.Color]::FromArgb(240, 243, 246)

[void] $form.Controls.AddRange(@(
        $lblTitle, $lblSub, $lblInput, $txtRepo, $btnAdd, $btnDel, $btnSelAll, $btnSelInv, $lblJobs, $cmbJobs, $lblHint, $btnDlRoot, $chkOpen, $btnRefreshAll,
        $list, $bar, $btnPause, $btnResume, $btnStop, $lblRate, $lblStatus,
        $btnDownload, $btnPick, $btnNote, $btnRemark, $btnOpen, $btnClear))
$list.ContextMenuStrip = $ctx

# 仓库地址输入框：中文右键菜单（替换系统自带的英文菜单）
$ctxTxt = New-Object System.Windows.Forms.ContextMenuStrip
$tc1 = $ctxTxt.Items.Add('剪切')
$tc2 = $ctxTxt.Items.Add('复制')
$tc3 = $ctxTxt.Items.Add('粘贴')
[void] $ctxTxt.Items.Add('-')
$tc4 = $ctxTxt.Items.Add('全选')
$tc5 = $ctxTxt.Items.Add('清空')
$txtRepo.ContextMenuStrip = $ctxTxt

$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 150

# ------------------------- 界面辅助 -------------------------
function Set-Status {
    param([string]$Text, [string]$Color = 'dark')
    $lblStatus.Text = $Text
    switch ($Color) {
        'ok' { $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(26, 127, 55) }
        'err' { $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(207, 34, 46) }
        'warn' { $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(191, 115, 0) }
        default { $lblStatus.ForeColor = [System.Drawing.Color]::FromArgb(55, 65, 81) }
    }
}

function Get-RepoByKey {
    param([string]$Key)
    return ($SCRIPT:repos | Where-Object { $_.FullName -eq $Key } | Select-Object -First 1)
}

function Get-SelectedItem {
    try { if ($list.SelectedItems.Count -gt 0) { return $list.SelectedItems[0] } } catch { }
    if ($list.Items.Count -eq 1) { return $list.Items[0] }
    return $null
}

function Get-SelectedKey {
    $it = Get-SelectedItem
    if ($it) { return [string]$it.Tag }
    return ''
}

# 多选：按列表顺序收集全部选中仓库，供批量下载与批量操作使用
function Get-SelectedKeys {
    $out = New-Object System.Collections.Generic.List[string]
    foreach ($it in $list.Items) {
        $on = $false
        try { $on = [bool]$it.Selected } catch { $on = $false }
        if ($on) {
            $k = [string]$it.Tag
            if ($k -and -not $out.Contains($k)) { $out.Add($k) }
        }
    }
    if ($out.Count -eq 0) {
        $one = Get-SelectedKey
        if ($one) { $out.Add($one) }
    }
    return $out
}

function Get-RowItem {
    param([string]$Key)
    foreach ($it in $list.Items) { if ([string]$it.Tag -eq $Key) { return $it } }
    return $null
}

# 勾选（复选框）多选：按列表顺序收集已勾选的仓库
function Get-CheckedKeys {
    $out = New-Object System.Collections.Generic.List[string]
    foreach ($it in $list.Items) {
        $on = $false
        try { $on = [bool]$it.Checked } catch { $on = $false }
        if ($on) {
            $k = [string]$it.Tag
            if ($k -and -not $out.Contains($k)) { $out.Add($k) }
        }
    }
    return $out
}

function Set-CheckedAll {
    param([switch]$Invert)
    if ($Invert) {
        foreach ($it in $list.Items) {
            $on = $false
            try { $on = [bool]$it.Checked } catch { $on = $false }
            try { $it.Checked = (-not $on) } catch { }
        }
        $n = (Get-CheckedKeys).Count
        Set-Status ('已反选：当前勾选 ' + $n + ' 个仓库。')
    } else {
        foreach ($it in $list.Items) { try { $it.Checked = $true } catch { } }
        Set-Status ('已全选：共 ' + $list.Items.Count + ' 个仓库。')
    }
}

function Clear-Checked {
    foreach ($it in $list.Items) { try { $it.Checked = $false } catch { } }
    Set-Status '已清空全部勾选。' 'warn'
}

function Read-PrefSource {
    try { if (Test-Path -LiteralPath $PREF_FILE) { return ([System.IO.File]::ReadAllText($PREF_FILE)).Trim() } } catch { }
    return ''
}

# 该仓库实际要下载的文件：优先用记住的文件，其次用自动推荐结果（Pinned 标记用于界面区分）
function Get-EffectiveAsset {
    param([string]$Key)
    $c = $SCRIPT:cache[$Key]
    if (-not $c -or -not $c.Ok) { return $null }
    $pin = ''
    $r = Get-RepoByKey -Key $Key
    if ($r) { try { $pin = [string]$r.PinnedAsset } catch { } }
    if ($pin) {
        foreach ($a in @($c.Assets)) {
            if ($null -eq $a) { continue }
            if ([string]$a.Name -eq $pin) {
                $sz = [long]0
                try { $sz = [long]$a.Size } catch { $sz = [long]0 }
                return [pscustomobject]@{ Name = $pin; Url = [string]$a.Url; Size = $sz; Pinned = $true }
            }
        }
    }
    if ($c.Best) {
        return [pscustomobject]@{ Name = [string]$c.Best.Name; Url = [string]$c.Best.Url; Size = [long]$c.Best.Size; Pinned = $false }
    }
    return $null
}

function Update-RowFromCache {
    param([string]$Key, [string]$StateText = '')
    foreach ($it in $list.Items) {
        if ([string]$it.Tag -ne $Key) { continue }
        $c = $SCRIPT:cache[$Key]
        $r = Get-RepoByKey -Key $Key
        $note = ''
        if ($r) { try { $note = [string]$r.Note } catch { } }
        $it.SubItems[1].Text = $note
        $it.SubItems[2].Text = '-'
        $it.SubItems[3].Text = '-'
        $it.SubItems[4].Text = '-'
        $it.SubItems[5].Text = '-'
        if ($c) {
            $tag = [string]$c.Tag
            if ($c.PreRelease) { $tag = $tag + '（预发布）' }
            $it.SubItems[2].Text = $tag
            try {
                $dt = [datetime]::Parse([string]$c.Published, [System.Globalization.CultureInfo]::InvariantCulture).ToLocalTime()
                $it.SubItems[3].Text = $dt.ToString('yyyy-MM-dd')
            } catch { $it.SubItems[3].Text = '-' }
            $eff = Get-EffectiveAsset -Key $Key
            if ($eff) {
                if ($eff.Pinned) { $it.SubItems[4].Text = [string]$eff.Name }
                else { $it.SubItems[4].Text = [string]$eff.Name + '（推荐）' }
                $it.SubItems[5].Text = Get-SizeText $eff.Size
            } elseif (@($c.Assets).Count -gt 0) {
                $it.SubItems[4].Text = '(' + @($c.Assets).Count + ' 个文件)'
            }
            if (-not $c.Ok) { $it.SubItems[2].Text = '获取失败' }
        }
        if ($StateText) { $it.SubItems[6].Text = $StateText }
        elseif ($c -and $c.Ok) { $it.SubItems[6].Text = '可下载' }
        elseif ($c -and -not $c.Ok) { $it.SubItems[6].Text = '查询失败' }
    }
}

function Rebuild-List {
    $prev = Get-SelectedKey
    $checked = Get-CheckedKeys
    $list.BeginUpdate()
    $list.Items.Clear()
    foreach ($r in $SCRIPT:repos) {
        $item = New-Object System.Windows.Forms.ListViewItem
        for ($z = 0; $z -lt 6; $z++) { [void] $item.SubItems.Add('') }
        $item.Text = $r.FullName
        $item.Tag = $r.FullName
        $item.ForeColor = [System.Drawing.Color]::FromArgb(31, 35, 40)
        $list.Items.Add($item) | Out-Null
        Update-RowFromCache -Key $r.FullName -StateText $(if ($SCRIPT:cache[$r.FullName]) { $(if ($SCRIPT:cache[$r.FullName].Ok) { '可下载' } else { '查询失败' }) } else { '未查询' })
    }
    # 恢复重建前的勾选状态，刷新列表不会把已勾选的仓库取消掉
    foreach ($k in $checked) {
        $it = Get-RowItem -Key ([string]$k)
        if ($it) { try { $it.Checked = $true } catch { } }
    }
    $list.EndUpdate()
    if ($prev) {
        foreach ($it in $list.Items) { if ([string]$it.Tag -eq $prev) { $it.Selected = $true; break } }
    }
}

# 拖动排序：把 FromKey 这一行挪到 ToKey 这一行的位置（或紧随其后），顺序随即写回本地文件
function Move-RepoOrder {
    param([string]$FromKey, [string]$ToKey, [switch]$After)
    if (-not $FromKey -or -not $ToKey -or $FromKey -eq $ToKey) { return $false }
    $fi = -1; $ti = -1
    for ($i = 0; $i -lt $SCRIPT:repos.Count; $i++) {
        if ($SCRIPT:repos[$i].FullName -eq $FromKey) { $fi = $i }
        if ($SCRIPT:repos[$i].FullName -eq $ToKey) { $ti = $i }
    }
    if ($fi -lt 0 -or $ti -lt 0) { return $false }
    $moving = $SCRIPT:repos[$fi]
    $SCRIPT:repos.RemoveAt($fi)
    if ($After) { $ti = $ti + 1 }
    if ($fi -lt $ti) { $ti = $ti - 1 }
    if ($ti -lt 0) { $ti = 0 }
    if ($ti -gt $SCRIPT:repos.Count) { $ti = $SCRIPT:repos.Count }
    $SCRIPT:repos.Insert($ti, $moving)
    try { Write-ReposFile | Out-Null } catch { }
    Rebuild-List
    Set-Status ('已调整顺序：' + $FromKey + ' 现在在第 ' + ($ti + 1) + ' 位（顺序已保存，重启后保持）。') 'ok'
    return $true
}

function Shift-RepoOrder {
    param([string]$Key, [int]$Delta)
    if (-not $Key) { Set-Status '请先选择要移动的仓库。' 'warn'; return }
    $i = -1
    for ($k = 0; $k -lt $SCRIPT:repos.Count; $k++) { if ($SCRIPT:repos[$k].FullName -eq $Key) { $i = $k; break } }
    if ($i -lt 0) { return }
    $j = $i + $Delta
    if ($j -lt 0 -or $j -ge $SCRIPT:repos.Count) { Set-Status '已经到了列表的第一行或最后一行。' 'warn'; return }
    $moving = $SCRIPT:repos[$i]
    $SCRIPT:repos.RemoveAt($i)
    $SCRIPT:repos.Insert($j, $moving)
    try { Write-ReposFile | Out-Null } catch { }
    Rebuild-List
    Set-Status ($Key + ' 已移动到第 ' + ($j + 1) + ' 位（顺序已保存，重启后保持）。') 'ok'
}

# ------------------------- 业务动作 -------------------------
function Start-Query {
    param([string]$Key, [switch]$Silent)
    $r = Get-RepoByKey -Key $Key
    if (-not $r) { return }
    Update-RowFromCache -Key $Key -StateText '查询中…'
    New-Job -Task @{ Kind = 'query'; Owner = $r.Owner; Repo = $r.Repo; Key = $Key }
    if (-not $Silent) { Set-Status ('正在查询 ' + $Key + ' 的最新 Release …') }
}

# ------------------------- 下载队列与暂停控制 -------------------------
function Get-JobLimit {
    $n = 1
    try { $n = [int]$cmbJobs.SelectedIndex + 1 } catch { $n = 1 }
    if ($n -lt 1 -or $n -gt 5) { $n = 1 }
    return $n
}

function Set-DlControls {
    param([bool]$Running, [bool]$Paused)
    $btnPause.Enabled = $Running
    $btnResume.Enabled = $Running
    $btnStop.Enabled = $Running
}

function Update-DlButtons {
    Set-DlControls -Running ($SCRIPT:act.Count -gt 0) -Paused $false
}

function Write-Ctrl {
    param([string]$Id, [string]$Text)
    try {
        $t = $SCRIPT:act[$Id]
        if ($t -and $t.CtrlFile) { [System.IO.File]::WriteAllText([string]$t.CtrlFile, $Text) }
    } catch { }
}

function Clear-CtrlFile {
    param([string]$Id)
    try {
        $t = $SCRIPT:act[$Id]
        if ($t -and $t.CtrlFile -and (Test-Path -LiteralPath ([string]$t.CtrlFile))) { Remove-Item -LiteralPath ([string]$t.CtrlFile) -Force -ErrorAction SilentlyContinue }
    } catch { }
}

function Remove-ActTask {
    param([string]$Id)
    if (-not $Id) { return }
    Clear-CtrlFile -Id $Id
    if ($SCRIPT:act.ContainsKey($Id)) { $SCRIPT:act.Remove($Id) }
    if ($SCRIPT:dlId -eq $Id) { $SCRIPT:dlId = '' }
    Update-DlButtons
    Update-QueueStatus
}

function Get-ActIdList {
    $out = New-Object System.Collections.Generic.List[string]
    foreach ($k in $SCRIPT:act.Keys) { $out.Add([string]$k) }
    return $out
}

function Get-ActCount { return $SCRIPT:act.Count }

function Clear-AllAct {
    foreach ($k in @($SCRIPT:act.Keys)) { Clear-CtrlFile -Id ([string]$k) }
    $SCRIPT:act = @{}
    $SCRIPT:dlId = ''
    Update-DlButtons
}

function Get-ActByKey {
    param([string]$Key)
    foreach ($k in @($SCRIPT:act.Keys)) { if ([string]$SCRIPT:act[$k].Key -eq $Key) { return $SCRIPT:act[$k] } }
    return $null
}

function Get-ActById {
    param([string]$Id)
    if ($Id -and $SCRIPT:act.ContainsKey($Id)) { return $SCRIPT:act[$Id] }
    return $null
}

function Get-ActIdsForSelection {
    # 暂停/继续/终止的作用范围：已勾选的行对应的任务；没有勾选则为进度条当前显示的任务
    $ids = New-Object System.Collections.Generic.List[string]
    $keys = Get-CheckedKeys
    foreach ($k in $keys) {
        $t = Get-ActByKey -Key ([string]$k)
        if ($t -and -not $ids.Contains([string]$t.Id)) { $ids.Add([string]$t.Id) }
    }
    if ($ids.Count -eq 0 -and $SCRIPT:dlId -and $SCRIPT:act.ContainsKey($SCRIPT:dlId)) { $ids.Add($SCRIPT:dlId) }
    return $ids
}

function Act-Summary {
    # 多任务时的数量说明，附加在进度提示后面
    $run = $SCRIPT:act.Count
    $wait = $SCRIPT:q.Count
    if ($run -le 1 -and $wait -le 0) { return '' }
    $s = '（进行 ' + $run + ' 个'
    if ($wait -gt 0) { $s = $s + '，排队 ' + $wait + ' 个' }
    return $s + '）'
}

function Begin-Download {
    param([string]$Key, $Asset)
    $r = Get-RepoByKey -Key $Key
    if (-not $r) { return }
    if (-not $Asset -or [string]::IsNullOrWhiteSpace([string]$Asset.Url)) { return }
    if (Get-ActByKey -Key $Key) { Set-Status ($Key + ' 正在下载中，无需重复添加。') 'warn'; return }
    $dir = Get-DlRoot
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $fname = Get-SafeFileName ([string]$Asset.Name)
    $dest = New-UniquePath -Directory $dir -FileName $fname
    $id = [guid]::NewGuid().ToString('N')
    $ctrl = Join-Path $DATA_DIR ('ctrl_' + $id + '.txt')
    try { [System.IO.File]::WriteAllText($ctrl, 'run') } catch { }
    $sz = [long]0
    try { $sz = [long]$Asset.Size } catch { $sz = [long]0 }
    $SCRIPT:act[$id] = @{
        Id        = $id
        Key       = $Key
        File      = $fname
        Dest      = $dest
        Start     = (Get-Date)
        Last      = (Get-Date)
        Via       = ''
        Bytes     = 0
        Total     = $sz
        OpenAfter = $chkOpen.Checked
        Paused    = $false
        StopAt    = $null
        CtrlFile  = $ctrl
    }
    $SCRIPT:dlId = $id
    $bar.Value = 0
    Update-DlButtons
    $cands = Get-DownloadCandidates -Url ([string]$Asset.Url) -Mode 'auto' -Pref (Read-PrefSource)
    New-Job -Task @{ Kind = 'download'; Id = $id; Key = $Key; Url = [string]$Asset.Url; Dest = $dest; Temp = ($dest + '.part'); PrefFile = $PREF_FILE; Cands = $cands; CtrlFile = $ctrl }
    Set-Status (('开始下载 ' + $Key + ' → ' + $fname + '（自动跟随本机网络环境）') + (Act-Summary)) 'ok'
    Update-RowFromCache -Key $Key -StateText '下载中'
}

function Update-QueueStatus {
    if ($SCRIPT:q.Count -le 0) { return }
    if ($SCRIPT:act.Count -ge (Get-JobLimit)) { Set-Status ('下载队列还有 ' + $SCRIPT:q.Count + ' 个仓库待下载 …') }
}

function Try-Start-Next {
    # 并发推进：活动任务数未到上限就继续从队列取任务启动
    while ($SCRIPT:q.Count -gt 0) {
        if ($SCRIPT:act.Count -ge (Get-JobLimit)) { Update-QueueStatus; return }
        $it = $SCRIPT:q[0]
        $key = [string]$it.Key
        $asset = $it.Asset
        if (-not $asset -or [string]::IsNullOrWhiteSpace([string]$asset.Url)) {
            $c = $SCRIPT:cache[$key]
            if ($c -and -not $c.Ok) {
                $SCRIPT:q.RemoveAt(0)
                Update-RowFromCache -Key $key -StateText '查询失败'
                continue
            }
            if (-not $c) {
                $SCRIPT:pendingDownload[$key] = $true
                Update-RowFromCache -Key $key -StateText '查询中…'
                Start-Query -Key $key -Silent
                return
            }
            $asset = Get-EffectiveAsset -Key $key
            if (-not $asset) {
                $SCRIPT:q.RemoveAt(0)
                Update-RowFromCache -Key $key -StateText '无可用文件'
                Set-Status ($key + ' 的最新 Release 没有可下载文件，已跳过。') 'warn'
                continue
            }
        }
        $SCRIPT:q.RemoveAt(0)
        Begin-Download -Key $key -Asset $asset
    }
    Update-DlButtons
}

function Queue-Download {
    param([string]$Key, [switch]$AllSelected)
    $keys = New-Object System.Collections.Generic.List[string]
    if ($AllSelected) {
        # 勾了复选框就按勾选下载；一个都没勾时退回按高亮选中的行下载
        foreach ($k in Get-CheckedKeys) { $keys.Add($k) }
        if ($keys.Count -eq 0) { foreach ($k in Get-SelectedKeys) { $keys.Add($k) } }
    }
    elseif ($Key) { $keys.Add($Key) }
    if ($keys.Count -eq 0) { Set-Status '请先勾选要下载的仓库（点行选中后用 Ctrl/Shift 也可以多选）。' 'warn'; return }
    $n = 0
    foreach ($k in $keys) {
        if (-not (Get-RepoByKey -Key $k)) { continue }
        if (Get-ActByKey -Key $k) { continue }
        $SCRIPT:q.Add(@{ Key = $k; Asset = (Get-EffectiveAsset -Key $k) })
        Update-RowFromCache -Key $k -StateText '排队中'
        $n++
    }
    if ($n -eq 0) { Set-Status '选中的仓库正在下载中，或已不在列表中。' 'warn'; return }
    Set-Status ('已加入下载队列：' + $n + ' 个仓库（同时下载 ' + (Get-JobLimit) + ' 个）。')
    Try-Start-Next
}

function Pause-Download {
    $ids = Get-ActIdsForSelection
    if ($ids.Count -eq 0) { Set-Status '当前没有在进行的下载任务。' 'warn'; return }
    $n = 0
    foreach ($id in $ids) {
        $t = Get-ActById -Id ([string]$id)
        if (-not $t -or $t.Paused) { continue }
        Write-Ctrl -Id ([string]$id) -Text 'pause'
        $t.Paused = $true
        Update-RowFromCache -Key ([string]$t.Key) -StateText '已暂停'
        $n++
    }
    if ($n -eq 0) { Set-Status '选中的任务已经处于暂停状态。' 'warn'; return }
    Update-DlButtons
    Set-Status (('已暂停 ' + $n + ' 个任务（已下载部分保留，点「继续」可从断点接着下载）') + (Act-Summary)) 'warn'
}

function Resume-Download {
    $ids = Get-ActIdsForSelection
    if ($ids.Count -eq 0) { Set-Status '当前没有在进行的下载任务。' 'warn'; return }
    $n = 0
    foreach ($id in $ids) {
        $t = Get-ActById -Id ([string]$id)
        if (-not $t -or -not $t.Paused) { continue }
        Write-Ctrl -Id ([string]$id) -Text 'run'
        $t.Paused = $false
        $t.Last = (Get-Date)
        Update-RowFromCache -Key ([string]$t.Key) -StateText '等待继续'
        $n++
    }
    if ($n -eq 0) { Set-Status '选中的任务并未处于暂停状态。' 'warn'; return }
    Update-DlButtons
    Set-Status (('继续下载 ' + $n + ' 个任务') + (Act-Summary)) 'ok'
}

function Stop-Download {
    $ids = Get-ActIdsForSelection
    if ($ids.Count -eq 0) { Set-Status '当前没有在进行的下载任务。' 'warn'; return }
    $n = 0
    foreach ($id in $ids) {
        $t = Get-ActById -Id ([string]$id)
        if (-not $t) { continue }
        Write-Ctrl -Id ([string]$id) -Text 'stop'
        $t.StopAt = (Get-Date)
        $n++
    }
    if ($n -eq 0) { return }
    Set-Status (('正在终止 ' + $n + ' 个任务 …（未完成的部分会被清理）') + (Act-Summary)) 'warn'
}

function Download-For {
    param([string]$Key)
    if ([string]::IsNullOrWhiteSpace($Key)) { Queue-Download -Key '' -AllSelected; return }
    Queue-Download -Key $Key
}

function Add-Repo {
    $text = $txtRepo.Text
    $ident = ConvertTo-RepoIdentity -Text $text
    if (-not $ident) {
        $t = ''
        try { $t = $text.Trim() } catch { $t = '' }
        if ($t -match '^(?i)https?://\S+\.json(\?[^\s]*)?$') {
            Start-JsonScan -Url $t
            return
        }
    }
    if (-not $ident) {
        [System.Windows.Forms.MessageBox]::Show('无法识别该地址。`n支持以下写法：`n1. 仓库 Releases 页链接`n2. 仓库主页链接`n3. 作者/仓库`n4. JSON 文件网址（会自动识别文件里的仓库地址）', $APP_TITLE, 'OK', 'Error') | Out-Null
        $txtRepo.Focus(); return
    }
    if (Get-RepoByKey -Key $ident.FullName) {
        Set-Status ($ident.FullName + ' 已在列表中。') 'warn'
        foreach ($it in $list.Items) { if ([string]$it.Tag -eq $ident.FullName) { $it.Selected = $true } }
        $txtRepo.Clear(); $txtRepo.Focus(); return
    }
    $SCRIPT:repos.Add([pscustomobject]@{ FullName = $ident.FullName; Owner = $ident.Owner; Repo = $ident.Repo; Added = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'); Note = ''; PinnedAsset = '' })
    try {
        Write-ReposFile | Out-Null
    } catch {
        [System.Windows.Forms.MessageBox]::Show('仓库已加入列表，但保存配置文件失败：' + $_.Exception.Message, $APP_TITLE, 'OK', 'Warning') | Out-Null
    }
    Rebuild-List
    foreach ($it in $list.Items) { if ([string]$it.Tag -eq $ident.FullName) { $it.Selected = $true; $it.EnsureVisible() } }
    $txtRepo.Clear(); $txtRepo.Focus()
    Set-Status ('已添加 ' + $ident.FullName + '（列表共 ' + $SCRIPT:repos.Count + ' 个仓库），正在获取最新版本 …') 'ok'
    Start-Query -Key $ident.FullName -Silent
}

function Start-JsonScan {
    param([string]$Url)
    Set-Status ('正在读取 JSON：' + $Url + ' …')
    New-Job -Task @{ Kind = 'json'; Url = $Url }
}

function Add-FromJsonList {
    param([string]$Url, $List)
    $arr = @($List)
    if ($arr.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show('这个 JSON 里没有发现有效的仓库地址。', $APP_TITLE, 'OK', 'Information') | Out-Null
        return
    }
    $news = New-Object System.Collections.Generic.List[object]
    $dup = 0
    foreach ($k in $arr) {
        $kk = [string]$k
        if (Get-RepoByKey -Key $kk) { $dup++; continue }
        $news.Add($kk)
    }
    if ($news.Count -eq 0) {
        Set-Status ('JSON 里的 ' + $arr.Count + ' 个仓库已全部在列表中。') 'warn'
        return
    }
    $preview = ''
    $showN = [Math]::Min(15, $news.Count)
    for ($i = 0; $i -lt $showN; $i++) { $preview += '· ' + [string]$news[$i] + "`n" }
    if ($news.Count -gt $showN) { $preview += ('… 等共 ' + $news.Count + ' 个') }
    $msg = '从该 JSON 中识别到 ' + $arr.Count + ' 个仓库：' + "`n`n" + $preview + "`n" + ('已存在的 ' + $dup + ' 个将自动跳过。`n`n要把这 ' + $news.Count + ' 个新仓库全部添加进来吗？')
    $ans = [System.Windows.Forms.MessageBox]::Show($msg, 'JSON 仓库地址', 'YesNo', 'Question')
    if ($ans -ne 'Yes') { return }
    foreach ($kk in $news.ToArray()) {
        $idp = ConvertTo-RepoIdentity -Text ([string]$kk)
        if (-not $idp) { continue }
        $SCRIPT:repos.Add([pscustomobject]@{ FullName = $idp.FullName; Owner = $idp.Owner; Repo = $idp.Repo; Added = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'); Note = ''; PinnedAsset = '' })
    }
    try { Write-ReposFile | Out-Null } catch { }
    Rebuild-List
    $txtRepo.Clear(); $txtRepo.Focus()
    Set-Status ('已从 JSON 添加 ' + $news.Count + ' 个仓库（列表共 ' + $SCRIPT:repos.Count + ' 个），正在获取版本信息 …') 'ok'
    foreach ($kk in $news.ToArray()) { Start-Query -Key ([string]$kk) -Silent }
}

function Remove-Repo {
    param([string]$Key)
    if ([string]::IsNullOrWhiteSpace($Key)) {
        [System.Windows.Forms.MessageBox]::Show('请先在列表中点击选择要删除的仓库。', $APP_TITLE, 'OK', 'Information') | Out-Null
        return
    }
    $r = Get-RepoByKey -Key $Key
    $ans = [System.Windows.Forms.MessageBox]::Show('确定要从列表中删除 ' + $Key + ' 吗？`n（仅删除仓库记录，已下载的文件会保留）', $APP_TITLE, 'YesNo', 'Question')
    if ($ans -ne 'Yes') { return }
    $idx = -1
    for ($i = 0; $i -lt $SCRIPT:repos.Count; $i++) { if ($SCRIPT:repos[$i].FullName -eq $Key) { $idx = $i; break } }
    if ($idx -ge 0) { $SCRIPT:repos.RemoveAt($idx) }
    $SCRIPT:cache.Remove($Key)
    if ($SCRIPT:pendingDownload.ContainsKey($Key)) { $SCRIPT:pendingDownload.Remove($Key) }
    if ($SCRIPT:armed -eq $Key) { $SCRIPT:armed = '' }
    try { Write-ReposFile | Out-Null } catch { Set-Status ('删除成功，但写入配置文件失败：' + $_.Exception.Message) 'err' }
    Rebuild-List
    Set-Status ('已删除 ' + $Key + '（列表剩余 ' + $SCRIPT:repos.Count + ' 个仓库）') 'warn'
}

function Remove-RepoMany {
    param($Keys)
    $arr = @($Keys)
    if ($arr.Count -eq 0) { Remove-Repo -Key ''; return }
    if ($arr.Count -eq 1) { Remove-Repo -Key ([string]$arr[0]); return }
    $ans = [System.Windows.Forms.MessageBox]::Show('确定要删除选中的 ' + $arr.Count + ' 个仓库吗？' + "`n" + '（仅删除列表记录，已下载的文件会保留）', $APP_TITLE, 'YesNo', 'Question')
    if ($ans -ne 'Yes') { return }
    foreach ($k in $arr) {
        $kk = [string]$k
        for ($i = $SCRIPT:repos.Count - 1; $i -ge 0; $i--) {
            if ($SCRIPT:repos[$i].FullName -eq $kk) { $SCRIPT:repos.RemoveAt($i) }
        }
        $SCRIPT:cache.Remove($kk)
        if ($SCRIPT:pendingDownload.ContainsKey($kk)) { $SCRIPT:pendingDownload.Remove($kk) }
        for ($qi = $SCRIPT:q.Count - 1; $qi -ge 0; $qi--) {
            if ([string]$SCRIPT:q[$qi].Key -eq $kk) { $SCRIPT:q.RemoveAt($qi) }
        }
        if ($SCRIPT:armed -eq $kk) { $SCRIPT:armed = '' }
    }
    try { Write-ReposFile | Out-Null } catch { Set-Status ('删除成功，但写入配置文件失败：' + $_.Exception.Message) 'err' }
    Rebuild-List
    Set-Status ('已删除 ' + $arr.Count + ' 个仓库（列表剩余 ' + $SCRIPT:repos.Count + ' 个）') 'warn'
}

function Show-AssetPicker {
    param([string]$Key)
    if ([string]::IsNullOrWhiteSpace($Key)) { Set-Status '请先在列表中选择一个仓库。' 'warn'; return }
    $c = $SCRIPT:cache[$Key]
    if (-not $c -or -not $c.Ok) {
        Set-Status ('正在获取 ' + $Key + ' 的 Release 文件列表 …')
        $SCRIPT:pendingPick = $Key
        Start-Query -Key $Key -Silent
        return
    }
    $assets = @($c.Assets)
    if ($assets.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show('该版本没有可供选择的构建文件，下载时将使用源码压缩包。', $APP_TITLE, 'OK', 'Information') | Out-Null
        return
    }
    $r = Get-RepoByKey -Key $Key
    $pinNow = ''
    if ($r) { try { $pinNow = [string]$r.PinnedAsset } catch { } }
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = $Key + ' · 最新版本 ' + [string]$c.Tag + ' · 选择要下载的文件'
    $dlg.ClientSize = New-Object System.Drawing.Size(760, 460)
    $dlg.StartPosition = 'CenterParent'
    try { $dlg.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9.5) } catch { }
    $lv = New-Object System.Windows.Forms.ListView
    $lv.View = 'Details'; $lv.FullRowSelect = $true; $lv.GridLines = $true
    $lv.SetBounds(14, 14, 732, 394)
    $lv.Anchor = 'Top, Bottom, Left, Right'
    [void] $lv.Columns.Add('文件名', 400)
    [void] $lv.Columns.Add('大小', 110)
    [void] $lv.Columns.Add('说明', 190)
    foreach ($a in $assets) {
        $it = New-Object System.Windows.Forms.ListViewItem([string]$a.Name)
        [void] $it.SubItems.Add((Get-SizeText $a.Size))
        $tag2 = ''
        $ln = ([string]$a.Name).ToLowerInvariant()
        if ($ln -match 'win|exe|msi') { $tag2 = 'Windows' } elseif ($ln -match 'linux') { $tag2 = 'Linux' } elseif ($ln -match 'mac|darwin|osx') { $tag2 = 'macOS' }
        if ($ln -match 'x64|amd64|64') { $tag2 = ($tag2 + ' 64位').Trim() }
        if ($ln -match 'arm|aarch|386|i686') { $tag2 = ($tag2 + ' 其他架构').Trim() }
        [void] $it.SubItems.Add($tag2)
        $it.Tag = $a
        $lv.Items.Add($it) | Out-Null
    }
    $sel = $null
    foreach ($it in $lv.Items) {
        if ([string]$it.Tag.Name -eq $pinNow) { $sel = $it; break }
    }
    if (-not $sel -and $c.Best) {
        foreach ($it in $lv.Items) { if ([string]$it.Tag.Name -eq [string]$c.Best.Name) { $sel = $it; break } }
    }
    if (-not $sel -and $lv.Items.Count -gt 0) { $sel = $lv.Items[0] }
    if ($sel) { $sel.Selected = $true; $sel.EnsureVisible(); $sel.BackColor = [System.Drawing.Color]::FromArgb(232, 245, 233) }
    $lb = New-Object System.Windows.Forms.Label
    if ($pinNow) { $lb.Text = ('当前已记住：' + $pinNow + '（点「记住所选」可更换）') }
    else { $lb.Text = '绿色高亮为推荐文件。选定后只记住，不会立即下载。' }
    $lb.Dock = 'Fill'
    $lb.TextAlign = 'MiddleLeft'
    $lb.ForeColor = [System.Drawing.Color]::FromArgb(110, 119, 129)
    try { $lb.AutoEllipsis = $true } catch { }
    # 按钮放在停靠面板里靠右自动排列，位置由布局引擎决定，不会再被别的控件压住
    $pnl = New-Object System.Windows.Forms.Panel
    $pnl.Dock = 'Bottom'
    $pnl.Height = 52
    try { $pnl.Padding = New-Object System.Windows.Forms.Padding(14, 9, 14, 9) } catch { }
    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = '记住所选'
    $ok.Size = New-Object System.Drawing.Size(104, 34)
    $ok.Dock = 'Right'
    $ok.BackColor = [System.Drawing.Color]::FromArgb(9, 105, 218); $ok.ForeColor = 'White'; $ok.FlatStyle = 'Flat'
    $unpin = New-Object System.Windows.Forms.Button
    $unpin.Text = '取消记住'
    $unpin.Size = New-Object System.Drawing.Size(104, 34)
    $unpin.Dock = 'Right'
    $unpin.FlatStyle = 'Flat'
    $cancel = New-Object System.Windows.Forms.Button
    $cancel.Text = '关闭'
    $cancel.Size = New-Object System.Drawing.Size(104, 34)
    $cancel.Dock = 'Right'
    $cancel.DialogResult = 'Cancel'
    [void] $pnl.Controls.AddRange(@($lb, $ok, $unpin, $cancel))
    [void] $dlg.Controls.AddRange(@($lv, $pnl))
    $ok.Add_Click({
        if ($lv.SelectedItems.Count -eq 0) { return }
        $SCRIPT:pickChoice = [string]$lv.SelectedItems[0].Tag.Name
        $dlg.Close()
    })
    $lv.Add_MouseDoubleClick({
        if ($lv.SelectedItems.Count -eq 0) { return }
        $SCRIPT:pickChoice = [string]$lv.SelectedItems[0].Tag.Name
        $dlg.Close()
    })
    $unpin.Add_Click({ $SCRIPT:pickChoice = ''; $dlg.Close() })
    $SCRIPT:pickChoice = $null

    # ---------------- 界面自检（仅 -TestPicker 时启用）----------------
    # 用无模态窗口打开本对话框，量出每个按钮的实际位置和大小，
    # 判断是否有任何按钮跑出窗口可视区或彼此重叠；然后截图并自动关闭。
    if ($TestPicker -and $Key -eq $TestPicker) {
        $dlg.Add_Shown({
            $dlg.Activate()
            $tag = $dlg.Name
            $cw = $dlg.ClientSize.Width; $ch = $dlg.ClientSize.Height
            $lines = New-Object System.Collections.Generic.List[string]
            $lines.Add('CLIENT ' + $cw + 'x' + $ch)
            $rects = @()
            foreach ($pair in @(@('记住所选', $ok), @('取消记住', $unpin), @('关闭', $cancel))) {
                $nm = $pair[0]; $ct = $pair[1]
                $dlg.Refresh()
                $p0 = $ct.PointToScreen([System.Drawing.Point]::Empty)
                $tl = $dlg.PointToClient($p0)
                $b = New-Object System.Drawing.Rectangle($tl.X, $tl.Y, $ct.Width, $ct.Height)
                $lines.Add(('BTN ' + $nm + ' L=' + $b.Left + ' T=' + $b.Top + ' R=' + $b.Right + ' B=' + $b.Bottom))
                $rects += , @{ Name = $nm; Rect = $b }
                if ($b.Left -lt 0 -or $b.Top -lt 0 -or $b.Right -gt $cw -or $b.Bottom -gt $ch) { $lines.Add('  !! OUT-OF-BOUNDS ' + $nm) }
            }
            for ($i = 0; $i -lt $rects.Count; $i++) {
                for ($j = $i + 1; $j -lt $rects.Count; $j++) {
                    $r1 = $rects[$i].Rect; $r2 = $rects[$j].Rect
                    $ov = [System.Drawing.Rectangle]::Intersect($r1, $r2)
                    if ($ov.Width -gt 0 -and $ov.Height -gt 0) { $lines.Add('  !! OVERLAP ' + $rects[$i].Name + ' <-> ' + $rects[$j].Name) }
                }
            }
            $bb = $lv.Bottom
            $lines.Add('LIST bottom=' + $bb + '  panel top=' + $pnl.Top + '  gap=' + ($pnl.Top - $bb))
            $lines.Add('LB label L=' + $lb.Left + ' R=' + $lb.Right + '  first-btn L=' + $ok.Left)
            $shot = ''
            try {
                $bmp = New-Object System.Drawing.Bitmap($cw, $ch)
                $g = [System.Drawing.Graphics]::FromImage($bmp)
                $g.CopyFromScreen($dlg.PointToScreen([System.Drawing.Point]::Empty), [System.Drawing.Point]::Empty, (New-Object System.Drawing.Size($cw, $ch)))
                $g.Dispose()
                $shot = Join-Path $env:TEMP 'qwen_picker_shot.png'
                if (Test-Path -LiteralPath $shot) { Remove-Item -LiteralPath $shot -Force }
                $bmp.Save($shot, [System.Drawing.Imaging.ImageFormat]::Png)
                $bmp.Dispose()
            } catch { $lines.Add('  截图失败：' + $_.Exception.Message) }
            $lines.Add('SHOT ' + $shot)
            try { [System.IO.File]::WriteAllLines((Join-Path $env:TEMP 'qwen_picker_report.txt'), $lines, (New-Object System.Text.UTF8Encoding($true))) } catch { }
            $dlg.Close()
        })
        [void] $dlg.ShowDialog($form)
        $dlg.Dispose()
        $form.Close()
        return
    }

    [void] $dlg.ShowDialog($form)
    $choice = $SCRIPT:pickChoice
    $SCRIPT:pickChoice = $null
    $dlg.Dispose()
    if ($null -eq $choice) { return }
    $rr = Get-RepoByKey -Key $Key
    if (-not $rr) { return }
    $rr.PinnedAsset = [string]$choice
    try { Write-ReposFile | Out-Null } catch { Set-Status ('已设置，但写入配置文件失败：' + $_.Exception.Message) 'err'; return }
    Update-RowFromCache -Key $Key
    if ([string]$choice) { Set-Status ($Key + ' 已记住下载文件：' + $choice + '（检查更新后仍按此文件下载）') 'ok' }
    else { Set-Status ($Key + ' 已取消记住的文件，恢复使用推荐文件。') 'warn' }
}

# 备注：随仓库记录一起保存到本地文件，检查更新只会刷新版本信息，不会覆盖备注
function Show-NoteEditor {
    param([string]$Key)
    if ([string]::IsNullOrWhiteSpace($Key)) { Set-Status '请先在列表中选择一个仓库。' 'warn'; return }
    $r = Get-RepoByKey -Key $Key
    if (-not $r) { return }
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = '编辑备注 · ' + $Key
    $dlg.ClientSize = New-Object System.Drawing.Size(560, 220)
    $dlg.StartPosition = 'CenterParent'
    try { $dlg.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9.5) } catch { }
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = '备注会显示在列表的「备注」列，保存后重启软件、检查更新都不会丢失。'
    $lbl.SetBounds(14, 12, 532, 36)
    $tb = New-Object System.Windows.Forms.TextBox
    $tb.Multiline = $true
    $tb.ScrollBars = 'Vertical'
    $tb.SetBounds(14, 52, 532, 110)
    $tb.Anchor = 'Top, Bottom, Left, Right'
    $tb.Text = [string]$r.Note
    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = '保存备注'
    $ok.SetBounds(360, 174, 90, 32)
    $ok.Anchor = 'Bottom, Right'
    $ok.BackColor = [System.Drawing.Color]::FromArgb(9, 105, 218); $ok.ForeColor = 'White'; $ok.FlatStyle = 'Flat'
    $cancel = New-Object System.Windows.Forms.Button
    $cancel.Text = '取消'
    $cancel.SetBounds(456, 174, 90, 32)
    $cancel.Anchor = 'Bottom, Right'
    $cancel.DialogResult = 'Cancel'
    [void] $dlg.Controls.AddRange(@($lbl, $tb, $ok, $cancel))
    $ok.Add_Click({ $SCRIPT:noteResult = [string]$tb.Text; $dlg.Close() })
    $SCRIPT:noteResult = $null
    [void] $dlg.ShowDialog($form)
    $val = $SCRIPT:noteResult
    $SCRIPT:noteResult = $null
    $dlg.Dispose()
    if ($null -eq $val) { return }
    $rr = Get-RepoByKey -Key $Key
    if (-not $rr) { return }
    $rr.Note = ([string]$val).Trim()
    try { Write-ReposFile | Out-Null } catch { Set-Status ('备注已设置，但写入配置文件失败：' + $_.Exception.Message) 'err'; return }
    Update-RowFromCache -Key $Key
    if ([string]$rr.Note) { Set-Status ($Key + ' 备注已保存：' + [string]$rr.Note) 'ok' }
    else { Set-Status ($Key + ' 备注已清空。') 'warn' }
}

function Show-ReleaseNote {
    param([string]$Key)
    if ([string]::IsNullOrWhiteSpace($Key)) { Set-Status '请先在列表中选择一个仓库。' 'warn'; return }
    $c = $SCRIPT:cache[$Key]
    if (-not $c -or -not $c.Ok) {
        Set-Status ('正在获取 ' + $Key + ' 的 Release 说明 …')
        $SCRIPT:pendingNote[$Key] = $true
        Start-Query -Key $Key -Silent
        return
    }
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = $Key + ' · ' + [string]$c.Tag + ' 版本说明'
    $dlg.ClientSize = New-Object System.Drawing.Size(820, 560)
    $dlg.StartPosition = 'CenterParent'
    try { $dlg.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9.5) } catch { }
    $tb = New-Object System.Windows.Forms.TextBox
    $tb.Multiline = $true; $tb.ReadOnly = $true; $tb.ScrollBars = 'Vertical'; $tb.WordWrap = $true
    $tb.SetBounds(12, 12, 796, 490)
    $tb.Anchor = 'Top, Bottom, Left, Right'
    $head = ('仓库：' + $Key + "`r`n版本：" + [string]$c.Tag + "`r`n标题：" + [string]$c.Title + "`r`n发布：" + [string]$c.Published + "`r`n地址：" + [string]$c.Html + "`r`n`r`n---- 说明 ----`r`n")
    $tb.Text = $head + [string]$c.Body
    $btnClose = New-Object System.Windows.Forms.Button
    $btnClose.Text = '关闭'
    $btnClose.SetBounds(718, 512, 90, 32)
    $btnClose.Anchor = 'Bottom, Right'
    $btnClose.DialogResult = 'OK'
    [void] $dlg.Controls.AddRange(@($tb, $btnClose))
    [void] $dlg.ShowDialog($form)
    $dlg.Dispose()
}

function Apply-Result {
    param($m)
    if ($null -eq $m) { return }
    switch ([string]$m.Type) {
        'json' {
            if (-not $m.Ok) {
                Set-Status ('读取 JSON 失败：' + [string]$m.Err) 'err'
                [System.Windows.Forms.MessageBox]::Show('无法读取该 JSON 网址：' + "`n" + [string]$m.Err, $APP_TITLE, 'OK', 'Error') | Out-Null
                return
            }
            Add-FromJsonList -Url ([string]$m.Url) -List (@($m.Repos))
            return
        }
        'query' {
            $key = [string]$m.Key
            if ([int]$m.Remaining -ge 0) { $SCRIPT:rate = [int]$m.Remaining; $lblRate.Text = '接口剩余配额：' + $SCRIPT:rate + ' 次/小时' }
            $r = Get-RepoByKey -Key $key
            if (-not $r) { return }
            if (-not $m.Ok) {
                $SCRIPT:cache[$key] = @{ Ok = $false; Err = [string]$m.Err; Assets = @() }
                Update-RowFromCache -Key $key -StateText '查询失败'
                Set-Status ($key + ' 查询失败：' + [string]$m.Err) 'err'
                if ($SCRIPT:pendingDownload.ContainsKey($key)) { $SCRIPT:pendingDownload.Remove($key) }
                if ($SCRIPT:pendingNote.ContainsKey($key)) { $SCRIPT:pendingNote.Remove($key) }
                return
            }
            $assets = @($m.Assets)
            $best = Select-LatestAsset -Assets $assets -Owner $r.Owner -Repo $r.Repo -Tag ([string]$m.Tag)
            if (-not $best -and $assets.Count -gt 0) { $best = [pscustomobject]@{ Name = [string]$assets[0].Name; Url = [string]$assets[0].Url; Size = [long]$assets[0].Size } }
            $SCRIPT:cache[$key] = @{
                Ok = $true; Tag = [string]$m.Tag; Title = [string]$m.Title; Published = [string]$m.Published
                Html = [string]$m.Html; PreRelease = [bool]$m.PreRelease; Assets = $assets; Body = [string]$m.Body; Best = $best
            }
            Update-RowFromCache -Key $key
            if ($SCRIPT:pendingNote.ContainsKey($key)) {
                $SCRIPT:pendingNote.Remove($key)
                Show-ReleaseNote -Key $key
                return
            }
            # 队列中等待的仓库用最新结果刷新目标文件
            for ($qi = 0; $qi -lt $SCRIPT:q.Count; $qi++) {
                if ([string]$SCRIPT:q[$qi].Key -eq $key) { $SCRIPT:q[$qi].Asset = (Get-EffectiveAsset -Key $key) }
            }
            if ([string]$SCRIPT:pendingPick -eq $key) {
                $SCRIPT:pendingPick = ''
                Show-AssetPicker -Key $key
                return
            }
            if ($SCRIPT:pendingDownload.ContainsKey($key)) {
                $SCRIPT:pendingDownload.Remove($key)
                $eff = Get-EffectiveAsset -Key $key
                if ($eff) { Begin-Download -Key $key -Asset $eff }
                else { Update-RowFromCache -Key $key -StateText '无可用文件'; Set-Status ($key + ' 的最新版本没有可下载文件') 'warn'; Try-Start-Next }
                return
            }
            $fname = '源码压缩包'
            $eff2 = Get-EffectiveAsset -Key $key
            if ($eff2) { $fname = [string]$eff2.Name }
            Set-Status ($key + '  最新版本 ' + [string]$m.Tag + '，下载文件：' + $fname + '。（双击该行即可下载）') 'ok'
        }
        'prog' {
            $tk = Get-ActById -Id ([string]$m.Id)
            if (-not $tk) { return }
            if ($tk.Paused) { return }
            $b = [long]$m.Bytes; $tot = [long]$m.Total
            $tk.Bytes = $b
            $tk.Last = (Get-Date)
            try { if ($m.Via) { $tk.Via = [string]$m.Via } } catch { }
            $viaTag = ''
            try { if ($tk.Via) { $viaTag = '·' + $tk.Via } } catch { }
            # 进度条跟随最新有进度的那个任务
            $SCRIPT:dlId = [string]$tk.Id
            if ($tot -gt 0) {
                $p = [int][Math]::Min(100, [Math]::Max(0, ($b / $tot) * 100))
                try { $bar.Value = $p } catch { }
                $sec = ((Get-Date) - $tk.Start).TotalSeconds
                if ($sec -lt 0.2) { $sec = 0.2 }
                $sp = $b / $sec / 1MB
                Set-Status (('下载中 ' + $tk.File + '  ' + (Get-SizeText $b) + ' / ' + (Get-SizeText $tot) + '（' + $p + '%，' + ('{0:N2}' -f $sp) + ' MB/s ' + $viaTag + '）') + (Act-Summary))
                Update-RowFromCache -Key ([string]$tk.Key) -StateText ('下载中 ' + $p + '%')
            } else {
                Set-Status (('下载中 ' + $tk.File + '  已接收 ' + (Get-SizeText $b)) + (Act-Summary))
                Update-RowFromCache -Key ([string]$tk.Key) -StateText '下载中'
            }
        }
        'dl-done' {
            $tk = Get-ActById -Id ([string]$m.Id)
            if (-not $tk) { return }
            $path = [string]$m.Path
            $size = Get-SizeText ([long]$m.Bytes)
            $key = [string]$tk.Key
            $open = $tk.OpenAfter
            Remove-ActTask -Id ([string]$tk.Id)
            try { $bar.Value = 100 } catch { }
            Update-RowFromCache -Key $key -StateText '已完成'
            $remain = $SCRIPT:q.Count
            $still = $SCRIPT:act.Count
            Set-Status (('下载完成：' + $path + '（' + $size + '）') + (Act-Summary)) 'ok'
            # 并发时等这一批全部下完再打开文件夹，避免一次弹出多个窗口
            if ($open -and $still -eq 0) {
                try { Start-Process explorer.exe -ArgumentList ('/select,"' + $path + '"') } catch { try { Start-Process (Get-DlRoot) } catch { } }
            }
            Try-Start-Next
        }
        'paused' {
            $tk = Get-ActById -Id ([string]$m.Id)
            if (-not $tk) { return }
            $tk.Paused = $true
            try { if ($m.Via) { $tk.Via = [string]$m.Via } } catch { }
            Update-DlButtons
            Update-RowFromCache -Key ([string]$tk.Key) -StateText '已暂停'
            Set-Status (('已暂停：' + $tk.File + '  ' + (Get-SizeText ([long]$m.Bytes)) + ' / ' + (Get-SizeText ([long]$m.Total)) + '（点「继续」从断点接着下载）') + (Act-Summary)) 'warn'
        }
        'cancelled' {
            $tk = Get-ActById -Id ([string]$m.Id)
            if (-not $tk) { return }
            $key = [string]$tk.Key
            Remove-ActTask -Id ([string]$tk.Id)
            Update-RowFromCache -Key $key -StateText '已终止'
            Set-Status (('已终止：' + $key + ' 的下载（未完成的部分文件已清理）') + (Act-Summary)) 'warn'
            Try-Start-Next
        }
        'err' {
            $key = [string]$m.Key
            $tk = Get-ActById -Id ([string]$m.Id)
            if ($tk) {
                $key2 = [string]$tk.Key
                Remove-ActTask -Id ([string]$tk.Id)
                Update-RowFromCache -Key $key2 -StateText '下载失败'
                Set-Status (('下载失败（' + $key2 + '）：' + [string]$m.Err + '。稍后点击「检查更新」或重新下载即可自动重试。') + (Act-Summary)) 'err'
                Try-Start-Next
            } else {
                Set-Status ('下载失败：' + [string]$m.Err) 'err'
            }
        }
    }
}

$SCRIPT:pendingNote = @{}
$SCRIPT:pendingPick = ''

function Pump-Queue {
    $item = $null
    $guard = 0
    while ($SCRIPT:QUEUE.TryDequeue([ref]$item)) {
        Apply-Result -m $item
        $guard++
        if ($guard -gt 400) { break }
    }
    # 点了终止但后台任务 5 秒内没响应，只强制结束那一个任务，不影响其他任务
    try {
        foreach ($id in Get-ActIdList) {
            $t = $SCRIPT:act[$id]
            if (-not $t -or -not $t.StopAt) { continue }
            if (((Get-Date) - $t.StopAt).TotalSeconds -le 5) { continue }
            foreach ($j in $SCRIPT:JOBS.ToArray()) {
                if ($j.Name -eq 'download' -and [string]$j.Id -eq [string]$id) {
                    try { $j.Instance.Stop() } catch { }
                    try { $j.Instance.Dispose() } catch { }
                    try { [void]$SCRIPT:JOBS.Remove($j) } catch { }
                }
            }
            $k = [string]$t.Key
            Remove-ActTask -Id ([string]$id)
            Update-RowFromCache -Key $k -StateText '已终止'
            Set-Status (('已终止：' + $k + ' 的下载（未完成的部分文件已清理）') + (Act-Summary)) 'warn'
        }
    } catch { }
    $alive = New-Object System.Collections.Generic.List[object]
    foreach ($j in $SCRIPT:JOBS.ToArray()) {
        $done = $false
        try { $done = $j.Handle.IsCompleted } catch { $done = $true }
        if ($done) {
            try { $j.Instance.EndInvoke($j.Handle) | Out-Null } catch { }
            try { $j.Instance.Dispose() } catch { }
            continue
        }
        if ($j.Name -eq 'download') {
            # 该任务只要还有字节进来就不算卡死；已暂停或正在终止也不算卡死；连续 6 分钟无进度才判超时
            $t = Get-ActById -Id ([string]$j.Id)
            $skipTimeout = $false
            $stamp = $j.Last
            if ($t) {
                if ($t.Paused -or $t.StopAt) { $skipTimeout = $true }
                if ($t.Last) { $stamp = $t.Last }
            }
            $idleSec = 99999
            try { if ($stamp) { $idleSec = ((Get-Date) - $stamp).TotalSeconds } } catch { }
            if ((-not $skipTimeout) -and $idleSec -gt 360) {
                try { $j.Instance.Stop() } catch { }
                try { $j.Instance.Dispose() } catch { }
                if ($t) {
                    $k = [string]$t.Key
                    $fn = [string]$t.File
                    Remove-ActTask -Id ([string]$t.Id)
                    Update-RowFromCache -Key $k -StateText '下载超时'
                    Set-Status (('下载长时间没有进展，已中断：' + $fn) + (Act-Summary)) 'err'
                }
            } else { $alive.Add($j) }
        } elseif (((Get-Date) - $j.Start).TotalSeconds -gt 240) {
            try { $j.Instance.Stop() } catch { }
            try { $j.Instance.Dispose() } catch { }
        } else { $alive.Add($j) }
    }
    $SCRIPT:JOBS.Clear()
    foreach ($a in $alive) { $SCRIPT:JOBS.Add($a) }
    # 活动任务数没到上限且有排队项就继续启动（等待查询结果的项会自行挂起）
    if ($SCRIPT:act.Count -lt (Get-JobLimit) -and $SCRIPT:q.Count -gt 0) { Try-Start-Next }
}

# ------------------------- 事件绑定 -------------------------
$btnAdd.Add_Click({ Add-Repo })
$txtRepo.Add_KeyDown({
    param($s, $e)
    if ($e.KeyCode -eq 'Enter') { Add-Repo; $e.Handled = $true }
})
$btnDel.Add_Click({
    $keys = Get-SelectedKeys
    if ($keys.Count -eq 0) { Remove-Repo -Key ''; return }
    Remove-RepoMany -Keys $keys
})
$btnDownload.Add_Click({ $SCRIPT:armed = ''; Queue-Download -AllSelected })
$btnPick.Add_Click({ Show-AssetPicker -Key (Get-SelectedKey) })
$btnNote.Add_Click({ Show-ReleaseNote -Key (Get-SelectedKey) })
$btnRemark.Add_Click({ Show-NoteEditor -Key (Get-SelectedKey) })
$btnClear.Add_Click({ $txtRepo.Clear(); $txtRepo.Focus(); Set-Status '输入框已清空。' })
$btnPause.Add_Click({ Pause-Download })
$btnResume.Add_Click({ Resume-Download })
$btnStop.Add_Click({ Stop-Download })
$btnSelAll.Add_Click({
    # 已全选中时再点一次等于取消全选，省掉单独的清空按钮
    $all = @($list.Items)
    $cnt = 0
    foreach ($it in $all) { if ($it.Checked) { $cnt++ } }
    if ($all.Count -gt 0 -and $cnt -eq $all.Count) { Clear-Checked } else { Set-CheckedAll }
})
$btnSelInv.Add_Click({ Set-CheckedAll -Invert })
$btnDlRoot.Add_Click({
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = '选择保存目录（下载的文件会放到该目录下的仓库子文件夹里）'
    try { $dlg.SelectedPath = Get-DlRoot } catch { }
    $res = $dlg.ShowDialog($form)
    if ($res -eq 'OK') {
        $p = [string]$dlg.SelectedPath
        if ($p) {
            try { if (-not (Test-Path -LiteralPath $p)) { New-Item -ItemType Directory -Path $p -Force | Out-Null } } catch { }
            if (-not (Test-Path -LiteralPath $p)) {
                [System.Windows.Forms.MessageBox]::Show('无法使用该目录：' + "`n" + $p + "`n" + '请换一个位置（不要选系统目录）。', $APP_TITLE, 'OK', 'Warning') | Out-Null
                $dlg.Dispose(); return
            }
            $SCRIPT:PREFS.dlRoot = $p
            Write-Prefs -P $SCRIPT:PREFS | Out-Null
            Refresh-RootLabels
            Set-Status ('保存目录已改为：' + $p + '（已保存，重启后仍然使用）') 'ok'
        }
    }
    $dlg.Dispose()
})
$cmbJobs.Add_SelectedIndexChanged({
    $SCRIPT:PREFS.jobs = Get-JobLimit
    Write-Prefs -P $SCRIPT:PREFS | Out-Null
    Set-Status ('同时下载数量已设为 ' + $cmbJobs.Text + ' 个。') 'ok'
    if ($SCRIPT:q.Count -gt 0) { Try-Start-Next }
})
# 地址输入框的中文右键菜单
$tc1.Add_Click({ try { $txtRepo.Cut() } catch { } })
$tc2.Add_Click({ try { $txtRepo.Copy() } catch { } })
$tc3.Add_Click({ try { $txtRepo.Paste() } catch { } })
$tc4.Add_Click({ try { $txtRepo.SelectAll() } catch { } })
$tc5.Add_Click({ $txtRepo.Clear(); $txtRepo.Focus() })
$btnOpen.Add_Click({
    $root = Get-DlRoot
    if (-not (Test-Path -LiteralPath $root)) { New-Item -ItemType Directory -Path $root -Force | Out-Null }
    try { Start-Process $root } catch { Set-Status ('无法打开目录：' + $_.Exception.Message) 'err' }
})
$btnRefreshAll.Add_Click({
    if ($SCRIPT:repos.Count -eq 0) { Set-Status '列表为空，请先添加仓库。' 'warn'; return }
    $n = 0
    foreach ($r in $SCRIPT:repos) { Start-Query -Key $r.FullName -Silent; $n++ }
    Set-Status ('已提交 ' + $n + ' 个仓库的版本检查请求（备注与记住的下载文件都会保留）…')
})
$list.Add_SelectedIndexChanged({
    $SCRIPT:armed = ''
    $keys = Get-SelectedKeys
    foreach ($k in $keys) { if (-not $SCRIPT:cache[$k]) { Start-Query -Key $k -Silent } }
})

# 右键：先让被点行进入选中状态（已在选区则保持多选），再执行菜单动作
$list.Add_MouseUp({
    param($s, $e)
    if ($e.Button -ne 'Right') { return }
    $hit = $list.GetItemAt($e.X, $e.Y)
    if (-not $hit) { return }
    $on = $false
    try { $on = [bool]$hit.Selected } catch { }
    if (-not $on) {
        $list.SelectedItems.Clear()
        $hit.Selected = $true
    }
})

$list.Add_DoubleClick({
    $SCRIPT:dragFrom = $null
    Queue-Download -AllSelected
})

# 拖动排序：按住左键在某一行上拖动即开始，松手时放到目标行位置
$SCRIPT:dragFrom = $null
$list.Add_MouseDown({
    param($s, $e)
    if ($e.Button -ne 'Left') { return }
    $hit = $list.GetItemAt($e.X, $e.Y)
    if ($hit) { $SCRIPT:dragFrom = [string]$hit.Tag } else { $SCRIPT:dragFrom = $null }
})
$list.Add_MouseMove({
    param($s, $e)
    if ($e.Button -ne 'Left') { return }
    if (-not $SCRIPT:dragFrom) { return }
    try { $list.DoDragDrop($SCRIPT:dragFrom, [System.Windows.Forms.DragDropEffects]::Move) } catch { }
    $SCRIPT:dragFrom = $null
})
$list.Add_DragEnter({
    param($s, $e)
    if ($e.Data.GetDataPresent([string]'System.String')) { $e.Effect = [System.Windows.Forms.DragDropEffects]::Move } else { $e.Effect = [System.Windows.Forms.DragDropEffects]::None }
})
$list.Add_DragDrop({
    param($s, $e)
    try {
        $from = [string]$e.Data.GetData([string]'System.String')
        $hit = $list.GetItemAt($e.X, $e.Y)
        if (-not $from -or -not $hit) { return }
        Move-RepoOrder -FromKey $from -ToKey ([string]$hit.Tag)
    } catch { }
})

$m1.Add_Click({ $SCRIPT:armed = ''; Queue-Download -AllSelected })
$m2.Add_Click({ Show-AssetPicker -Key (Get-SelectedKey) })
$m3.Add_Click({
    $keys = Get-SelectedKeys
    if ($keys.Count -eq 0) { Set-Status '请先在列表中选择一个仓库。' 'warn'; return }
    foreach ($k in $keys) {
        $rr = Get-RepoByKey -Key $k
        if ($rr -and [string]$rr.PinnedAsset) { $rr.PinnedAsset = '' }
    }
    try { Write-ReposFile | Out-Null } catch { }
    foreach ($k in $keys) { Update-RowFromCache -Key $k }
    Set-Status ('已取消记住的文件，恢复使用推荐文件（共 ' + $keys.Count + ' 个仓库）。') 'warn'
})
$m4.Add_Click({ Show-NoteEditor -Key (Get-SelectedKey) })
$m5.Add_Click({ Show-ReleaseNote -Key (Get-SelectedKey) })
$m6.Add_Click({
    $k = Get-SelectedKey
    if ($k) { try { Start-Process ('https://github.com/' + $k) } catch { Set-Status ('无法打开浏览器：' + $_.Exception.Message) 'err' } }
})
$mvUp.Add_Click({ Shift-RepoOrder -Key (Get-SelectedKey) -Delta (-1) })
$mvDn.Add_Click({ Shift-RepoOrder -Key (Get-SelectedKey) -Delta 1 })
$m7.Add_Click({
    $keys = Get-SelectedKeys
    if ($keys.Count -eq 0) { Remove-Repo -Key ''; return }
    Remove-RepoMany -Keys $keys
})

$timer.Add_Tick({
    # 兜底：轮询逻辑若出错，只静默记录一次，绝不弹框（否则会因定时器反复触发而关不掉）
    try {
        Pump-Queue
    } catch {
        $timer.Stop()
        try {
            $line = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + '  ' + $_.Exception.GetType().FullName + '  ' + $_.Exception.Message + '  @L' + $_.InvocationInfo.ScriptLineNumber
            [System.IO.File]::AppendAllText($SCRIPT:ERRLOG, $line + "`r`n", [System.Text.Encoding]::UTF8)
        } catch { }
        Set-Status ('后台处理出现异常，已暂停自动刷新：' + $_.Exception.Message) 'err'
    }
})

$form.Add_Shown({
    if ($SCRIPT:repos.Count -eq 0) { return }
    $first = $SCRIPT:repos[0].FullName
    foreach ($r in $SCRIPT:repos) {
        if (-not $SCRIPT:cache[$r.FullName]) { Start-Query -Key $r.FullName -Silent }
    }
})

function Refresh-RootLabels {
    try {
        $root = Get-DlRoot
        $lblSub.Text = '添加仓库地址；保存到：' + $root
        $lblHint.Text = '当前保存目录：' + $root
        try { $tt.SetToolTip($lblHint, $root) } catch { }
        try { $tt.SetToolTip($lblSub, $root) } catch { }
    } catch { }
}

$form.Add_FormClosing({
    param($s, $e)
    $timer.Stop()
    if ((Get-ActCount) -gt 0) {
        $ans = [System.Windows.Forms.MessageBox]::Show('有 ' + (Get-ActCount) + ' 个下载任务正在进行，确定要退出吗？' + "`n" + '（已暂停的任务，已下载部分已保留在保存目录中）', $APP_TITLE, 'YesNo', 'Warning')
        if ($ans -ne 'Yes') { $e.Cancel = $true; $timer.Start(); return }
    }
    try { Write-ReposFile | Out-Null } catch { }
    Stop-AllJobs
    try { if ($SCRIPT:Mutex) { $SCRIPT:Mutex.ReleaseMutex(); $SCRIPT:Mutex.Dispose(); $SCRIPT:Mutex = $null } } catch { }
})

# ------------------------- 启动 -------------------------
if (-not (Test-Path -LiteralPath $DATA_DIR)) { New-Item -ItemType Directory -Path $DATA_DIR -Force | Out-Null }
if (-not (Test-Path -LiteralPath $DL_ROOT)) { New-Item -ItemType Directory -Path $DL_ROOT -Force | Out-Null }

$loaded = @(Read-ReposFile)
foreach ($x in $loaded) {
    # 兼容旧数据：缺备注或记住文件字段时补空值
    $note = ''
    try { $note = [string]$x.Note } catch { $note = '' }
    $pin = ''
    try { $pin = [string]$x.PinnedAsset } catch { $pin = '' }
    $SCRIPT:repos.Add([pscustomobject]@{ FullName = $x.FullName; Owner = $x.Owner; Repo = $x.Repo; Added = [string]$x.Added; Note = $note; PinnedAsset = $pin })
}
$seeded = $false
try { $cmbJobs.SelectedIndex = ([int]$SCRIPT:PREFS.jobs - 1) } catch { try { $cmbJobs.SelectedIndex = 0 } catch { } }
Refresh-RootLabels
Set-DlControls -Running $false -Paused $false

Rebuild-List
$timer.Start()
if ($seeded) { Set-Status ('首次运行已预置 ' + $SCRIPT:repos.Count + ' 个示例仓库（可自行删除）。点击仓库行两次即可下载最新版。') } else { Set-Status ('已载入 ' + $SCRIPT:repos.Count + ' 个仓库（列表保存在 ' + $DATA_FILE + '）。') }
# ------------------------- 无窗口自检（不显示任何界面，用于定位启动错误） -------------------------
if ($Headless) {
    $ErrorActionPreference = 'Stop'
    $log = New-Object System.Collections.Generic.List[string]
    try {
        $log.Add('step: Rebuild-List')
        Rebuild-List
        $log.Add('  items=' + $list.Items.Count + '  first.SubItems=' + $list.Items[0].SubItems.Count)

        $log.Add('step: 逐个刷新行内容')
        foreach ($r in $SCRIPT:repos) { Update-RowFromCache -Key $r.FullName -StateText '未查询' }
        $log.Add('  OK')

        $log.Add('step: 启动全部查询任务')
        foreach ($r in $SCRIPT:repos) { Start-Query -Key $r.FullName -Silent }
        $log.Add('  jobs=' + $SCRIPT:JOBS.Count)

        $log.Add('step: 轮询结果并渲染（最多 40 秒）')
        $dl = (Get-Date).AddSeconds(40)
        $applied = 0
        while ((Get-Date) -lt $dl -and $applied -lt $SCRIPT:repos.Count) {
            Pump-Queue
            $ready = 0
            foreach ($r in $SCRIPT:repos) { if ($SCRIPT:cache[$r.FullName]) { $ready++ } }
            if ($ready -ge $SCRIPT:repos.Count -and $SCRIPT:JOBS.Count -eq 0) { $applied = $ready; break }
            $alive = 0
            foreach ($j in $SCRIPT:JOBS) { try { if (-not $j.Handle.IsCompleted) { $alive++ } } catch { } }
            if ($alive -eq 0 -and $ready -gt 0) { $applied = $ready; break }
            Start-Sleep -Milliseconds 200
        }
        $log.Add('  已渲染 ' + $applied + ' 个仓库；行数据示例：')
        foreach ($r in $SCRIPT:repos) {
            $c = $SCRIPT:cache[$r.FullName]
            $tag = if ($c) { [string]$c.Tag } else { '无' }
            $best = if ($c -and $c.Best) { [string]$c.Best.Name } else { '无' }
            $log.Add('    ' + $r.FullName + '  备注列=[' + $list.Items[$SCRIPT:repos.IndexOf($r)].SubItems[1].Text + ']  版本列=' + $list.Items[$SCRIPT:repos.IndexOf($r)].SubItems[2].Text + '  文件列=' + $list.Items[$SCRIPT:repos.IndexOf($r)].SubItems[4].Text + '  状态=' + $list.Items[$SCRIPT:repos.IndexOf($r)].SubItems[6].Text + '  tag=' + $tag + '  best=' + $best)
        }

        $log.Add('step: 校验下载目标解析')
        $any = $null
        foreach ($r in $SCRIPT:repos) { if ($SCRIPT:cache[$r.FullName] -and $SCRIPT:cache[$r.FullName].Best) { $any = $SCRIPT:cache[$r.FullName].Best; break } }
        if ($any) {
            $log.Add('  选中资产=' + [string]$any.Name + '  URL长度=' + ([string]$any.Url).Length)
            if ([string]::IsNullOrWhiteSpace([string]$any.Url)) { throw ([Exception]::new('资产下载链接为空')) }
        } else {
            $log.Add('  警告：没有任何仓库解析出可下载资产')
        }

        Write-Host ('HEADLESS OK')
        foreach ($l in $log) { Write-Host $l }
        try { $form.Dispose() } catch { }
        Stop-AllJobs
        exit 0
    } catch {
        Write-Host 'HEADLESS FAIL'
        foreach ($l in $log) { Write-Host $l }
        Write-Host ('EXCEPTION: ' + $_.Exception.GetType().FullName)
        Write-Host ('MESSAGE  : ' + $_.Exception.Message)
        Write-Host ('AT LINE  : ' + $_.InvocationInfo.ScriptLineNumber + '  [' + $_.InvocationInfo.Line.Trim() + ']')
        if ($_.ScriptStackTrace) { Write-Host ('STACK    : ' + $_.ScriptStackTrace) }
        try { $form.Dispose() } catch { }
        exit 9
    }
}

# ------------------------- 选择框布局自检入口（-TestPicker 仓库名）-------------------------
# 确保仓库在列表中并挂起选择动作：查询完成后会自动打开选择框，
# 框内的自检探针会量按钮位置、截图并写入临时报告后自动退出。
if ($TestPicker) {
    $ErrorActionPreference = 'Stop'
    try { Remove-Item -LiteralPath (Join-Path $env:TEMP 'qwen_picker_report.txt') -Force -ErrorAction SilentlyContinue } catch { }
    try { Remove-Item -LiteralPath (Join-Path $env:TEMP 'qwen_picker_shot.png') -Force -ErrorAction SilentlyContinue } catch { }
    if (-not (Get-RepoByKey -Key $TestPicker)) {
        $idp = ConvertTo-RepoIdentity -Text $TestPicker
        if ($idp) {
            $SCRIPT:repos.Add([pscustomobject]@{ FullName = $idp.FullName; Owner = $idp.Owner; Repo = $idp.Repo; Added = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'); Note = ''; PinnedAsset = '' })
            Rebuild-List
        }
    }
    $SCRIPT:pendingPick = $TestPicker
}

# ------------------------- 下载落点自检（-TestDest 仓库名）-------------------------
# 目的：验证下载文件直接落在“保存目录”下，不再为每个仓库单独建子文件夹。
if ($TestDest) {
    $ErrorActionPreference = 'Stop'
    $tmp = Join-Path $env:TEMP 'qwen_dest_test'
    try { if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Recurse -Force } } catch { }
    New-Item -ItemType Directory -Path $tmp -Force | Out-Null
    $oldRoot = ''
    try { $oldRoot = [string]$SCRIPT:PREFS.dlRoot } catch { $oldRoot = '' }
    $SCRIPT:PREFS.dlRoot = $tmp
    Write-Prefs -P $SCRIPT:PREFS | Out-Null
    $key = $TestDest
    if (-not (Get-RepoByKey -Key $key)) {
        $id = ConvertTo-RepoIdentity -Text $key
        if ($id) { $SCRIPT:repos.Add([pscustomobject]@{ FullName = $id.FullName; Owner = $id.Owner; Repo = $id.Repo; Added = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'); Note = ''; PinnedAsset = '' }) }
    }
    Rebuild-List
    Start-Query -Key $key -Silent
    $deadline = (Get-Date).AddSeconds(60)
    while ((Get-Date) -lt $deadline) {
        Pump-Queue
        if ($SCRIPT:cache[$key] -and $SCRIPT:cache[$key].Ok) { break }
        Start-Sleep -Milliseconds 200
    }
    $c = $SCRIPT:cache[$key]
    if (-not $c -or -not $c.Ok) { Write-Host 'DEST FAIL 查询未成功'; try { $form.Dispose() } catch { }; exit 8 }
    $asset = $c.Best
    if ($c.Assets.Count -gt 0) { foreach ($a in @($c.Assets)) { if ([string]$a.Name -eq [string]$c.Best.Name) { $asset = $a; break } } }
    Write-Host ('DEST 保存目录 = ' + (Get-DlRoot))
    Write-Host ('DEST 目标文件 = ' + [string]$asset.Name)
    Download-For -Key $key -Asset $asset
    $deadline2 = (Get-Date).AddSeconds(180)
    $done = $false
    while ((Get-Date) -lt $deadline2) {
        Pump-Queue
        $subs = @(Get-ChildItem -LiteralPath $tmp -Directory -ErrorAction SilentlyContinue)
        $files = @(Get-ChildItem -LiteralPath $tmp -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -notlike '*.part' })
        if ($files.Count -gt 0 -and $SCRIPT:act.Count -eq 0 -and $SCRIPT:JOBS.Count -eq 0) { $done = $true; break }
        Start-Sleep -Milliseconds 300
    }
    $files = @(Get-ChildItem -LiteralPath $tmp -File -ErrorAction SilentlyContinue)
    $subs = @(Get-ChildItem -LiteralPath $tmp -Directory -ErrorAction SilentlyContinue)
    Write-Host ('DEST 完成 = ' + $done)
    Write-Host ('DEST 保存目录内文件数 = ' + $files.Count)
    foreach ($f in $files) { Write-Host ('  FILE ' + $f.Name + '  ' + $f.Length + ' 字节') }
    Write-Host ('DEST 保存目录内子文件夹数 = ' + $subs.Count + '（应为 0）')
    foreach ($d in $subs) { Write-Host ('  SUBDIR ' + $d.Name) }
    $SCRIPT:PREFS.dlRoot = $oldRoot
    Write-Prefs -P $SCRIPT:PREFS | Out-Null
    Write-Host ('DEST 已恢复原保存目录 = ' + $oldRoot)
    try { if ($done -and $files.Count -gt 0 -and $subs.Count -eq 0) { Write-Host 'DEST OK'; try { $form.Dispose() } catch { }; Stop-AllJobs; exit 0 } } catch { }
    Write-Host 'DEST FAIL 落点不符合要求'
    try { $form.Dispose() } catch { }; Stop-AllJobs; exit 7
}

# ------------------------- 全局异常兜底：任何界面线程异常只记录，不再弹出无法关闭的对话框 -------------------------
function Write-ErrLog {
    param($Ex)
    try {
        if (-not (Test-Path -LiteralPath $DATA_DIR)) { New-Item -ItemType Directory -Path $DATA_DIR -Force | Out-Null }
        $sb = New-Object System.Text.StringBuilder
        [void] $sb.AppendLine((Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + '  ' + $Ex.GetType().FullName)
        [void] $sb.AppendLine('  MESSAGE : ' + $Ex.Message)
        try { [void] $sb.AppendLine('  INNER   : ' + $Ex.InnerException.GetType().FullName + ' ' + $Ex.InnerException.Message) } catch { }
        try { [void] $sb.AppendLine('  STACK   : ' + $Ex.StackTrace) } catch { }
        [System.IO.File]::AppendAllText($SCRIPT:ERRLOG, $sb.ToString() + "`r`n", [System.Text.Encoding]::UTF8)
    } catch { }
}
try {
    [System.Windows.Forms.Application]::SetUnhandledExceptionMode([System.Windows.Forms.UnhandledExceptionMode]::CatchException)
} catch { }
[System.Windows.Forms.Application]::add_ThreadException({
    param($s, $e)
    Write-ErrLog $e.Exception
    try { Set-Status ('出现一个已记录的异常（详情见错误日志），程序继续运行。' + [string]$e.Exception.Message) 'err' } catch { }
})
[System.AppDomain]::CurrentDomain.add_UnhandledException({
    param($s, $e)
    try { Write-ErrLog $e.ExceptionObject } catch { }
})

[void] $form.ShowDialog()
$timer.Stop()
Stop-AllJobs
return
