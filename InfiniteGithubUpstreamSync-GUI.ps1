#Requires -Version 5.1
<#
  InfiniteGithubUpstreamSync-GUI.ps1 —— 图形界面版（独立文件）

  与主程序 InfiniteGithubUpstreamSync.ps1 放在同一目录使用。
  功能与命令行版一致：仓库/间隔/排除规则设置、立即同步、托盘与自启控制、实时日志。

  推荐启动方式（无 PowerShell 黑窗，主程序菜单和托盘就是这样调用的）：
    powershell -STA -WindowStyle Hidden -File InfiniteGithubUpstreamSync-GUI.ps1
  直接运行也可以：脚本检测到非 STA 会自动以隐藏窗口方式重启自己。
#>
param()

# 非 STA（双击/直接运行）时，以隐藏控制台 + STA 方式重启自己 —— 不显示 PowerShell 黑窗
if ([System.Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
    Start-Process -FilePath 'powershell.exe' -WindowStyle Hidden -ArgumentList (
        '-STA -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}"' -f $PSCommandPath)
    return
}

$Root       = $PSScriptRoot
$ConfigFile = Join-Path $Root 'sync-upstream.config.json'
$LogFile    = Join-Path $Root 'sync-upstream.log'
$IconPath   = Join-Path $Root 'InfiniteGithubUpstreamSync.ico'
$VbsPath    = Join-Path $Root 'InfiniteGithubUpstreamSync-hidden.vbs'
$MainScript = Join-Path $Root 'InfiniteGithubUpstreamSync.ps1'
$RunKey     = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
$RunValue   = 'InfiniteGithubUpstreamSync'

# ============================================================================
# 与主程序同款的辅助函数（独立封装，不依赖主脚本）
# ============================================================================
function Test-RepoUrl([string]$Url) {
    if ([string]::IsNullOrWhiteSpace($Url)) { return $false }
    $u = $Url.Trim().TrimEnd('/')
    return ($u -match '^https://github\.com/[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+(\.git)?$')
}

function Read-Config {
    if (-not (Test-Path -LiteralPath $ConfigFile)) { return $null }
    try { return Get-Content -LiteralPath $ConfigFile -Raw -Encoding UTF8 | ConvertFrom-Json } catch { return $null }
}

function Get-IntervalMinutes {
    $c = Read-Config
    if ($c -and $c.IntervalMinutes -and [int]$c.IntervalMinutes -gt 0) { return [int]$c.IntervalMinutes }
    if ($c -and $c.IntervalHours) { return [int]$c.IntervalHours * 60 }
    return 720
}

function Get-Excludes {
    $c = Read-Config
    if ($c -and $c.Excludes) { return @($c.Excludes | ForEach-Object { [string]$_ } | Where-Object { $_.Trim() -ne '' }) }
    return @()
}

# ---- 上游仓库列表（与主脚本同一套结构，配置共用） --------------------------
function Get-RepoHash([string]$Url) {
    return [System.BitConverter]::ToString(
        [System.Security.Cryptography.SHA1]::Create().ComputeHash(
            [System.Text.Encoding]::UTF8.GetBytes(([string]$Url).Trim()))).Replace('-', '').Substring(0, 8)
}

function ConvertTo-TargetDir([string]$Dir) {
    $t = ([string]$Dir).Trim().Replace('\', '/')
    if ($t -match '^[A-Za-z]:(/|$)') { throw "目标子目录必须是相对路径（相对本工具目录）：$Dir" }
    $segs = @()
    foreach ($seg in $t.Split('/')) {
        if ($seg -eq '' -or $seg -eq '.') { continue }
        if ($seg -eq '..') { throw "目标子目录不合法（不能包含 .. 段）：$Dir" }
        $segs += $seg
    }
    return ($segs -join '/')
}

function New-RepoEntry([string]$Url, $Src) {
    $e = [ordered]@{
        Url = ([string]$Url).Trim()
        TargetDir = ''
        Branch = ''
        Excludes = @()
        Include = @()
        MaxFileSizeMB = $null
        MirrorMode = $null
        Enabled = $true
    }
    if ($Src -and -not ($Src -is [string])) {
        if ($Src.PSObject.Properties['TargetDir'] -and $Src.TargetDir) { $e.TargetDir = ConvertTo-TargetDir $Src.TargetDir }
        if ($Src.PSObject.Properties['Branch'] -and $Src.Branch) { $e.Branch = ([string]$Src.Branch).Trim() }
        if ($Src.PSObject.Properties['Excludes'] -and $Src.Excludes) {
            $e.Excludes = @($Src.Excludes | ForEach-Object { [string]$_ } | Where-Object { $_.Trim() -ne '' })
        }
        if ($Src.PSObject.Properties['IncludePaths'] -and $Src.IncludePaths) {
            $e.Include = @($Src.IncludePaths | ForEach-Object { ([string]$_).Replace('\', '/').Trim('/') } | Where-Object { $_ -ne '' })
        }
        if ($Src.PSObject.Properties['MaxFileSizeMB'] -and $null -ne $Src.MaxFileSizeMB) { $e.MaxFileSizeMB = [int]$Src.MaxFileSizeMB }
        if ($Src.PSObject.Properties['MirrorMode'] -and $null -ne $Src.MirrorMode) { $e.MirrorMode = [bool]$Src.MirrorMode }
        if ($Src.PSObject.Properties['Enabled'] -and $null -ne $Src.Enabled) { $e.Enabled = [bool]$Src.Enabled }
    }
    return $e
}

# 与主脚本一致：有 Repos 用 Repos，没有则把旧的单个 RepoUrl 当成一条
function Get-Upstreams {
    $list = New-Object System.Collections.Generic.List[object]
    $c = Read-Config
    if ($c -and $c.PSObject.Properties['Repos'] -and $c.Repos) {
        foreach ($r in @($c.Repos)) {
            if ($r -is [string]) { $e = New-RepoEntry ([string]$r) $null }
            else { $e = New-RepoEntry ([string]$r.Url) $r }
            if ($e.Url) { $list.Add($e) }
        }
    } elseif ($c -and $c.PSObject.Properties['RepoUrl'] -and $c.RepoUrl) {
        $list.Add((New-RepoEntry ([string]$c.RepoUrl) $null))
    }
    return , $list
}

function ConvertTo-RepoConfigArray($Repos) {
    $arr = @()
    foreach ($r in $Repos) {
        $o = [ordered]@{ Url = $r.Url }
        if ($r.TargetDir) { $o['TargetDir'] = $r.TargetDir }
        if ($r.Branch) { $o['Branch'] = $r.Branch }
        if (@($r.Excludes).Count -gt 0) { $o['Excludes'] = @($r.Excludes) }
        if (@($r.Include).Count -gt 0) { $o['IncludePaths'] = @($r.Include) }
        if ($null -ne $r.MaxFileSizeMB) { $o['MaxFileSizeMB'] = [int]$r.MaxFileSizeMB }
        if ($null -ne $r.MirrorMode) { $o['MirrorMode'] = [bool]$r.MirrorMode }
        if (-not $r.Enabled) { $o['Enabled'] = $false }
        $arr += $o
    }
    return , $arr
}

function Save-GuiConfig($Repos, [int]$Minutes, [string[]]$Excludes, [string]$Token, [string]$Branch, [string]$Proxy, [string]$Mirror) {
    # 先读出已有配置再合并，IncludePaths/MaxFileSizeMB/MirrorMode 等高级字段才不会被冲掉
    $merged = [ordered]@{}
    $old = Read-Config
    if ($old) { foreach ($p in $old.PSObject.Properties) { $merged[$p.Name] = $p.Value } }
    if ($merged.Contains('RepoUrl')) { $merged.Remove('RepoUrl') }
    $merged['Repos'] = (ConvertTo-RepoConfigArray $Repos)
    $merged['IntervalMinutes'] = $Minutes
    $merged['Excludes'] = @($Excludes)
    $merged['Token'] = $Token
    $merged['Branch'] = $Branch
    $merged['Proxy'] = $Proxy
    $m = $Mirror.Trim()
    if ($m) { $m = $m.TrimEnd('/') + '/' }
    $merged['Mirror'] = $m
    $merged | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $ConfigFile -Encoding UTF8
}

# 读取 GUI 需要展示的高级选项（与主脚本 Get-SyncOptions 同一份配置）
function Get-GuiOptions {
    $o = [ordered]@{ Token = ''; Proxy = ''; Mirror = ''; Branch = '' }
    $c = Read-Config
    if ($c) {
        if ($c.PSObject.Properties['Token'] -and $c.Token) { $o.Token = [string]$c.Token }
        if ($c.PSObject.Properties['Proxy'] -and $c.Proxy) { $o.Proxy = [string]$c.Proxy }
        if ($c.PSObject.Properties['Mirror'] -and $c.Mirror) { $o.Mirror = [string]$c.Mirror }
        if ($c.PSObject.Properties['Branch'] -and $c.Branch) { $o.Branch = [string]$c.Branch }
    }
    return $o
}

# GUI 侧的 git 调用：同样注入代理与 Token
function Invoke-GitGui {
    param([string[]]$GitArgs, [string]$WorkDir)
    $o = Get-GuiOptions
    $pre = @()
    if ($o.Proxy) { $pre += @('-c', "http.proxy=$($o.Proxy)", '-c', "https.proxy=$($o.Proxy)") }
    if ($o.Token) {
        $b64 = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes("x-access-token:$($o.Token)"))
        $pre += @('-c', "http.https://github.com/.extraheader=AUTHORIZATION: basic $b64")
    }
    $all = @($pre)
    if ($WorkDir) { $all += @('-C', $WorkDir) }
    $all += $GitArgs
    & git @all
}

# ---- 检测更新（与主脚本保持一致；版本号与更新源改这里） -----------------------
$ToolVersion = '1.1.1'

# 本工具的更新源（内置固定，不开放给用户修改；与主脚本的 $ToolRepo 保持一致）
$ToolRepo = 'https://github.com/ted-li-git/Infinite_gh_Upstream_Sync'

function ConvertTo-VersionNum([string]$v) {
    if ([string]::IsNullOrWhiteSpace($v)) { return $null }
    $m = [regex]::Match(($v.Trim() -replace '^[vV]', ''), '\d+(\.\d+){0,3}')
    if (-not $m.Success) { return $null }
    try { return [version]$m.Value } catch { return $null }
}

# 缓存目录按仓库地址区分（与主脚本同一算法、同一位置，共用同一份缓存）
function Get-CacheDir([string]$RepoHash) {
    $h = $RepoHash
    $base = Join-Path $env:LOCALAPPDATA 'InfiniteGithubUpstreamSync\cache'
    if (-not (Test-Path -LiteralPath $base)) { New-Item -ItemType Directory -Path $base -Force | Out-Null }
    $dir = Join-Path $base ('upstream-' + $h)
    if (-not (Test-Path -LiteralPath (Join-Path $dir '.git'))) {
        $legacy = Join-Path $env:TEMP ('HungerCat-upstream-cache-' + $h)
        if (Test-Path -LiteralPath (Join-Path $legacy '.git')) {
            try { Move-Item -LiteralPath $legacy -Destination $dir -Force } catch {}
        }
    }
    return $dir
}

# 检测某个上游是否有新提交（分支取该仓库自己的配置，缺省用全局分支）
function Test-UpstreamUpdate([string]$RepoUrl, [string]$RepoBranch) {
    $r = @{ Error = ''; Files = @(); Branch = '' }
    $o = Get-GuiOptions
    $cache = Get-CacheDir (Get-RepoHash $RepoUrl)
    if (-not (Test-Path -LiteralPath (Join-Path $cache '.git'))) {
        $r.Error = '本地还没有同步缓存，请先同步一次再检测'
        return $r
    }
    Invoke-GitGui @('fetch', 'origin', '--quiet') $cache 2>$null | Out-Null
    if ($LASTEXITCODE -ne 0) { $r.Error = '无法连接 GitHub（fetch 失败，请检查网络或代理）'; return $r }
    $br = $RepoBranch
    if (-not $br) { $br = $o.Branch }
    if ($br) {
        $r.Branch = $br
    } else {
        $r.Branch = (Invoke-GitGui @('rev-parse', '--abbrev-ref', 'HEAD') $cache).Trim()
        if ($r.Branch -eq 'HEAD' -or $r.Branch -eq '') { $r.Branch = 'main' }
    }
    $local  = (Invoke-GitGui @('rev-parse', 'HEAD') $cache).Trim()
    $remote = (Invoke-GitGui @('rev-parse', "origin/$($r.Branch)") $cache 2>$null).Trim()
    if (-not $remote) { $r.Error = "找不到远程分支 origin/$($r.Branch)"; return $r }
    if ($local -eq $remote) { return $r }
    $r.Files = @(Invoke-GitGui @('diff', '--name-only', $local, $remote) $cache 2>$null | Where-Object { $_ -ne '' })
    return $r
}

function Test-ToolUpdate {
    $r = @{ Error = ''; Latest = ''; Url = ''; HasNew = $false }
    if (-not (Test-RepoUrl $ToolRepo)) { $r.Error = "内置更新源格式不正确：$ToolRepo"; return $r }
    $slug = $ToolRepo.Trim().TrimEnd('/') -replace '^https://github\.com/', '' -replace '\.git$', ''
    $headers = @{ 'User-Agent' = 'InfiniteGithubUpstreamSync'; 'Accept' = 'application/vnd.github+json' }
    try {
        $rel = Invoke-RestMethod -Uri "https://api.github.com/repos/$slug/releases/latest" -Headers $headers -TimeoutSec 20
        $r.Latest = [string]$rel.tag_name
        $r.Url = [string]$rel.html_url
    } catch {
        try {
            $tags = Invoke-RestMethod -Uri "https://api.github.com/repos/$slug/tags" -Headers $headers -TimeoutSec 20
            if ($tags.Count -gt 0) {
                $r.Latest = [string]$tags[0].name
                $r.Url = "https://github.com/$slug/releases/tag/$($tags[0].name)"
            }
        } catch {
            $code = $_.Exception.Response.StatusCode.value__
            if ($code -eq 404) { $r.Error = '内置更新源尚不可用（仓库或 tag 还没有发布）' }
            else { $r.Error = '无法访问 GitHub API：' + $_.Exception.Message }
            return $r
        }
    }
    if ($r.Latest -eq '') { $r.Error = '该仓库还没有 release 或 tag，无法比较版本'; return $r }
    $cur = ConvertTo-VersionNum $ToolVersion
    $new = ConvertTo-VersionNum $r.Latest
    if ($cur -and $new) { $r.HasNew = ($new -gt $cur) } else { $r.HasNew = ($r.Latest.TrimStart('v', 'V') -ne $ToolVersion) }
    return $r
}

function Get-TrayProcess {
    @(Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" -ErrorAction SilentlyContinue |
        Where-Object {
            $_.ProcessId -ne $PID -and $_.CommandLine -and
            $_.CommandLine -like '*InfiniteGithubUpstreamSync.ps1*' -and
            $_.CommandLine -notlike '*-Once*' -and $_.CommandLine -notlike '*-Menu*' -and $_.CommandLine -notlike '*-GUI*'
        })
}

function Test-Autostart { [bool](Get-ItemProperty -Path $RunKey -Name $RunValue -ErrorAction SilentlyContinue) }

# ---- 本工具自我更新（GUI 版，与主脚本 Invoke-ToolUpdate 同一套流程） --------
$ToolFiles = @(
    'InfiniteGithubUpstreamSync.ps1'
    'InfiniteGithubUpstreamSync-GUI.ps1'
    'InfiniteGithubUpstreamSync.ico'
    '双击启动同步.bat'
)

function Restart-TrayIfRunning {
    $procs = Get-TrayProcess
    if (-not $procs -or $procs.Count -eq 0) { return $false }
    $procs | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
    Start-Sleep -Milliseconds 900
    if (Test-Path -LiteralPath $VbsPath) {
        Start-Process -FilePath 'wscript.exe' -ArgumentList ('//B //Nologo "{0}"' -f $VbsPath)
    }
    return $true
}

# 把下载的脚本里的版本号改成 tag 值（与主脚本同一逻辑）
function Set-ScriptVersion([string]$Path, [string]$Version) {
    $txt = [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
    $new = [regex]::Replace($txt, '^\$ToolVersion = ''[^'']*''', {
            param($m) '$ToolVersion = ''' + $Version + ''''
        }, 'Multiline')
    if ($new -ne $txt) { [System.IO.File]::WriteAllText($Path, $new, (New-Object System.Text.UTF8Encoding $true)) }
}

function Invoke-ToolUpdateGui {
    $t = Test-ToolUpdate
    if ($t.Error) { return @{ Ok = $false; Msg = '无法检查更新：' + $t.Error } }
    if (-not $t.HasNew) { return @{ Ok = $false; Msg = '已是最新版本（' + $t.Latest + '），无需更新' } }

    $slug = $ToolRepo.Trim().TrimEnd('/') -replace '^https://github\.com/', '' -replace '\.git$', ''
    $tag = $t.Latest
    $ver = ([string]$tag).TrimStart('v', 'V')
    $ts = Get-Date -Format 'yyyyMMdd-HHmmss'
    $tmp = Join-Path $env:TEMP ('igus-update-' + $ts)
    New-Item -ItemType Directory -Path $tmp -Force | Out-Null

    $got = @(); $fail = @()
    foreach ($f in $ToolFiles) {
        $dst = Join-Path $tmp $f
        $uri = 'https://raw.githubusercontent.com/' + $slug + '/' + $tag + '/' + [uri]::EscapeDataString($f)
        try {
            Invoke-WebRequest -Uri $uri -OutFile $dst -UseBasicParsing -TimeoutSec 40
            if ((Get-Item -LiteralPath $dst).Length -lt 100) { $fail += $f; continue }
            if ($f -like '*.ps1') {
                Set-ScriptVersion $dst $ver
                $errs = $null
                $null = [System.Management.Automation.Language.Parser]::ParseFile($dst, [ref]$null, [ref]$errs)
                if ($errs -and $errs.Count -gt 0) { $fail += ($f + '(语法检查未通过)'); continue }
            }
            $got += $f
        } catch { $fail += $f }
    }
    if ($got -notcontains 'InfiniteGithubUpstreamSync.ps1') {
        Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
        return @{ Ok = $false; Msg = '未能下载到主脚本，已放弃更新。失败项：' + ($fail -join '、') }
    }

    $backup = Join-Path $Root ('.sync-script-backup\pre-selfupdate-' + $ts)
    New-Item -ItemType Directory -Path $backup -Force | Out-Null
    foreach ($f in $got) {
        $cur = Join-Path $Root $f
        if (Test-Path -LiteralPath $cur) { Copy-Item -LiteralPath $cur -Destination (Join-Path $backup $f) -Force }
    }

    $written = @()
    try {
        foreach ($f in $got) {
            Copy-Item -LiteralPath (Join-Path $tmp $f) -Destination (Join-Path $Root $f) -Force
            $written += $f
        }
    } catch {
        foreach ($f in $written) {
            $bk = Join-Path $backup $f
            if (Test-Path -LiteralPath $bk) { Copy-Item -LiteralPath $bk -Destination (Join-Path $Root $f) -Force }
        }
        Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
        return @{ Ok = $false; Msg = '写入失败，已回滚到更新前：' + $_.Exception.Message }
    }
    Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue

    $restarted = Restart-TrayIfRunning
    $msg = '已更新到 ' + $tag + '（本地版本号已同步为 ' + $ver + '），替换 ' + $got.Count + ' 个文件：' + ($got -join '、')
    if ($fail.Count -gt 0) { $msg += '；未获取：' + ($fail -join '、') }
    if ($restarted) { $msg += '；托盘已重启' }
    $msg += '；原文件备份在 ' + $backup
    return @{ Ok = $true; Msg = $msg }
}

function Install-Autostart {
    if (-not (Test-Path -LiteralPath $ConfigFile)) { throw '请先保存配置（仓库地址 + 同步间隔）' }
    if (-not (Test-Path -LiteralPath $MainScript)) { throw '未找到主程序 InfiniteGithubUpstreamSync.ps1，请确认两个文件在同一目录' }
    $vbs = @"
' 由 InfiniteGithubUpstreamSync-GUI.ps1 自动生成，请勿手动修改
Set sh = CreateObject("WScript.Shell")
sh.Run "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File ""$MainScript""", 0, False
"@
    [System.IO.File]::WriteAllText($VbsPath, $vbs, [System.Text.Encoding]::Default)
    if (-not (Test-Path -LiteralPath $RunKey)) { New-Item -Path $RunKey -Force | Out-Null }
    Set-ItemProperty -Path $RunKey -Name $RunValue -Value ('wscript.exe //B //Nologo "{0}"' -f $VbsPath)
    if (-not (Get-TrayProcess)) {
        Start-Process -FilePath 'wscript.exe' -ArgumentList ('//B //Nologo "{0}"' -f $VbsPath)
    }
}

function Remove-Autostart {
    Get-TrayProcess | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
    Remove-ItemProperty -Path $RunKey -Name $RunValue -ErrorAction SilentlyContinue
    if (Test-Path -LiteralPath $VbsPath) { Remove-Item -LiteralPath $VbsPath -Force }
}

function Write-GuiError([string]$msg) {
    try {
        Add-Content -LiteralPath (Join-Path $Root 'InfiniteGithubUpstreamSync-error.log') `
            -Value ('[{0}] GUI: {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $msg) -Encoding UTF8
    } catch {}
}

function Show-GuiMessage([string]$text, [string]$icon = 'Warning') {
    [void][System.Windows.Forms.MessageBox]::Show($text, 'InfiniteGithubUpstreamSync', 'OK', $icon)
}

# ============================================================================
# 界面
# ============================================================================
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

try {
    $cfg = Read-Config
    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'InfiniteGithubUpstreamSync'
    $form.ClientSize = New-Object System.Drawing.Size(664, 945)
    $form.StartPosition = 'CenterScreen'
    $form.Font = New-Object System.Drawing.Font('Microsoft YaHei UI', 9)
    try { $form.Icon = New-Object System.Drawing.Icon($IconPath) } catch {}

    $mkLabel = { param($text, $x, $y, $w)
        $l = New-Object System.Windows.Forms.Label
        $l.Text = $text; $l.Location = New-Object System.Drawing.Point($x, $y)
        $l.Size = New-Object System.Drawing.Size($w, 20); $l.AutoSize = $false
        $form.Controls.Add($l); return $l }
    $mkButton = { param($text, $x, $y, $w, $h)
        $b = New-Object System.Windows.Forms.Button
        $b.Text = $text; $b.Location = New-Object System.Drawing.Point($x, $y)
        $b.Size = New-Object System.Drawing.Size($w, $h)
        $form.Controls.Add($b); return $b }

    # ---- 上游仓库列表（可多个，各自指定目标子目录） ----
    & $mkLabel '上游仓库（可添加多个，每个仓库同步到自己的子目录；留空 = 本工具目录）：' 12 12 640 | Out-Null
    $lstRepo = New-Object System.Windows.Forms.ListBox
    $lstRepo.Location = New-Object System.Drawing.Point(12, 33)
    $lstRepo.Size = New-Object System.Drawing.Size(640, 84)
    $lstRepo.IntegralHeight = $false
    $form.Controls.Add($lstRepo)

    & $mkLabel '仓库地址：' 12 130 88 | Out-Null
    $txtRepo = New-Object System.Windows.Forms.TextBox
    $txtRepo.Location = New-Object System.Drawing.Point(100, 127)
    $txtRepo.Size = New-Object System.Drawing.Size(550, 25)
    $form.Controls.Add($txtRepo)

    & $mkLabel '目标子目录：' 12 161 88 | Out-Null
    $txtTarget = New-Object System.Windows.Forms.TextBox
    $txtTarget.Location = New-Object System.Drawing.Point(100, 158)
    $txtTarget.Size = New-Object System.Drawing.Size(230, 25)
    $form.Controls.Add($txtTarget)
    & $mkLabel '（如 docs/repo-a，留空 = 根目录）' 338 161 170 | Out-Null
    & $mkLabel '分支：' 508 161 40 | Out-Null
    $txtRepoBranch = New-Object System.Windows.Forms.TextBox
    $txtRepoBranch.Location = New-Object System.Drawing.Point(548, 158)
    $txtRepoBranch.Size = New-Object System.Drawing.Size(102, 25)
    $form.Controls.Add($txtRepoBranch)

    $btnRepoAdd = & $mkButton '添加到列表' 12 190 104 27
    $btnRepoUpd = & $mkButton '更新选中' 124 190 104 27
    $btnRepoDel = & $mkButton '删除选中' 236 190 104 27
    $lblRepoMsg = & $mkLabel '' 350 195 302

    $cfgOpt = Get-GuiOptions
    & $mkLabel 'Token：' 12 232 88 | Out-Null
    $txtToken = New-Object System.Windows.Forms.TextBox
    $txtToken.Location = New-Object System.Drawing.Point(100, 229)
    $txtToken.Size = New-Object System.Drawing.Size(550, 25)
    $txtToken.UseSystemPasswordChar = $true
    $txtToken.Text = [string]$cfgOpt.Token
    $form.Controls.Add($txtToken)
    & $mkLabel '（私有仓库填 GitHub PAT，对所有上游生效；公开仓库留空）' 12 254 640 | Out-Null

    & $mkLabel '默认分支：' 12 282 88 | Out-Null
    $txtBranch = New-Object System.Windows.Forms.TextBox
    $txtBranch.Location = New-Object System.Drawing.Point(100, 279)
    $txtBranch.Size = New-Object System.Drawing.Size(150, 25)
    $txtBranch.Text = [string]$cfgOpt.Branch
    $form.Controls.Add($txtBranch)
    & $mkLabel '（没有单独配分支的仓库用它兜底；留空 = 仓库默认分支）' 260 282 392 | Out-Null

    & $mkLabel '代理：' 12 312 88 | Out-Null
    $txtProxy = New-Object System.Windows.Forms.TextBox
    $txtProxy.Location = New-Object System.Drawing.Point(100, 309)
    $txtProxy.Size = New-Object System.Drawing.Size(550, 25)
    $txtProxy.Text = [string]$cfgOpt.Proxy
    $form.Controls.Add($txtProxy)

    & $mkLabel '镜像：' 12 342 88 | Out-Null
    $txtMirror = New-Object System.Windows.Forms.TextBox
    $txtMirror.Location = New-Object System.Drawing.Point(100, 339)
    $txtMirror.Size = New-Object System.Drawing.Size(550, 25)
    $txtMirror.Text = [string]$cfgOpt.Mirror
    $form.Controls.Add($txtMirror)
    & $mkLabel '（如 https://ghproxy.net/ ；留空则直连）' 12 364 640 | Out-Null

    & $mkLabel '同步间隔（分钟）：' 12 392 130 | Out-Null
    $numInt = New-Object System.Windows.Forms.NumericUpDown
    $numInt.Location = New-Object System.Drawing.Point(145, 389)
    $numInt.Size = New-Object System.Drawing.Size(90, 25)
    $numInt.Minimum = 1; $numInt.Maximum = 100000
    $numInt.Value = [Math]::Max(1, (Get-IntervalMinutes))
    $form.Controls.Add($numInt)

    & $mkLabel '全局排除规则（所有上游生效；点“浏览文件…”从资源管理器选择，也可直接输入子目录内通配规则）：' 12 420 640 | Out-Null
    $lstEx = New-Object System.Windows.Forms.ListBox
    $lstEx.Location = New-Object System.Drawing.Point(12, 443)
    $lstEx.Size = New-Object System.Drawing.Size(530, 80)
    $lstEx.SelectionMode = 'MultiExtended'
    Get-Excludes | ForEach-Object { [void]$lstEx.Items.Add($_) }
    $form.Controls.Add($lstEx)

    $txtPat = New-Object System.Windows.Forms.TextBox
    $txtPat.Location = New-Object System.Drawing.Point(12, 531)
    $txtPat.Size = New-Object System.Drawing.Size(268, 25)
    $form.Controls.Add($txtPat)
    $btnAddEx = & $mkButton '添加输入' 288 529 88 27
    $btnPick  = & $mkButton '浏览文件…' 384 529 118 27
    $btnDelEx = & $mkButton '删除所选' 510 529 140 27

    # ---- 上游仓库列表状态与操作 ----
    $script:guiRepos = Get-Upstreams

    $fmtRepo = { param($r)
        $line = $r.Url + '  →  ' + $(if ($r.TargetDir) { $r.TargetDir } else { '根目录' })
        if ($r.Branch) { $line += '（分支 ' + $r.Branch + '）' }
        if (-not $r.Enabled) { $line += ' [已停用]' }
        return $line }

    $fillRepoList = {
        $sel = $lstRepo.SelectedIndex
        $lstRepo.BeginUpdate()
        $lstRepo.Items.Clear()
        foreach ($r in $script:guiRepos) { [void]$lstRepo.Items.Add((& $fmtRepo $r)) }
        $lstRepo.EndUpdate()
        if ($sel -ge 0 -and $sel -lt $lstRepo.Items.Count) { $lstRepo.SelectedIndex = $sel }
        $lblRepoMsg.Text = '共 ' + $script:guiRepos.Count + ' 个上游仓库（改动后记得点『保存配置』）'
    }

    # 把输入框读成一条仓库记录（地址与目标子目录都会校验）
    $readRepoInputs = {
        $url = $txtRepo.Text.Trim()
        if (-not (Test-RepoUrl $url)) { throw '仓库地址格式不正确，应形如 https://github.com/用户名/仓库名' }
        $src = New-Object psobject -Property @{
            TargetDir = (ConvertTo-TargetDir $txtTarget.Text)
            Branch    = $txtRepoBranch.Text.Trim()
        }
        return (New-RepoEntry $url $src)
    }

    $lstRepo.add_SelectedIndexChanged({
            $i = $lstRepo.SelectedIndex
            if ($i -lt 0 -or $i -ge $script:guiRepos.Count) { return }
            $r = $script:guiRepos[$i]
            $txtRepo.Text = $r.Url
            $txtTarget.Text = $r.TargetDir
            $txtRepoBranch.Text = $r.Branch
        })

    $btnRepoAdd.add_Click({
            try { $e = & $readRepoInputs } catch { Show-GuiMessage $_.Exception.Message; return }
            foreach ($r in $script:guiRepos) {
                if ($r.Url -eq $e.Url) { Show-GuiMessage '这个仓库已经在列表里了；要改目标子目录请选中它后点『更新选中』'; return }
            }
            $script:guiRepos.Add($e)
            $txtRepo.Text = ''; $txtTarget.Text = ''; $txtRepoBranch.Text = ''
            & $fillRepoList
            $lstRepo.SelectedIndex = $script:guiRepos.Count - 1
        })

    $btnRepoUpd.add_Click({
            $i = $lstRepo.SelectedIndex
            if ($i -lt 0 -or $i -ge $script:guiRepos.Count) { Show-GuiMessage '请先在列表里选中要修改的仓库'; return }
            try { $e = & $readRepoInputs } catch { Show-GuiMessage $_.Exception.Message; return }
            # 保留该仓库原有的其它高级项（专属排除规则 / IncludePaths / 镜像模式等）
            $old = $script:guiRepos[$i]
            $e.Excludes = @($old.Excludes)
            $e.Include = @($old.Include)
            $e.MaxFileSizeMB = $old.MaxFileSizeMB
            $e.MirrorMode = $old.MirrorMode
            $e.Enabled = $old.Enabled
            $script:guiRepos[$i] = $e
            & $fillRepoList
        })

    $btnRepoDel.add_Click({
            $i = $lstRepo.SelectedIndex
            if ($i -lt 0 -or $i -ge $script:guiRepos.Count) { Show-GuiMessage '请先在列表里选中要删除的仓库'; return }
            $keep = New-Object System.Collections.Generic.List[object]
            for ($k = 0; $k -lt $script:guiRepos.Count; $k++) { if ($k -ne $i) { $keep.Add($script:guiRepos[$k]) } }
            $script:guiRepos = $keep
            $txtRepo.Text = ''; $txtTarget.Text = ''; $txtRepoBranch.Text = ''
            & $fillRepoList
        })

    & $fillRepoList

    # 把绝对路径转成相对同步目录的路径；不在同步目录内则返回 $null
    $toRel = {
        param($full)
        $rootFull = (Resolve-Path -LiteralPath $Root).Path.TrimEnd('\')
        if ($full.StartsWith($rootFull, [StringComparison]::OrdinalIgnoreCase)) {
            return $full.Substring($rootFull.Length).TrimStart('\')
        }
        return $null
    }

    # 浏览文件：打开资源管理器选择（可多选），自动转成相对路径加入排除列表
    $btnPick.add_Click({
            $dlg = New-Object System.Windows.Forms.OpenFileDialog
            $dlg.Title = '选择不参与同步的文件（可多选）'
            $dlg.InitialDirectory = $Root
            $dlg.Multiselect = $true
            $dlg.Filter = '所有文件 (*.*)|*.*'
            if ($dlg.ShowDialog() -ne 'OK') { return }
            $bad = 0; $added = 0
            foreach ($f in $dlg.FileNames) {
                $rel = & $toRel $f
                if (-not $rel) { $bad++; continue }
                if (-not $lstEx.Items.Contains($rel)) { [void]$lstEx.Items.Add($rel); $added++ }
            }
            if ($bad -gt 0) {
                Show-GuiMessage ("有 $bad 个文件不在同步目录 $Root 内，已忽略。`n排除规则只对同步目录内的文件生效。")
            }
            if ($added -gt 0) { $lblCfgMsg.ForeColor = [System.Drawing.Color]::DarkOrange; $lblCfgMsg.Text = "已添加 $added 条，记得点『保存配置』" }
        })

    $btnAddEx.add_Click({
            $p = $txtPat.Text.Trim()
            if ($p -ne '' -and -not $lstEx.Items.Contains($p)) { [void]$lstEx.Items.Add($p); $txtPat.Text = '' }
        })
    $btnDelEx.add_Click({
            $sel = @($lstEx.SelectedItems)
            foreach ($s in $sel) { $lstEx.Items.Remove($s) }
        })

    $btnSave = & $mkButton '保存配置' 12 566 150 32
    $lblCfgMsg = & $mkLabel '' 170 572 480

    # ---- 更新（更新源内置，不提供修改入口） ----
    $btnCheck = & $mkButton '检测更新' 12 604 110 28
    $btnUpdate = & $mkButton '更新到最新版' 130 604 120 28
    & $mkLabel ("当前版本 $ToolVersion") 262 609 390 | Out-Null

    # ---- 控制区 ----
    $btnSync  = & $mkButton '立即同步一次' 12 644 130 34
    $btnStart = & $mkButton '启动托盘 + 开机自启' 150 644 165 34
    $btnStop  = & $mkButton '停止托盘 + 取消自启' 323 644 170 34
    $btnExit  = & $mkButton '退出托盘' 501 644 100 34

    $chkAuto = New-Object System.Windows.Forms.CheckBox
    $chkAuto.Text = '开机自启'
    $chkAuto.Location = New-Object System.Drawing.Point(12, 688)
    $chkAuto.Size = New-Object System.Drawing.Size(90, 24)
    $chkAuto.Checked = (Test-Autostart)
    $form.Controls.Add($chkAuto)
    $btnConsole = & $mkButton '打开控制台' 110 684 110 28
    $btnConsole.add_Click({
            $bat = Join-Path $Root '双击启动同步.bat'
            if (Test-Path -LiteralPath $bat) { Start-Process -FilePath 'cmd.exe' -ArgumentList ('/c ""{0}""' -f $bat) }
        })
    $lblStatus = & $mkLabel '' 230 688 420

    # ---- 日志区（自动刷新） ----
    & $mkLabel '同步日志（自动刷新）：' 12 718 300 | Out-Null
    $txtLog = New-Object System.Windows.Forms.TextBox
    $txtLog.Location = New-Object System.Drawing.Point(12, 741)
    $txtLog.Size = New-Object System.Drawing.Size(640, 190)
    $txtLog.Multiline = $true
    $txtLog.ReadOnly = $true
    $txtLog.ScrollBars = 'Vertical'
    $txtLog.Font = New-Object System.Drawing.Font('Consolas', 8.5)
    $txtLog.BackColor = [System.Drawing.Color]::White
    $form.Controls.Add($txtLog)

    $script:guiSyncProc = $null
    $script:guiLastLogWrite = [DateTime]::MinValue

    $refreshLog = {
        if (Test-Path -LiteralPath $LogFile) {
            $lw = (Get-Item -LiteralPath $LogFile).LastWriteTime
            if ($lw -ne $script:guiLastLogWrite) {
                $script:guiLastLogWrite = $lw
                $txtLog.Lines = @(Get-Content -LiteralPath $LogFile -Tail 200 -Encoding UTF8)
                $txtLog.SelectionStart = $txtLog.TextLength
                $txtLog.ScrollToCaret()
            }
        }
    }
    $refreshStatus = {
        $tray = Get-TrayProcess
        $lblStatus.Text = '托盘：' + $(if ($tray) { "运行中（PID $($tray[0].ProcessId)）" } else { '未运行' }) +
            '    自启：' + $(if (Test-Autostart) { '已设置' } else { '未设置' })
        if ($chkAuto.Checked -ne (Test-Autostart)) { $chkAuto.Checked = (Test-Autostart) }
    }

    # 保存配置：上游仓库列表 + 全局选项
    $btnSave.add_Click({
            if ($script:guiRepos.Count -eq 0) {
                Show-GuiMessage '请至少添加一个上游仓库（填写仓库地址后点『添加到列表』）'
                return
            }
            foreach ($r in $script:guiRepos) {
                if (-not (Test-RepoUrl $r.Url)) {
                    Show-GuiMessage ("仓库地址格式不正确：" + $r.Url + "`n应形如 https://github.com/用户名/仓库名")
                    return
                }
            }
            Save-GuiConfig $script:guiRepos ([int]$numInt.Value) ([string[]]@($lstEx.Items | ForEach-Object { [string]$_ })) $txtToken.Text.Trim() $txtBranch.Text.Trim() $txtProxy.Text.Trim() $txtMirror.Text.Trim()
            $lblCfgMsg.ForeColor = [System.Drawing.Color]::Green
            $lblCfgMsg.Text = '已保存 ' + (Get-Date -Format 'HH:mm:ss') + '（托盘的定时同步会在重启托盘后生效）'
            & $fillRepoList
        })

    # 检测更新：逐个上游检查是否有新提交 + 本工具是否有新版本
    $btnCheck.add_Click({
            $btnCheck.Enabled = $false
            $oldText = $btnCheck.Text
            $btnCheck.Text = '检测中…'
            try {
                & $refreshStatus
                $uLines = @()
                foreach ($r in $script:guiRepos) {
                    $who = '[' + $(if ($r.TargetDir) { $r.TargetDir } else { '根目录' }) + '] ' + $r.Url + '：'
                    $dup = Test-UpstreamUpdate $r.Url $r.Branch
                    if ($dup.Error) { $uLines += $who + $dup.Error }
                    elseif ($dup.Files.Count -eq 0) { $uLines += $who + '已是最新，没有新提交' }
                    else {
                        $one = $who + "有 $($dup.Files.Count) 个文件将变化（分支 $($dup.Branch)）"
                        $dup.Files | Select-Object -First 6 | ForEach-Object { $one += "`n      $_" }
                        if ($dup.Files.Count -gt 6) { $one += "`n      ……其余 $($dup.Files.Count - 6) 个" }
                        $uLines += $one
                    }
                }
                $uText = $(if ($uLines.Count -eq 0) { '还没有配置上游仓库' } else { $uLines -join "`n" })

                $dt = Test-ToolUpdate
                if ($dt.Error) { $tText = $dt.Error }
                elseif ($dt.HasNew) { $tText = "发现新版本 $($dt.Latest)（当前 $ToolVersion）`n$($dt.Url)" }
                else { $tText = "已是最新（$($dt.Latest)）" }

                $msg = "本工具版本：$ToolVersion`n`n【上游仓库】`n$uText`n`n【工具更新】`n$tText"
                if ($dt.HasNew -and $dt.Url) {
                    $r = [System.Windows.Forms.MessageBox]::Show($msg + "`n`n现在下载并更新到最新版？（选『否』则打开下载页）", 'InfiniteGithubUpstreamSync',
                        [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Information)
                    if ($r -eq 'Yes') {
                        $ur = Invoke-ToolUpdateGui
                        [void][System.Windows.Forms.MessageBox]::Show($ur.Msg, 'InfiniteGithubUpstreamSync', 'OK',
                            $(if ($ur.Ok) { 'Information' } else { 'Warning' }))
                        if ($ur.Ok) {
                            # 更新已替换本地脚本，当前进程里仍是旧代码，直接退出让用户重开
                            $form.Close()
                            return
                        }
                    } else { Start-Process $dt.Url }
                } else {
                    [void][System.Windows.Forms.MessageBox]::Show($msg, 'InfiniteGithubUpstreamSync', 'OK', 'Information')
                }
            } catch {
                Write-GuiError ('检测更新失败: ' + $_.Exception.Message)
                Show-GuiMessage ('检测失败：' + $_.Exception.Message) 'Error'
            } finally {
                if (-not $form.IsDisposed) {
                    $btnCheck.Enabled = $true
                    $btnCheck.Text = $oldText
                }
            }
        })

    # 更新到最新版：检查 → 下载 → 校验 → 备份 → 替换 → 重启托盘
    $btnUpdate.add_Click({
            $btnUpdate.Enabled = $false
            $oldText = $btnUpdate.Text
            $btnUpdate.Text = '更新中…'
            try {
                $ur = Invoke-ToolUpdateGui
                [void][System.Windows.Forms.MessageBox]::Show($ur.Msg, 'InfiniteGithubUpstreamSync', 'OK',
                    $(if ($ur.Ok) { 'Information' } else { 'Warning' }))
                if ($ur.Ok) {
                    # 更新成功后直接退出 GUI，重新打开才会加载新版本代码
                    $form.Close()
                    return
                }
            } catch {
                Write-GuiError ('自我更新失败: ' + $_.Exception.Message)
                Show-GuiMessage ('更新失败：' + $_.Exception.Message) 'Error'
            } finally {
                if (-not $form.IsDisposed) {
                    $btnUpdate.Enabled = $true
                    $btnUpdate.Text = $oldText
                }
            }
        })

    $btnSync.add_Click({
            if ($script:guiSyncProc -and -not $script:guiSyncProc.HasExited) { return }
            $btnSync.Enabled = $false
            $btnSync.Text = '同步中…'
            $arg = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}" -Once' -f $MainScript
            try { $script:guiSyncProc = Start-Process -FilePath 'powershell.exe' -ArgumentList $arg -WindowStyle Hidden -PassThru }
            catch { $btnSync.Enabled = $true; $btnSync.Text = '立即同步一次'; Show-GuiMessage $_.Exception.Message }
        })
    $btnStart.add_Click({
            try {
                if (-not (Test-Path -LiteralPath $ConfigFile)) {
                    if ($script:guiRepos.Count -eq 0) { Show-GuiMessage '请先添加上游仓库并保存配置'; return }
                    Save-GuiConfig $script:guiRepos ([int]$numInt.Value) ([string[]]@($lstEx.Items | ForEach-Object { [string]$_ })) $txtToken.Text.Trim() $txtBranch.Text.Trim() $txtProxy.Text.Trim() $txtMirror.Text.Trim()
                }
                Install-Autostart
            } catch { Show-GuiMessage $_.Exception.Message }
            & $refreshStatus
        })
    $btnStop.add_Click({ Remove-Autostart; & $refreshStatus })
    $btnExit.add_Click({
            Get-TrayProcess | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
            & $refreshStatus
        })
    $chkAuto.add_Click({
            try {
                if ($chkAuto.Checked) { Install-Autostart }
                else {
                    Remove-ItemProperty -Path $RunKey -Name $RunValue -ErrorAction SilentlyContinue
                    if (Test-Path -LiteralPath $VbsPath) { Remove-Item -LiteralPath $VbsPath -Force }
                }
            } catch { Show-GuiMessage $_.Exception.Message }
            & $refreshStatus
        })

    $guiTimer = New-Object System.Windows.Forms.Timer
    $guiTimer.Interval = 1500
    $guiTimer.add_Tick({
            & $refreshLog
            & $refreshStatus
            if ($script:guiSyncProc -and $script:guiSyncProc.HasExited) {
                $script:guiSyncProc = $null
                $btnSync.Enabled = $true
                $btnSync.Text = '立即同步一次'
            }
        })
    $guiTimer.Enabled = $true
    $form.add_FormClosing({ $guiTimer.Enabled = $false })

    & $refreshLog
    & $refreshStatus
    [void]$form.ShowDialog()
} catch {
    Write-GuiError ($_.Exception.Message + "`n" + $_.ScriptStackTrace)
    try { Show-GuiMessage "GUI 出错：$($_.Exception.Message)" 'Error' } catch {}
}
