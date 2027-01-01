#Requires -Version 5.1
<#
  InfiniteGithubUpstreamSync.ps1 —— 单文件版「GitHub 上游自动同步」

  一个文件包含全部功能，不再需要其他 ps1：
    · 同步内核：同名文件以远程为准覆盖，远程新增的复制过来，本地独有文件保留
    · 多上游：一次可配置多个上游仓库，每个仓库可各自指定本地目标子目录
    · 控制台菜单（双击 .bat 进来）
    · 托盘常驻：定时同步、立即同步、查看实时日志、回到控制台、退出
    · 开机自启（注册表 Run + 隐藏启动器 VBS，自动生成）

  参数：
    -Menu              打开控制台菜单（默认行为，供 .bat 调用）
    -Once              只同步一次就退出（托盘后台就是用这个）
    -DryRun            试运行：只列出将要做出的改动，不实际写入
    -Install           设置开机自启并启动托盘
    -Remove            停止托盘并取消开机自启
    -Exit              只退出托盘（保留开机自启）
    -Status            查看运行状态 / 自启状态
    -CheckUpdate       只检测更新：上游是否有新提交 + 本工具是否有新版本
    -Update            检查并更新本工具到最新版（下载 → 校验 → 备份 → 替换 → 重启托盘）
    -PreviewJson       同步预演，只输出一行 JSON 统计（供托盘做"同步前确认"）
    -RepoUrl / -IntervalMinutes   临时覆盖第一个上游仓库地址 / 同步间隔（不写入配置文件）

  上游仓库写在 sync-upstream.config.json 的 Repos 数组里（GUI 和菜单都能管理）：
    Url               仓库地址，形如 https://github.com/用户名/仓库名
    TargetDir         本地目标子目录（相对本工具目录，留空或 . 表示工具目录本身）
    Branch            该仓库要同步的分支，留空则继承全局 Branch / 仓库默认分支
    Excludes          该仓库专属排除规则，与全局 Excludes 叠加
    IncludePaths      该仓库专属子目录过滤
    MaxFileSizeMB     该仓库专属单文件体积上限
    MirrorMode        true/false 覆盖全局镜像模式
    Enabled           false 时跳过该仓库

  全局高级配置写在 sync-upstream.config.json（GUI 里也能改常用的几项）：
    Token             私有仓库的 GitHub PAT；公开仓库留空
    Proxy             给 git 用的代理，如 http://127.0.0.1:7890
    Mirror            clone 用的镜像前缀，如 https://ghproxy.net/
    Branch            要同步的分支；留空则用仓库默认分支
    IncludePaths      只同步这些子路径（数组）；留空则同步全部
    MaxFileSizeMB     跳过超过该体积（MB）的文件；0 表示不限制
    MirrorMode        true 时把上游已删除的文件也从本地删除（默认 false）
    ConfirmBeforeSync true 时托盘同步前先弹确认框（默认 false）

  图形界面在独立文件 InfiniteGithubUpstreamSync-GUI.ps1（与本脚本同目录）；
  菜单选 8 或托盘右键即可打开，无 PowerShell 黑窗。

  排除规则：配置文件 sync-upstream.config.json 里的 Excludes 数组。
    命中规则的上游文件不会被同步（不覆盖、不新增）。支持 * 通配符；
    写目录名（如 node_modules）则该目录整体跳过；写文件名（如 *.log）按名称匹配。
#>
param(
    [string]$RepoUrl = '',
    [int]$IntervalMinutes = 0,
    [switch]$Once,
    [switch]$DryRun,
    [switch]$Menu,
    [switch]$Install,
    [switch]$Remove,
    [switch]$Status,
    [switch]$Exit,
    [switch]$CheckUpdate,
    [switch]$Update,
    [switch]$PreviewJson
)

$Root       = $PSScriptRoot
$ConfigFile = Join-Path $Root 'sync-upstream.config.json'
$LogFile    = Join-Path $Root 'sync-upstream.log'
$BackupRoot = Join-Path $Root '.sync-backup'
$VbsPath    = Join-Path $Root 'InfiniteGithubUpstreamSync-hidden.vbs'
$IconPath   = Join-Path $Root 'InfiniteGithubUpstreamSync.ico'
$RunKey     = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
$RunValue   = 'InfiniteGithubUpstreamSync'
$MutexName  = 'Local\InfiniteGithubUpstreamSync'
$DefaultRepo = 'https://github.com/ted-li-git/Infinite_gh_Upstream_Sync'

# -PreviewJson 模式下只往 stdout 输出 JSON，不刷日志，避免污染解析
$script:QuietLog = $false
# 全局高级同步选项（Token/Proxy/Mirror/默认 Branch 等），由 Get-SyncOptions 填充
$script:SyncOpt = $null
# 本轮要同步的上游个数（>1 时日志会给每条加仓库前缀，便于区分）
$script:UpstreamCount = 1
# 本轮是否有仓库同步失败（有的话 -Once 以退出码 1 结束，托盘据此走退避重试）
$script:syncHadError = $false

# 本工具自身的版本号：发布新版时改这里（GUI/托盘「检测更新」会与 GitHub 上的 tag 对比）
$ToolVersion = '1.1.0'

# 本工具的更新源（内置固定，不开放给用户修改；更换发布仓库只需改这一行）
$ToolRepo = 'https://github.com/ted-li-git/Infinite_gh_Upstream_Sync'

# 自动更新时会替换的本工具文件（仓库里缺少某个文件就跳过该文件）
$ToolFiles = @(
    'InfiniteGithubUpstreamSync.ps1'
    'InfiniteGithubUpstreamSync-GUI.ps1'
    'InfiniteGithubUpstreamSync.ico'
    '双击启动同步.bat'
)

# ============================================================================
# 配置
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
    if ($IntervalMinutes -gt 0) { return $IntervalMinutes }
    $c = Read-Config
    if ($c -and $c.IntervalMinutes -and [int]$c.IntervalMinutes -gt 0) { return [int]$c.IntervalMinutes }
    if ($c -and $c.IntervalHours) { return [int]$c.IntervalHours * 60 }   # 兼容旧配置
    return 720
}

# ---- 排除规则（Excludes） -------------------------------------------------
# 全局排除规则；每个上游仓库还可以在自己的 Repos 项里再加一份，两者叠加生效
function Get-Excludes {
    $c = Read-Config
    if ($c -and $c.Excludes) { return @($c.Excludes | ForEach-Object { [string]$_ } | Where-Object { $_.Trim() -ne '' }) }
    return @()
}

# ---- 上游仓库列表（多仓库） -----------------------------------------------
# 缓存目录按仓库地址哈希区分（同一个仓库配两次也共用一份缓存）
function Get-RepoHash([string]$Url) {
    return [System.BitConverter]::ToString(
        [System.Security.Cryptography.SHA1]::Create().ComputeHash(
            [System.Text.Encoding]::UTF8.GetBytes(([string]$Url).Trim()))).Replace('-', '').Substring(0, 8)
}

# 目标子目录只允许相对路径，且不允许 .. 段跑出工具目录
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

# 把配置里的一条 Repos 项规范化成内部结构；缺省项为 $null 表示"继承全局"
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
        if ($Src.PSObject.Properties['Url'] -and $Src.Url) { $e.Url = ([string]$Src.Url).Trim() }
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

# 读取全部上游仓库。配置里没有 Repos 时把旧的单个 RepoUrl 升级成一条记录，
# 老用户升级后不需要改配置、也不需要重新 clone。
function Get-Upstreams {
    $list = New-Object System.Collections.Generic.List[object]
    $c = Read-Config
    if ($c -and $c.PSObject.Properties['Repos'] -and $c.Repos) {
        foreach ($r in @($c.Repos)) {
            try {
                if ($r -is [string]) { $e = New-RepoEntry ([string]$r) $null }
                else { $e = New-RepoEntry ([string]$r.Url) $r }
                if ($e.Url) { $list.Add($e) }
            } catch {
                Write-Host ('跳过一条上游配置：' + $_.Exception.Message) -ForegroundColor Yellow
            }
        }
    } elseif ($c -and $c.PSObject.Properties['RepoUrl'] -and $c.RepoUrl) {
        $list.Add((New-RepoEntry ([string]$c.RepoUrl) $null))
    }
    # 命令行 -RepoUrl：临时覆盖第一个上游（没有上游时新增一条），不写入配置文件
    if ($script:RepoUrl) {
        if ($list.Count -eq 0) { $list.Add((New-RepoEntry $script:RepoUrl $null)) }
        else { $list[0]['Url'] = ([string]$script:RepoUrl).Trim() }
    }
    return , $list
}

# 只取启用中的上游（注意：Get-Upstreams 返回的是 List，
# 直接丢给 Where-Object 会因为"成员枚举"把整个列表当成一个对象，所以这里用循环过滤）
function Get-EnabledUpstreams {
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($r in (Get-Upstreams)) { if ($r.Enabled) { $list.Add($r) } }
    return , $list
}

# 内部结构 → 配置里要落盘的 Repos 数组（只写非默认项，配置文件保持清爽）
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

# 统一写配置：先把配置文件里已有的字段全部读出来再合并写回，
# 这样 Token/Proxy/Branch 等高级字段不会被"只写几项"的老逻辑冲掉
function Save-Config([hashtable]$Values) {
    $merged = [ordered]@{}
    $old = Read-Config
    if ($old) { foreach ($p in $old.PSObject.Properties) { $merged[$p.Name] = $p.Value } }
    if (-not $merged.Contains('Repos')) {
        # 旧配置只有单个 RepoUrl：第一次保存时升级成 Repos 数组
        $legacy = ''
        if ($merged.Contains('RepoUrl') -and $merged['RepoUrl']) { $legacy = [string]$merged['RepoUrl'] }
        if ($legacy) { $merged['Repos'] = @([ordered]@{ Url = $legacy }) } else { $merged['Repos'] = @() }
    }
    if ($merged.Contains('RepoUrl')) { $merged.Remove('RepoUrl') }
    if ($Values) { foreach ($k in $Values.Keys) { $merged[$k] = $Values[$k] } }
    $merged | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $ConfigFile -Encoding UTF8
}

# 读取全局高级同步选项；配置文件里没写的项一律取安全默认值
function Get-SyncOptions {
    $o = [ordered]@{
        Token = ''; Proxy = ''; Mirror = ''; Branch = ''
        Include = @(); MaxFileSizeMB = 0; MirrorMode = $false; ConfirmBeforeSync = $false
    }
    $c = Read-Config
    if ($c) {
        if ($c.PSObject.Properties['Token'] -and $c.Token) { $o.Token = ([string]$c.Token).Trim() }
        if ($c.PSObject.Properties['Proxy'] -and $c.Proxy) { $o.Proxy = ([string]$c.Proxy).Trim() }
        if ($c.PSObject.Properties['Mirror'] -and $c.Mirror) {
            $m = ([string]$c.Mirror).Trim()
            if ($m) { $o.Mirror = $m.TrimEnd('/') + '/' }
        }
        if ($c.PSObject.Properties['Branch'] -and $c.Branch) { $o.Branch = ([string]$c.Branch).Trim() }
        if ($c.PSObject.Properties['IncludePaths'] -and $c.IncludePaths) {
            $o.Include = @($c.IncludePaths | ForEach-Object { ([string]$_).Replace('\', '/').Trim('/') } | Where-Object { $_ -ne '' })
        }
        if ($c.PSObject.Properties['MaxFileSizeMB'] -and $c.MaxFileSizeMB) { $o.MaxFileSizeMB = [int]$c.MaxFileSizeMB }
        if ($c.PSObject.Properties['MirrorMode']) { $o.MirrorMode = [bool]$c.MirrorMode }
        if ($c.PSObject.Properties['ConfirmBeforeSync']) { $o.ConfirmBeforeSync = [bool]$c.ConfirmBeforeSync }
    }
    return $o
}

# 单个上游的最终生效选项：全局默认 + 该仓库自己写的覆盖项
function Get-RepoOptions($Repo) {
    if (-not $script:SyncOpt) { $script:SyncOpt = Get-SyncOptions }
    $g = $script:SyncOpt
    $branch = $Repo.Branch
    if (-not $branch) { $branch = $g.Branch }
    $include = @($Repo.Include)
    if ($include.Count -eq 0) { $include = @($g.Include) }
    $maxMB = $Repo.MaxFileSizeMB
    if ($null -eq $maxMB) { $maxMB = $g.MaxFileSizeMB }
    $mirror = $Repo.MirrorMode
    if ($null -eq $mirror) { $mirror = $g.MirrorMode }
    return [ordered]@{
        Token           = $g.Token
        Proxy           = $g.Proxy
        Mirror          = $g.Mirror
        Branch          = $branch
        Include         = $include
        MaxFileSizeMB   = [int]$maxMB
        MirrorMode      = [bool]$mirror
        ConfirmBeforeSync = $g.ConfirmBeforeSync
        Excludes        = @(@(Get-Excludes) + @($Repo.Excludes))
    }
}

# 日志里区分不同上游用的短标签
function Get-RepoTag($Repo) {
    if ($Repo.TargetDir) { return $Repo.TargetDir }
    return '根目录'
}

# 统一的 git 调用入口：自动附加代理与 Token。
# Token 通过 -c http.<url>.extraheader 临时注入，既不写进 remote 地址，也不会落到磁盘。
function Invoke-Git {
    param([string[]]$GitArgs, [string]$WorkDir)
    $pre = @()
    $o = $script:SyncOpt
    if ($o) {
        if ($o.Proxy) { $pre += @('-c', "http.proxy=$($o.Proxy)", '-c', "https.proxy=$($o.Proxy)") }
        if ($o.Token) {
            $b64 = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes("x-access-token:$($o.Token)"))
            $pre += @('-c', "http.https://github.com/.extraheader=AUTHORIZATION: basic $b64")
        }
    }
    $all = @($pre)
    if ($WorkDir) { $all += @('-C', $WorkDir) }
    $all += $GitArgs
    & git @all
}

# 判断相对路径是否命中排除规则（全局规则 + 该仓库自己的规则）：
#   整条路径通配（build\*）/ 文件名通配（*.log）/ 目录名整体跳过（node_modules）
function Test-Excluded([string]$Rel, [string[]]$Patterns) {
    $pats = @($Patterns)
    if ($pats.Count -eq 0) { return $false }
    $relN = $Rel.Replace('/', '\')
    $name = Split-Path $relN -Leaf
    foreach ($p in $pats) {
        $pat = ([string]$p).Trim().Replace('/', '\').Trim('\')
        if ($pat -eq '') { continue }
        if ($relN -like $pat -or $relN -like "$pat\*" -or $name -like $pat) { return $true }
        foreach ($seg in $relN.Split('\')) { if ($seg -eq $pat) { return $true } }
    }
    return $false
}

# 解析配置；缺项时在控制台询问（-NonInteractive 则用默认值，不询问）
function Resolve-Config([switch]$NonInteractive) {
    $config = Read-Config
    if ($script:IntervalMinutes -le 0) {
        if ($config -and $config.IntervalMinutes) { $script:IntervalMinutes = [int]$config.IntervalMinutes }
        elseif ($config -and $config.IntervalHours) { $script:IntervalMinutes = [int]$config.IntervalHours * 60 }
    }

    $repos = Get-Upstreams
    $needAsk = ($repos.Count -eq 0) -or ($script:IntervalMinutes -le 0)
    if ($needAsk -and ($DryRun -or $PreviewJson -or $NonInteractive)) {
        if ($repos.Count -eq 0) {
            $script:RepoUrl = $DefaultRepo
            $repos.Add((New-RepoEntry $DefaultRepo $null))
        }
        if ($script:IntervalMinutes -le 0) { $script:IntervalMinutes = 720 }
        return $true
    }
    if ($needAsk) {
        Write-Host '===== 首次运行，请先设置同步配置 =====' -ForegroundColor Cyan
        if ($repos.Count -eq 0) {
            $url = ''
            while (-not (Test-RepoUrl $url)) {
                $input1 = Read-Host '请输入要同步的 GitHub 仓库地址（格式：https://github.com/用户名/仓库名）'
                $url = $input1.Trim()
                if ($url -eq '') {
                    Write-Host '仓库地址不能为空，请重新输入。' -ForegroundColor Yellow
                } elseif (-not (Test-RepoUrl $url)) {
                    Write-Host "仓库地址格式不正确，必须形如 https://github.com/用户名/仓库名（可用 .git 结尾）。当前输入：$url" -ForegroundColor Yellow
                }
            }
            $repos.Add((New-RepoEntry $url $null))
            $dir = (Read-Host '同步到哪个子目录？留空表示本工具目录').Trim()
            try { $repos[$repos.Count - 1]['TargetDir'] = ConvertTo-TargetDir $dir } catch { Write-Host $_.Exception.Message -ForegroundColor Yellow }
        }
        while ($script:IntervalMinutes -le 0) {
            $input2 = Read-Host '多久同步一次？请输入分钟数'
            $m = 0
            if ([int]::TryParse($input2.Trim(), [ref]$m) -and $m -gt 0) { $script:IntervalMinutes = $m; break }
            Write-Host '请输入大于 0 的整数分钟数。' -ForegroundColor Yellow
        }
        Save-Config @{ Repos = (ConvertTo-RepoConfigArray $repos); IntervalMinutes = $script:IntervalMinutes }
        Write-Host "配置已保存到 $ConfigFile，之后启动不再询问。" -ForegroundColor Green
    }
    if ($script:IntervalMinutes -le 0) { $script:IntervalMinutes = 720 }
    return $true
}

# 缓存目录按仓库地址区分，换仓库时不会误用旧缓存
# 缓存放在 LOCALAPPDATA：TEMP 会被清理软件清空，导致每次都要重新 clone 整个仓库
function Get-CacheDir([string]$RepoHash) {
    $base = Join-Path $env:LOCALAPPDATA 'InfiniteGithubUpstreamSync\cache'
    if (-not (Test-Path -LiteralPath $base)) { New-Item -ItemType Directory -Path $base -Force | Out-Null }
    $dir = Join-Path $base ('upstream-' + $RepoHash)
    # 从旧版 TEMP 位置迁移一次，避免升级后重新 clone
    if (-not (Test-Path -LiteralPath (Join-Path $dir '.git'))) {
        $legacy = Join-Path $env:TEMP ('HungerCat-upstream-cache-' + $RepoHash)
        if (Test-Path -LiteralPath (Join-Path $legacy '.git')) {
            try { Move-Item -LiteralPath $legacy -Destination $dir -Force } catch {}
        }
    }
    return $dir
}

# 每个上游一份「上次同步的文件清单」，镜像模式靠它判断"上游删了哪些文件"。
# 多仓库共用一个清单会互相把对方的文件判成"已删除"，所以按「仓库地址 + 目标子目录」分开存
# （同一个仓库配两次、同步到不同目录时也不会互相干扰）。
function Get-ManifestPath([string]$Url, [string]$TargetDir) {
    return (Join-Path $Root ('.ifghus-manifest-' + (Get-RepoHash ($Url + '|' + $TargetDir)) + '.json'))
}

# ============================================================================
# 同步内核
# ============================================================================
function Write-Log([string]$msg, [string]$color = 'Gray') {
    $line = '[{0}] {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $msg
    if (-not $script:QuietLog) { Write-Host $line -ForegroundColor $color }
    try {
        # 超过 1MB 就轮转一份（sync-upstream.log.1），避免日志无限膨胀
        if ((Test-Path -LiteralPath $LogFile) -and (Get-Item -LiteralPath $LogFile).Length -gt 1MB) {
            Move-Item -LiteralPath $LogFile -Destination ($LogFile + '.1') -Force
        }
        Add-Content -LiteralPath $LogFile -Value $line -Encoding UTF8
    } catch {}
}

# 托盘是隐藏运行的，出错时没有控制台可见，单独记一份错误日志便于排查
function Write-TrayError([string]$msg) {
    try {
        Add-Content -LiteralPath (Join-Path $Root 'InfiniteGithubUpstreamSync-error.log') `
            -Value ('[{0}] {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $msg) -Encoding UTF8
    } catch {}
}

# 更新指定上游仓库的本地缓存，返回缓存目录完整路径
function Update-UpstreamCache([string]$Url, $Opt) {
    $CacheDir = Get-CacheDir (Get-RepoHash $Url)
    # marker 放进 .git 内部，避免它被同步扫描当成上游文件复制到本地目录
    $marker = Join-Path $CacheDir '.git\ifghus-mirror'
    $ok = $false

    if (Test-Path -LiteralPath (Join-Path $CacheDir '.git')) {
        # 镜像前缀改了：缓存里的 remote 还是旧地址，删掉重建才能生效
        $stored = ''
        if (Test-Path -LiteralPath $marker) {
            $stored = [string](Get-Content -LiteralPath $marker -Raw -ErrorAction SilentlyContinue)
            $stored = $stored.Trim()
        }
        if ($Opt.Mirror -ne '' -and $stored -ne $Opt.Mirror) {
            Write-Log '检测到镜像源变更，正在重建缓存...' 'Yellow'
            Remove-Item -LiteralPath $CacheDir -Recurse -Force -ErrorAction SilentlyContinue
        } else {
            Invoke-Git @('fetch', 'origin', '--quiet') $CacheDir 2>$null | Out-Null
            if ($LASTEXITCODE -eq 0) {
                $pullArgs = @('pull', '--ff-only', '--quiet')
                if ($Opt.Branch) { $pullArgs += @('origin', $Opt.Branch) }
                Invoke-Git $pullArgs $CacheDir 2>$null | Out-Null
                if ($LASTEXITCODE -eq 0) { $ok = $true }
            }
        }
    }
    if (-not $ok) {
        if (Test-Path -LiteralPath $CacheDir) { Remove-Item -LiteralPath $CacheDir -Recurse -Force -ErrorAction SilentlyContinue }
        Write-Log ('正在克隆到缓存：' + $Url) 'Cyan'
        $cloneUrl = $Url
        if ($Opt.Mirror) { $cloneUrl = $Opt.Mirror + $Url }
        $cloneArgs = @('clone', '--depth', '1', '--quiet')
        if ($Opt.Branch) { $cloneArgs += @('--branch', $Opt.Branch) }
        $cloneArgs += @($cloneUrl, $CacheDir)
        Invoke-Git $cloneArgs 2>$null | Out-Null
        if ($LASTEXITCODE -ne 0) {
            if ($Opt.Branch) { throw "git clone 失败：分支 '$($Opt.Branch)' 可能不存在，或网络/代理无法访问 GitHub" }
            throw 'git clone 失败，请检查网络连接或仓库地址'
        }
        try { Set-Content -LiteralPath $marker -Value $Opt.Mirror -Encoding UTF8 } catch {}
    }
    return (Get-Item -LiteralPath $CacheDir).FullName
}

# 同步单个上游仓库，返回本次统计
function Invoke-SyncRepo($Repo) {
    $o = Get-RepoOptions $Repo
    if (-not (Test-RepoUrl $Repo.Url)) { throw "仓库地址格式不正确：$($Repo.Url)" }

    # 多仓库时日志加前缀，单仓库保持原来的干净输出
    $tag = ''
    if ($script:UpstreamCount -gt 1) { $tag = '[' + (Get-RepoTag $Repo) + '] ' }

    $dstRoot = $Root
    if ($Repo.TargetDir) {
        # 不在同步前就建目录：仓库同步失败时不该在本地留下空目录（写文件时会自动建父目录）
        $dstRoot = Join-Path $Root ($Repo.TargetDir.Replace('/', '\'))
    }

    Write-Log ($tag + '开始同步 ' + $Repo.Url + $(if ($o.Branch) { '（分支 ' + $o.Branch + '）' } else { '' })) 'Cyan'
    $cacheDir = Update-UpstreamCache $Repo.Url $o

    $srcLen    = $cacheDir.TrimEnd('\').Length
    $gitDir    = (Join-Path $cacheDir '.git') + '\'
    $stats     = @{ Overwrite = 0; New = 0; Same = 0; Skipped = 0; Oversize = 0; Deleted = 0 }
    $manifestPath = Get-ManifestPath $Repo.Url $Repo.TargetDir
    $currentManifest = New-Object System.Collections.Generic.List[string]

    $maxBytes = 0
    if ($o.MaxFileSizeMB -gt 0) { $maxBytes = [long]$o.MaxFileSizeMB * 1MB }

    # 覆盖和删除共用同一个时间戳备份目录（多个仓库共用一轮备份目录）
    $ensureBackup = {
        if (-not $script:backupDir -and -not $script:PreviewMode) {
            $script:backupDir = Join-Path $BackupRoot (Get-Date -Format 'yyyyMMdd-HHmmss')
        }
        return $script:backupDir
    }

    Get-ChildItem -LiteralPath $cacheDir -Recurse -File -Force | Where-Object {
        -not $_.FullName.StartsWith($gitDir, [StringComparison]::OrdinalIgnoreCase)
    } | ForEach-Object {
        $rel = $_.FullName.Substring($srcLen + 1)
        $relSlash = $rel.Replace('\', '/')
        $currentManifest.Add($relSlash)

        # 命中排除规则的上游文件：不覆盖、不新增，原样保留本地文件
        if (Test-Excluded $rel $o.Excludes) { $stats.Skipped++; return }

        # 配置了 IncludePaths 时只同步命中的子路径
        if ($o.Include.Count -gt 0) {
            $hit = $false
            foreach ($inc in $o.Include) {
                if ($relSlash -eq $inc -or $relSlash.StartsWith($inc + '/', [StringComparison]::OrdinalIgnoreCase)) { $hit = $true; break }
            }
            if (-not $hit) { $stats.Skipped++; return }
        }

        # 超过体积上限的文件直接跳过，避免把大文件拉下来
        if ($maxBytes -gt 0 -and $_.Length -gt $maxBytes) {
            $stats.Oversize++
            Write-Log ($tag + "跳过(超出体积上限): $rel") 'DarkYellow'
            return
        }

        $dst = Join-Path $dstRoot $rel

        if (Test-Path -LiteralPath $dst) {
            $dstItem = Get-Item -LiteralPath $dst -Force
            $same = ($_.Length -eq $dstItem.Length)
            # 大小相同且修改时间也相同，就直接认定内容一致，省掉两次 SHA1 计算
            if ($same -and $_.LastWriteTimeUtc -ne $dstItem.LastWriteTimeUtc) {
                $h1 = (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA1).Hash
                $h2 = (Get-FileHash -LiteralPath $dst -Algorithm SHA1).Hash
                $same = ($h1 -eq $h2)
            }
            if ($same) {
                $stats.Same++
            } else {
                $stats.Overwrite++
                Write-Log ($tag + "覆盖: $rel") 'Yellow'
                if (-not $script:PreviewMode) {
                    $bd = & $ensureBackup
                    $bk = Join-Path $bd $rel
                    New-Item -ItemType Directory -Path (Split-Path $bk -Parent) -Force | Out-Null
                    Copy-Item -LiteralPath $dst -Destination $bk -Force
                    Copy-Item -LiteralPath $_.FullName -Destination $dst -Force
                }
            }
        } else {
            $stats.New++
            Write-Log ($tag + "新增: $rel") 'Green'
            if (-not $script:PreviewMode) {
                New-Item -ItemType Directory -Path (Split-Path $dst -Parent) -Force | Out-Null
                Copy-Item -LiteralPath $_.FullName -Destination $dst -Force
            }
        }
    }

    # 镜像模式：上次同步有、这次上游已经没有的文件，本地也删掉（仍然先进备份）
    if ($o.MirrorMode) {
        # 老版本的清单只有一个 .ifghus-manifest.json，只有一个上游时先接管过来，
        # 否则升级后的第一次镜像同步会漏掉"上游已删除"的文件
        $legacyManifest = Join-Path $Root '.ifghus-manifest.json'
        if (-not (Test-Path -LiteralPath $manifestPath) -and $script:UpstreamCount -eq 1 -and -not $Repo.TargetDir -and
            (Test-Path -LiteralPath $legacyManifest)) {
            try { Copy-Item -LiteralPath $legacyManifest -Destination $manifestPath -Force } catch {}
        }
        if (Test-Path -LiteralPath $manifestPath) {
            # 注意：ConvertFrom-Json 返回的是"一个数组对象"，直接 @(...) 包一层会变成
            # "数组套数组"，foreach 只拿到整个数组，镜像删除会静默失效（1.1.0 的老 bug）。
            # 所以这里逐个展开成字符串列表。
            $old = @()
            try {
                $parsed = ConvertFrom-Json (Get-Content -LiteralPath $manifestPath -Raw -Encoding UTF8)
                foreach ($p in $parsed) { if ($p) { $old += [string]$p } }
            } catch { $old = @() }
            $nowSet = @{}
            foreach ($m in $currentManifest) { $nowSet[$m] = $true }
            foreach ($relSlash in $old) {
                if (-not $relSlash) { continue }
                if ($nowSet.ContainsKey($relSlash)) { continue }
                $rel = ([string]$relSlash).Replace('/', '\')
                if (Test-Excluded $rel $o.Excludes) { continue }
                $dst = Join-Path $dstRoot $rel
                if (-not (Test-Path -LiteralPath $dst)) { continue }
                $stats.Deleted++
                Write-Log ($tag + "删除(上游已移除): $rel") 'DarkRed'
                if (-not $script:PreviewMode) {
                    $bd = & $ensureBackup
                    $bk = Join-Path $bd $rel
                    New-Item -ItemType Directory -Path (Split-Path $bk -Parent) -Force | Out-Null
                    Copy-Item -LiteralPath $dst -Destination $bk -Force
                    Remove-Item -LiteralPath $dst -Force
                }
            }
        }
    }

    $summary = "覆盖 {0} 个，新增 {1} 个，无变化 {2} 个，排除 {3} 个" -f $stats.Overwrite, $stats.New, $stats.Same, $stats.Skipped
    if ($stats.Oversize -gt 0) { $summary += "，超大跳过 $($stats.Oversize) 个" }
    if ($stats.Deleted -gt 0) { $summary += "，删除 $($stats.Deleted) 个" }

    if ($script:PreviewMode) {
        Write-Log ($tag + '[试运行] ' + $summary + '（未做任何实际修改）') 'Magenta'
    } else {
        Write-Log ($tag + '同步完成：' + $summary) 'Cyan'
        # 记录本仓库本次的上游文件清单，供下一次镜像模式判断"哪些文件被上游删掉了"
        try { $currentManifest | ConvertTo-Json | Set-Content -LiteralPath $manifestPath -Encoding UTF8 } catch {}
    }
    return $stats
}

# 同步全部上游仓库：单个仓库失败不影响其他仓库，最后统一汇总
function Invoke-Sync {
    # PreviewJson 与 DryRun 一样只预演、绝不落盘
    $script:PreviewMode = [bool]$DryRun -or [bool]$PreviewJson
    $repos = Get-EnabledUpstreams
    if ($repos.Count -eq 0) { throw '没有可同步的上游仓库，请先在配置的 Repos 或菜单 11 里添加一个' }
    $script:UpstreamCount = $repos.Count
    $script:backupDir = $null
    $script:syncHadError = $false

    $total = @{ Overwrite = 0; New = 0; Same = 0; Skipped = 0; Oversize = 0; Deleted = 0; Fail = 0 }
    foreach ($r in $repos) {
        try {
            $st = Invoke-SyncRepo $r
            foreach ($k in @('Overwrite', 'New', 'Same', 'Skipped', 'Oversize', 'Deleted')) {
                $total[$k] = [int]$total[$k] + [int]$st[$k]
            }
        } catch {
            $total.Fail++
            $script:syncHadError = $true
            Write-Log ('[' + (Get-RepoTag $r) + '] 同步失败：' + $_.Exception.Message + '（' + $r.Url + '）') 'Red'
        }
    }

    $summary = "覆盖 {0} 个，新增 {1} 个，无变化 {2} 个，排除 {3} 个" -f $total.Overwrite, $total.New, $total.Same, $total.Skipped
    if ($total.Oversize -gt 0) { $summary += "，超大跳过 $($total.Oversize) 个" }
    if ($total.Deleted -gt 0) { $summary += "，删除 $($total.Deleted) 个" }
    if ($total.Fail -gt 0) { $summary += "，失败 $($total.Fail) 个仓库" }
    if ($repos.Count -gt 1) { $summary = "共 $($repos.Count) 个上游仓库：" + $summary }

    if ($script:PreviewMode) {
        Write-Log ('[试运行] ' + $summary + '（未做任何实际修改）') 'Magenta'
    } else {
        Write-Log ('同步完成：' + $summary) 'Cyan'
        if ($script:backupDir) { Write-Log "旧文件已备份到: $($script:backupDir)" 'Cyan' }
        if (Test-Path -LiteralPath $BackupRoot) {
            Get-ChildItem -LiteralPath $BackupRoot -Directory | Sort-Object Name -Descending |
                Select-Object -Skip 10 | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    if ($PreviewJson) {
        [pscustomobject]@{
            Repos = $repos.Count
            Overwrite = $total.Overwrite; New = $total.New; Same = $total.Same
            Skipped = $total.Skipped; Oversize = $total.Oversize; Deleted = $total.Deleted
            Failed = $total.Fail
        } | ConvertTo-Json -Compress | Write-Output
    }
}

function Invoke-SyncOnce {
    Resolve-Config -NonInteractive | Out-Null
    $script:SyncOpt = Get-SyncOptions
    $repos = Get-Upstreams
    Write-Log "===== 自动同步启动 ===== 上游 $($repos.Count) 个，间隔 $($script:IntervalMinutes) 分钟$(if ($DryRun) { ' [试运行模式]' })" 'Cyan'
    foreach ($r in $repos) {
        Write-Log ('  · ' + $(if ($r.Enabled) { '' } else { '[已停用] ' }) + $r.Url + ' → ' +
            $(if ($r.TargetDir) { $r.TargetDir } else { '根目录' }) +
            $(if ($r.Branch) { '（分支 ' + $r.Branch + '）' } else { '' })) 'DarkGray'
    }
    try {
        Invoke-Sync
    } catch {
        Write-Log ('出错: ' + $_.Exception.Message) 'Red'
        if ($PreviewJson) { Write-Output '{}' }
        # 以前异常被吞掉导致退出码永远是 0，托盘据此无法判断失败，这里显式返回非 0
        exit 1
    }
    # 任一仓库失败同样算失败，托盘会走 1/5/15 分钟退避重试
    if ($script:syncHadError) { exit 1 }
}

# ============================================================================
# 检测更新：① 上游仓库是否有新提交  ② 本工具自身是否有新版本
# ============================================================================
function Get-ToolRepoUrl {
    # 内置固定值，不通过配置/界面暴露，避免用户改坏导致更新失败
    return $ToolRepo
}

# 把 "v1.2.3-dev1" 这类 tag 解析成可比较的版本号
function ConvertTo-VersionNum([string]$v) {
    if ([string]::IsNullOrWhiteSpace($v)) { return $null }
    $m = [regex]::Match(($v.Trim() -replace '^[vV]', ''), '\d+(\.\d+){0,3}')
    if (-not $m.Success) { return $null }
    try { return [version]$m.Value } catch { return $null }
}

# 只 fetch 不 pull：检查某个上游仓库是否比本地缓存新
function Test-UpstreamUpdate([string]$Url, $Opt) {
    $r = @{ Error = ''; Files = @(); Branch = ''; Url = $Url; Tag = '' }
    $o = $Opt
    if (-not $o) { $o = $script:SyncOpt }
    $cache = Get-CacheDir (Get-RepoHash $Url)
    if (-not (Test-Path -LiteralPath (Join-Path $cache '.git'))) {
        $r.Error = '本地还没有同步缓存，请先同步一次再检测'
        return $r
    }
    Invoke-Git @('fetch', 'origin', '--quiet') $cache 2>$null | Out-Null
    if ($LASTEXITCODE -ne 0) { $r.Error = '无法连接 GitHub（fetch 失败，请检查网络或代理）'; return $r }
    if ($o.Branch) {
        $r.Branch = $o.Branch
    } else {
        $r.Branch = (Invoke-Git @('rev-parse', '--abbrev-ref', 'HEAD') $cache).Trim()
        if ($r.Branch -eq 'HEAD' -or $r.Branch -eq '') { $r.Branch = 'main' }   # 极端情况（detached）
    }
    $local  = (Invoke-Git @('rev-parse', 'HEAD') $cache).Trim()
    $remote = (Invoke-Git @('rev-parse', "origin/$($r.Branch)") $cache 2>$null).Trim()
    if (-not $remote) { $r.Error = "找不到远程分支 origin/$($r.Branch)"; return $r }
    if ($local -eq $remote) { return $r }
    $r.Files = @(Invoke-Git @('diff', '--name-only', $local, $remote) $cache 2>$null | Where-Object { $_ -ne '' })
    return $r
}

# 逐个上游检测，返回数组；每项带 Tag（目标子目录）便于界面展示
function Get-UpstreamUpdateReport {
    if (-not $script:SyncOpt) { $script:SyncOpt = Get-SyncOptions }
    $out = @()
    foreach ($r in (Get-EnabledUpstreams)) {
        $u = Test-UpstreamUpdate $r.Url (Get-RepoOptions $r)
        $u.Tag = Get-RepoTag $r
        $out += $u
    }
    return , $out
}

# 查本工具在 GitHub 上的最新 release / tag，并与 $ToolVersion 比较
function Test-ToolUpdate {
    $r = @{ Error = ''; Latest = ''; Url = ''; HasNew = $false }
    $url = Get-ToolRepoUrl
    if (-not (Test-RepoUrl $url)) { $r.Error = "内置更新源格式不正确：$url"; return $r }

    $slug = $url.Trim().TrimEnd('/') -replace '^https://github\.com/', '' -replace '\.git$', ''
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

# 控制台展示检测结果（菜单选项 9）
function Invoke-CheckUpdate {
    Resolve-Config -NonInteractive | Out-Null
    $script:SyncOpt = Get-SyncOptions
    Write-Host ''
    Write-Host ('本工具版本：' + $ToolVersion) -ForegroundColor DarkGray

    $report = @(Get-UpstreamUpdateReport)
    $multi = ($report.Count -gt 1)
    $nUpd = 0
    foreach ($u in $report) {
        if ($multi) { Write-Host ('上游仓库 [' + $u.Tag + '] ' + $u.Url + '：') -NoNewline }
        else { Write-Host '上游仓库：' -NoNewline }
        if ($u.Error) { Write-Host $u.Error -ForegroundColor Yellow }
        elseif ($u.Files.Count -eq 0) { Write-Host '已是最新，没有新提交。' -ForegroundColor Green }
        else {
            $nUpd++
            Write-Host ('有更新，' + $u.Files.Count + ' 个文件将变化（分支 ' + $u.Branch + '）。') -ForegroundColor Yellow
            $u.Files | Select-Object -First 5 | ForEach-Object { Write-Host "    $_" }
            if ($u.Files.Count -gt 5) { Write-Host ("    ……其余 {0} 个" -f ($u.Files.Count - 5)) }
        }
    }

    Write-Host '工具更新：' -NoNewline
    $t = Test-ToolUpdate
    if ($t.Error) { Write-Host $t.Error -ForegroundColor DarkGray }
    elseif ($t.HasNew) {
        Write-Host ('发现新版本 ' + $t.Latest + '（当前 ' + $ToolVersion + '）') -ForegroundColor Cyan
        Write-Host ('    下载页：' + $t.Url)
    } else {
        Write-Host ('已是最新（' + $t.Latest + '）') -ForegroundColor Green
    }

    $sum = '上游：' + $(if ($nUpd -eq 0) { '已是最新' } else { "$nUpd 个仓库有更新" }) +
        '；工具：' + $(if ($t.Error) { '未配置/不可用' } elseif ($t.HasNew) { "发现新版 $($t.Latest)" } else { '已是最新' })
    Write-Log ('检测更新 —— ' + $sum) 'DarkGray'
    return $t
}

# 把下载到临时目录的脚本里的版本号改成 tag 值（tag 是权威版本，避免脚本里写死的旧版本号）
function Set-ScriptVersion([string]$Path, [string]$Version) {
    $txt = [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
    $new = [regex]::Replace($txt, '^\$ToolVersion = ''[^'']*''', {
            param($m) '$ToolVersion = ''' + $Version + ''''
        }, 'Multiline')
    if ($new -ne $txt) { [System.IO.File]::WriteAllText($Path, $new, (New-Object System.Text.UTF8Encoding $true)) }
}

# 工具自我更新：从工具仓库对应 tag 下载各文件 → 校验 → 备份 → 替换 → 重启托盘
# 返回 @{ Ok=bool; Msg=string }
function Invoke-ToolUpdate {
    $t = Test-ToolUpdate
    if ($t.Error) { return @{ Ok = $false; Msg = '无法检查更新：' + $t.Error } }
    if (-not $t.HasNew) { return @{ Ok = $false; Msg = '已是最新版本（' + $t.Latest + '），无需更新' } }

    $slug = (Get-ToolRepoUrl).Trim().TrimEnd('/') -replace '^https://github\.com/', '' -replace '\.git$', ''
    $tag = $t.Latest
    $ver = ([string]$tag).TrimStart('v', 'V')
    $ts = Get-Date -Format 'yyyyMMdd-HHmmss'
    $tmp = Join-Path $env:TEMP ('igus-update-' + $ts)
    New-Item -ItemType Directory -Path $tmp -Force | Out-Null

    # 1) 先全部下载到临时目录并校验，任何一个不合规都不动本地文件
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
        return @{ Ok = $false; Msg = '未能下载到主脚本，已放弃更新（可能 tag 与仓库文件不一致）。失败项：' + ($fail -join '、') }
    }

    # 2) 备份现有文件
    $backup = Join-Path $Root ('.sync-script-backup\pre-selfupdate-' + $ts)
    New-Item -ItemType Directory -Path $backup -Force | Out-Null
    foreach ($f in $got) {
        $cur = Join-Path $Root $f
        if (Test-Path -LiteralPath $cur) { Copy-Item -LiteralPath $cur -Destination (Join-Path $backup $f) -Force }
    }

    # 3) 替换；中途失败则回滚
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

    # 4) 托盘在跑就重启它，让新代码生效
    $restarted = Restart-TrayIfRunning

    $msg = '已更新到 ' + $tag + '（本地版本号已同步为 ' + $ver + '），替换 ' + $got.Count + ' 个文件：' + ($got -join '、')
    if ($fail.Count -gt 0) { $msg += '；未获取：' + ($fail -join '、') }
    if ($restarted) { $msg += '；托盘已重启' }
    $msg += '；原文件备份在 ' + $backup
    Write-Log ('工具更新 —— ' + $msg) 'Cyan'
    return @{ Ok = $true; Msg = $msg }
}

# ============================================================================
# 进程 / 自启
# ============================================================================
function Get-SyncProcess {
    Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" -ErrorAction SilentlyContinue |
        Where-Object { $_.ProcessId -ne $PID -and $_.CommandLine -and $_.CommandLine -like '*InfiniteGithubUpstreamSync.ps1*' }
}

# 仅托盘常驻进程（排除 -Once 一次性同步、-Menu 菜单、-GUI 窗口）
function Get-TrayProcess {
    @(Get-SyncProcess | Where-Object {
            $_.CommandLine -notlike '*-Once*' -and $_.CommandLine -notlike '*-Menu*' -and $_.CommandLine -notlike '*-GUI*'
        })
}

function Test-Autostart { [bool](Get-ItemProperty -Path $RunKey -Name $RunValue -ErrorAction SilentlyContinue) }

# 托盘在运行就重启（更新完代码后用），返回是否重启了
function Restart-TrayIfRunning {
    $procs = Get-TrayProcess
    if (-not $procs -or $procs.Count -eq 0) { return $false }
    foreach ($p in $procs) { Stop-Process -Id $p.ProcessId -Force -ErrorAction SilentlyContinue }
    Start-Sleep -Milliseconds 900
    if (Test-Path -LiteralPath $VbsPath) {
        Start-Process -FilePath (Join-Path $env:WINDIR 'explorer.exe') -ArgumentList ('"' + $VbsPath + '"')
    } else {
        Start-Process -FilePath 'powershell.exe' -WindowStyle Hidden -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -File "{0}"' -f $PSCommandPath)
    }
    return $true
}

function Show-Status {
    $procs = Get-TrayProcess
    Write-Host ('程序进程: ' + $(if ($procs) { "运行中（PID $($procs.ProcessId -join ', ')）" } else { '未运行' }))
    Write-Host ('开机自启: ' + $(if (Test-Autostart) { '已设置' } else { '未设置' }))
    $repos = Get-Upstreams
    Write-Host ('上游仓库: ' + $repos.Count + ' 个')
    foreach ($r in $repos) {
        $line = '  · ' + $r.Url + '  →  ' + $(if ($r.TargetDir) { $r.TargetDir } else { '根目录' })
        if ($r.Branch) { $line += '    分支: ' + $r.Branch }
        if (-not $r.Enabled) { $line += '    [已停用]' }
        Write-Host $line
    }
    Write-Host ('同步间隔: ' + (Get-IntervalMinutes) + ' 分钟')
    $o = Get-SyncOptions
    Write-Host ('默认分支: ' + $(if ($o.Branch) { $o.Branch } else { '（仓库默认）' }) +
        '    镜像: ' + $(if ($o.Mirror) { $o.Mirror } else { '（无）' }) +
        '    代理: ' + $(if ($o.Proxy) { $o.Proxy } else { '（无）' }))
    Write-Host ('Token: ' + $(if ($o.Token) { '已配置' } else { '未配置' }) +
        '    镜像模式: ' + $(if ($o.MirrorMode) { '开' } else { '关' }) +
        '    同步前确认: ' + $(if ($o.ConfirmBeforeSync) { '开' } else { '关' }))
    $ex = Get-Excludes
    Write-Host ('全局排除规则: ' + $(if ($ex.Count -gt 0) { ($ex -join ', ') } else { '（无）' }))
    foreach ($r in $repos) {
        $re = @($r.Excludes)
        if ($re.Count -gt 0) { Write-Host ('  · ' + (Get-RepoTag $r) + ' 专属排除: ' + ($re -join ', ')) }
    }
    if ($o.Include.Count -gt 0) { Write-Host ('只同步子路径: ' + ($o.Include -join ', ')) }
    if ($o.MaxFileSizeMB -gt 0) { Write-Host ('单文件上限: ' + $o.MaxFileSizeMB + ' MB') }
    if (Test-Path -LiteralPath $LogFile) {
        Write-Host '最近日志:'
        Get-Content -LiteralPath $LogFile -Tail 3 | ForEach-Object { Write-Host "  $_" }
    }
}

function Install-Autostart {
    if (-not (Test-Path -LiteralPath $ConfigFile)) {
        Write-Host '首次使用，先完成设置（会立即同步一次）...' -ForegroundColor Cyan
        Resolve-Config | Out-Null
        $script:SyncOpt = Get-SyncOptions
        Write-Log "===== 自动同步启动 ===== 上游 $((Get-Upstreams).Count) 个，间隔 $($script:IntervalMinutes) 分钟" 'Cyan'
        try { Invoke-Sync } catch { Write-Log ('出错: ' + $_.Exception.Message) 'Red' }
        if (-not (Test-Path -LiteralPath $ConfigFile)) { throw '首次设置未完成（未生成配置文件）' }
    }
    $vbs = @"
' 由 InfiniteGithubUpstreamSync.ps1 自动生成，请勿手动修改
Set sh = CreateObject("WScript.Shell")
sh.Run "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File ""$PSCommandPath""", 0, False
"@
    [System.IO.File]::WriteAllText($VbsPath, $vbs, [System.Text.Encoding]::Default)
    if (-not (Test-Path -LiteralPath $RunKey)) { New-Item -Path $RunKey -Force | Out-Null }
    Set-ItemProperty -Path $RunKey -Name $RunValue -Value ('wscript.exe //B //Nologo "{0}"' -f $VbsPath)
    Write-Host "已设置开机自启（$RunValue）。" -ForegroundColor Green

    if (Get-ScheduledTask -TaskName 'HungerCat-Upstream-Sync' -ErrorAction SilentlyContinue) {
        Unregister-ScheduledTask -TaskName 'HungerCat-Upstream-Sync' -Confirm:$false
        Write-Host '已移除旧的计划任务，改由本程序接管。' -ForegroundColor Yellow
    }
    foreach ($old in @('sync-hidden.vbs', 'tray-hidden.vbs', 'InfiniteGithubUpstreamSync-hidden.vbs.old')) {
        $p = Join-Path $Root $old
        if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Force }
    }

    $tray = Get-TrayProcess
    if (-not $tray) {
        Start-Process -FilePath 'wscript.exe' -ArgumentList ('//B //Nologo "{0}"' -f $VbsPath)
    }
    Write-Host ('InfiniteGithubUpstreamSync 已启动，间隔 ' + (Get-IntervalMinutes) + ' 分钟。右键托盘图标即可操作。') -ForegroundColor Cyan
}

function Remove-Autostart {
    Get-SyncProcess | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
    Remove-ItemProperty -Path $RunKey -Name $RunValue -ErrorAction SilentlyContinue
    if (Test-Path -LiteralPath $VbsPath) { Remove-Item -LiteralPath $VbsPath -Force }
    Write-Host '已停止 InfiniteGithubUpstreamSync，并取消开机自启。' -ForegroundColor Green
}

function Open-LiveLog {
    Start-Process -FilePath 'powershell.exe' -ArgumentList (
        '-NoExit -NoProfile -Command "Get-Content -LiteralPath ''{0}'' -Wait -Tail 40"' -f $LogFile)
}

# ============================================================================
# 命令行版：排除规则管理（菜单选项 7）
# ============================================================================
function Edit-Excludes {
    while ($true) {
        $ex = Get-Excludes
        Write-Host ''
        Write-Host '----- 全局排除规则（命中的上游文件不会被同步） -----' -ForegroundColor Cyan
        if ($ex.Count -eq 0) { Write-Host '  （当前为空）' }
        for ($i = 0; $i -lt $ex.Count; $i++) { Write-Host ("  [{0}] {1}" -f ($i + 1), $ex[$i]) }
        Write-Host '  输入新规则直接添加（如 node_modules、*.log、build\*）；'
        Write-Host '  输入 del 序号 删除（如 del 2）；输入 0 返回。'
        $in = (Read-Host '排除规则操作').Trim()
        if ($in -eq '0') { return }
        if ($in -match '^del\s+(\d+)$') {
            $idx = [int]$Matches[1] - 1
            if ($idx -ge 0 -and $idx -lt $ex.Count) {
                $keep = @()
                for ($i = 0; $i -lt $ex.Count; $i++) { if ($i -ne $idx) { $keep += $ex[$i] } }
                Save-Config @{ Excludes = $keep }
                Write-Host '已删除。' -ForegroundColor Green
            } else { Write-Host '序号无效。' -ForegroundColor Yellow }
            continue
        }
        if ($in -ne '') {
            Save-Config @{ Excludes = (@($ex) + $in) }
            Write-Host "已添加排除规则：$in（下次同步生效）" -ForegroundColor Green
        }
    }
}

# ============================================================================
# 命令行版：上游仓库管理（菜单选项 11）
# ============================================================================
function Save-Upstreams($Repos) {
    Save-Config @{ Repos = (ConvertTo-RepoConfigArray $Repos) }
}

function Edit-Upstreams {
    while ($true) {
        $repos = Get-Upstreams
        Write-Host ''
        Write-Host '----- 上游仓库（可配置多个，各自同步到自己的子目录） -----' -ForegroundColor Cyan
        if ($repos.Count -eq 0) { Write-Host '  （当前为空）' }
        for ($i = 0; $i -lt $repos.Count; $i++) {
            $r = $repos[$i]
            Write-Host ("  [{0}] {1}" -f ($i + 1), $r.Url)
            Write-Host ('      → ' + $(if ($r.TargetDir) { $r.TargetDir } else { '根目录（本工具目录）' }) +
                '    分支: ' + $(if ($r.Branch) { $r.Branch } else { '（默认）' }) +
                '    状态: ' + $(if ($r.Enabled) { '启用' } else { '已停用' }))
        }
        Write-Host '  add                     新增一个上游仓库'
        Write-Host '  del 序号                删除（如 del 1）'
        Write-Host '  dir 序号                修改同步目标子目录（如 dir 1）'
        Write-Host '  br 序号                 修改分支（如 br 2）'
        Write-Host '  tg 序号                 启用 / 停用（如 tg 1）'
        Write-Host '  0                       返回上级菜单'
        $in = (Read-Host '上游仓库操作').Trim()
        if ($in -eq '0') { return }

        if ($in -eq 'add') {
            $url = ''
            while (-not (Test-RepoUrl $url)) {
                $url = (Read-Host '仓库地址（https://github.com/用户名/仓库名）').Trim()
                if (-not (Test-RepoUrl $url)) { Write-Host '地址格式不正确，请重新输入。' -ForegroundColor Yellow }
            }
            $dir = (Read-Host '同步到哪个子目录？（留空 = 本工具目录）').Trim()
            try {
                $e = New-RepoEntry $url $null
                $e['TargetDir'] = ConvertTo-TargetDir $dir
                $repos.Add($e)
                Save-Upstreams $repos
                Write-Host '已添加。' -ForegroundColor Green
            } catch { Write-Host $_.Exception.Message -ForegroundColor Yellow }
            continue
        }

        if ($in -match '^(del|dir|br|tg)\s+(\d+)$') {
            $op = $Matches[1]
            $idx = [int]$Matches[2] - 1
            if ($idx -lt 0 -or $idx -ge $repos.Count) { Write-Host '序号无效。' -ForegroundColor Yellow; continue }
            $r = $repos[$idx]
            switch ($op) {
                'del' {
                    $keep = @()
                    for ($i = 0; $i -lt $repos.Count; $i++) { if ($i -ne $idx) { $keep += $repos[$i] } }
                    Save-Upstreams $keep
                    Write-Host '已删除。' -ForegroundColor Green
                }
                'dir' {
                    $dir = (Read-Host '新的目标子目录（留空 = 本工具目录）').Trim()
                    try {
                        $r['TargetDir'] = ConvertTo-TargetDir $dir
                        Save-Upstreams $repos
                        Write-Host '已修改。' -ForegroundColor Green
                    } catch { Write-Host $_.Exception.Message -ForegroundColor Yellow }
                }
                'br' {
                    $br = (Read-Host '新分支（留空 = 用仓库默认分支 / 全局分支）').Trim()
                    $r['Branch'] = $br
                    Save-Upstreams $repos
                    Write-Host '已修改。' -ForegroundColor Green
                }
                'tg' {
                    $r['Enabled'] = (-not $r.Enabled)
                    Save-Upstreams $repos
                    Write-Host ('已' + $(if ($r.Enabled) { '启用' } else { '停用' }) + '。') -ForegroundColor Green
                }
            }
            continue
        }
        Write-Host '无法识别的操作。' -ForegroundColor Yellow
    }
}

# ============================================================================
# 打开 GUI（独立文件，隐藏 PowerShell 窗口启动）
# ============================================================================
function Open-Gui {
    $gui = Join-Path $Root 'InfiniteGithubUpstreamSync-GUI.ps1'
    if (-not (Test-Path -LiteralPath $gui)) {
        throw '未找到 InfiniteGithubUpstreamSync-GUI.ps1，请确认它与主脚本在同一目录。'
    }
    Start-Process -FilePath 'powershell.exe' -WindowStyle Hidden -ArgumentList (
        '-STA -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}"' -f $gui)
}

# ============================================================================
# 模式分派
# ============================================================================
if ($Status) { Show-Status; return }
if ($Exit) {
    $procs = Get-TrayProcess
    if ($procs) {
        $procs | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
        Write-Host '已退出托盘程序（开机自启保持不变）。' -ForegroundColor Green
    } else {
        Write-Host '托盘程序未在运行。' -ForegroundColor Yellow
    }
    return
}
if ($Remove) { Remove-Autostart; return }
if ($Install) { Install-Autostart; return }
if ($PreviewJson) { $script:QuietLog = $true; Invoke-SyncOnce; return }
if ($Once -or $DryRun) { Invoke-SyncOnce; return }
if ($CheckUpdate) { Invoke-CheckUpdate | Out-Null; return }
if ($Update) {
    $r = Invoke-ToolUpdate
    Write-Host $r.Msg -ForegroundColor $(if ($r.Ok) { 'Green' } else { 'Yellow' })
    return
}

if ($Menu) {
    # 执行完任一操作后自动清屏并重新输出主菜单；
    # 对输出内容重要的操作（状态/同步），先按回车再清屏，避免结果一闪而过
    $pauseBack = { Write-Host ''; [void](Read-Host '按回车返回主菜单') }
    while ($true) {
        Clear-Host
        Write-Host ''
        Write-Host '==============================================' -ForegroundColor Cyan
        Write-Host '   InfiniteGithubUpstreamSync' -ForegroundColor Cyan
        Write-Host '==============================================' -ForegroundColor Cyan
        Write-Host '   1. 启动托盘 + 设置开机自启'
        Write-Host '   2. 查看状态'
        Write-Host '   3. 停止托盘 + 取消开机自启'
        Write-Host '   4. 立即同步一次（全部上游）'
        Write-Host '   5. 查看实时日志'
        Write-Host '   6. 退出托盘（保留开机自启）'
        Write-Host '   7. 管理排除规则'
        Write-Host '   8. 打开 GUI 窗口'
        Write-Host '   9. 检测更新（上游提交 / 工具新版）'
        Write-Host '  10. 更新到最新版（下载并替换本工具）'
        Write-Host '  11. 管理上游仓库（多仓库 / 目标子目录 / 分支）'
        Write-Host '   0. 关闭菜单'
        Write-Host '==============================================' -ForegroundColor Cyan
        $choice = Read-Host '请输入序号'
        Clear-Host
        switch ($choice.Trim()) {
            '1' {
                try { Install-Autostart } catch { Write-Host $_.Exception.Message -ForegroundColor Red }
                Write-Host ''
                Write-Host '托盘已在后台常驻，本窗口即将关闭（关掉它不影响同步）。' -ForegroundColor Green
                return
            }
            '2' { Show-Status; & $pauseBack }
            '3' { Remove-Autostart; Start-Sleep -Milliseconds 1200 }
            '4' {
                Resolve-Config | Out-Null
                $script:SyncOpt = Get-SyncOptions
                try { Invoke-Sync } catch { Write-Host ('出错: ' + $_.Exception.Message) -ForegroundColor Red }
                & $pauseBack
            }
            '5' { Open-LiveLog }
            '6' {
                $procs = Get-TrayProcess
                if ($procs) {
                    $procs | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
                    Write-Host '已退出托盘程序（开机自启保持不变）。' -ForegroundColor Green
                } else { Write-Host '托盘程序未在运行。' -ForegroundColor Yellow }
                Start-Sleep -Milliseconds 1200
            }
            '7' { Edit-Excludes }
            '8' { try { Open-Gui } catch { Write-Host $_.Exception.Message -ForegroundColor Red; Start-Sleep -Milliseconds 1500 } }
            '9' {
                $t = Invoke-CheckUpdate
                if ($t -and $t.HasNew) {
                    $ans = Read-Host ("发现新版本 {0}（当前 {1}），是否立即更新？(y/N)" -f $t.Latest, $ToolVersion)
                    if ($ans -match '^(y|Y)') {
                        $r = Invoke-ToolUpdate
                        Write-Host $r.Msg -ForegroundColor $(if ($r.Ok) { 'Green' } else { 'Yellow' })
                        if ($r.Ok) { Write-Host '更新后请重新打开菜单或托盘，以使用新版本。' -ForegroundColor DarkGray }
                    }
                }
                & $pauseBack
            }
            '10' {
                $r = Invoke-ToolUpdate
                Write-Host $r.Msg -ForegroundColor $(if ($r.Ok) { 'Green' } else { 'Yellow' })
                & $pauseBack
            }
            '11' { Edit-Upstreams }
            '0' { Clear-Host; return }
            default {
                Write-Host '无效输入，请重新选择。' -ForegroundColor Yellow
                Start-Sleep -Milliseconds 1200
            }
        }
    }
}

# ============================================================================
# 托盘本体（默认模式）
# ============================================================================
# 兜底：托盘隐藏运行，任何未处理异常都记进错误日志，便于排查
trap {
    Write-TrayError ("托盘异常: " + $_.Exception.Message + "`n" + $_.ScriptStackTrace)
    break
}

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$created = $false
$mutex = New-Object System.Threading.Mutex($true, $MutexName, [ref]$created)
if (-not $created) { return }

Resolve-Config -NonInteractive | Out-Null
$script:SyncOpt = Get-SyncOptions

$Interval = $script:IntervalMinutes

# 托盘三态图标：在原始 ico 上叠加彩色角标，不额外引入图片文件（保持 4 件分发）
function New-StateIcon([System.Drawing.Icon]$Base, [System.Drawing.Color]$Color) {
    try {
        $bmp = $Base.ToBitmap()
        $g = [System.Drawing.Graphics]::FromImage($bmp)
        $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $d = [int]($bmp.Width * 0.46); if ($d -lt 6) { $d = 6 }
        $x = $bmp.Width - $d - 1; $y = $bmp.Height - $d - 1
        $br = New-Object System.Drawing.SolidBrush($Color)
        $penW = [float][Math]::Max(1.0, ($bmp.Width / 16.0))
        $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::White, $penW)
        $g.FillEllipse($br, $x, $y, $d, $d)
        $g.DrawEllipse($pen, $x, $y, $d, $d)
        $g.Dispose(); $br.Dispose(); $pen.Dispose()
        return [System.Drawing.Icon]::FromHandle($bmp.GetHicon())
    } catch { return $Base }
}

$baseIcon = $null
# 取 ico 里最大的一帧解码后高质量缩放到托盘尺寸。
# 不能直接 New-Object Icon($path,16,16)：本工具 ico 的帧是 PNG 压缩的，
# .NET 会把小尺寸帧解成噪点；默认构造又只取 32x32 再由系统缩小 → 托盘里发虚。
function New-IconBitmap([string]$Path, [int]$Size) {
    $bytes = [IO.File]::ReadAllBytes($Path)
    $count = [BitConverter]::ToUInt16($bytes, 4)
    $bestOff = -1; $bestLen = 0; $bestArea = -1
    for ($i = 0; $i -lt $count; $i++) {
        $o = 6 + $i * 16
        $w = [int]$bytes[$o]; if ($w -eq 0) { $w = 256 }
        $h = [int]$bytes[$o + 1]; if ($h -eq 0) { $h = 256 }
        $len = [int][BitConverter]::ToUInt32($bytes, $o + 8)
        $off = [int][BitConverter]::ToUInt32($bytes, $o + 12)
        if ($w * $h -gt $bestArea) { $bestArea = $w * $h; $bestOff = $off; $bestLen = $len }
    }
    if ($bestOff -lt 0) { throw 'ico 里没有可用帧' }
    $chunk = New-Object byte[] $bestLen
    [Array]::Copy($bytes, $bestOff, $chunk, 0, $bestLen)
    $ms = New-Object IO.MemoryStream(, $chunk)
    $src = [System.Drawing.Image]::FromStream($ms)
    $bmp = New-Object System.Drawing.Bitmap($Size, $Size)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality
    $g.Clear([System.Drawing.Color]::Transparent)
    $g.DrawImage($src, 0, 0, $Size, $Size)
    $g.Dispose(); $src.Dispose(); $ms.Dispose()
    return $bmp
}
$script:iconKeepAlive = @()
$iconSize = [System.Windows.Forms.SystemInformation]::SmallIconSize
if ($iconSize.Width -lt 16) { $iconSize = New-Object System.Drawing.Size(16, 16) }
try {
    $baseBmp = New-IconBitmap $IconPath $iconSize.Width
    $script:iconKeepAlive += $baseBmp          # 保留位图，避免 HICON 失效
    $baseIcon = [System.Drawing.Icon]::FromHandle($baseBmp.GetHicon())
} catch {
    try { $baseIcon = New-Object System.Drawing.Icon($IconPath) } catch { $baseIcon = [System.Drawing.SystemIcons]::Application }
}
$iconIdle = $baseIcon
$iconBusy = New-StateIcon $baseIcon ([System.Drawing.Color]::FromArgb(255, 200, 160, 30))
$iconOk   = New-StateIcon $baseIcon ([System.Drawing.Color]::FromArgb(255, 40, 170, 90))
$iconFail = New-StateIcon $baseIcon ([System.Drawing.Color]::FromArgb(255, 200, 60, 60))

$notify = New-Object System.Windows.Forms.NotifyIcon
$notify.Icon = $iconIdle
$notify.Text = 'InfiniteGithubUpstreamSync'
$notify.Visible = $true

$script:syncProc = $null
$script:nextRun  = (Get-Date).AddMinutes($Interval)

function Show-Tip([string]$msg) {
    $notify.BalloonTipTitle = 'InfiniteGithubUpstreamSync'
    $notify.BalloonTipText = $msg
    $notify.ShowBalloonTip(4000)
}

# Win10/11 上气泡走系统通知通道，系统通知关掉时 ShowBalloonTip 完全静默（ToastEnabled=0）。
# 用户主动点击的菜单项必须给出确定反馈，所以改用对话框，不依赖系统通知设置。
function Show-Dialog([string]$msg) {
    [void][System.Windows.Forms.MessageBox]::Show($msg, 'InfiniteGithubUpstreamSync',
        [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
}

# 跑一次 -PreviewJson，拿到本次将产生多少改动（供"同步前确认"使用）
function Get-SyncPreview {
    $tmp = Join-Path $env:TEMP ('ifghus-preview-' + [guid]::NewGuid().ToString('N') + '.json')
    $arg = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}" -PreviewJson' -f $PSCommandPath
    try {
        Start-Process -FilePath 'powershell.exe' -ArgumentList $arg -WindowStyle Hidden -Wait -RedirectStandardOutput $tmp | Out-Null
        $line = @(Get-Content -LiteralPath $tmp -Encoding UTF8 -ErrorAction SilentlyContinue | Where-Object { $_ -match '^\s*\{' })
        if ($line.Count -gt 0) { return ($line[-1] | ConvertFrom-Json) }
    } catch {
        Write-TrayError ('预览失败: ' + $_.Exception.Message)
    } finally {
        Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
    }
    return $null
}

function Start-SyncNow {
    if ($script:syncProc -and -not $script:syncProc.HasExited) {
        Show-Tip '正在同步中，请稍候…'
        return
    }
    # 用户开启了"同步前确认"：先预演，只有真的有改动才询问
    if ($script:SyncOpt -and $script:SyncOpt.ConfirmBeforeSync) {
        $prevIcon = $notify.Icon
        $notify.Icon = $iconBusy
        $p = Get-SyncPreview
        $notify.Icon = $prevIcon
        if ($p) {
            $total = [int]$p.Overwrite + [int]$p.New + [int]$p.Deleted
            if ($total -gt 0 -or [int]$p.Failed -gt 0) {
                $txt = '本次同步将覆盖 ' + [int]$p.Overwrite + ' 个、新增 ' + [int]$p.New + ' 个'
                if ([int]$p.Deleted -gt 0) { $txt += '、删除 ' + [int]$p.Deleted + ' 个' }
                $txt += " 文件。"
                if ([int]$p.Repos -gt 1) { $txt = '共 ' + [int]$p.Repos + ' 个上游仓库：' + $txt }
                if ([int]$p.Failed -gt 0) { $txt += "`n`n注意：有 $([int]$p.Failed) 个仓库的预演失败，详见日志。" }
                $txt += "`n`n确定现在同步吗？"
                $ans = [System.Windows.Forms.MessageBox]::Show($txt, 'InfiniteGithubUpstreamSync',
                    [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question)
                if ($ans -ne 'Yes') { Show-Tip '已取消本次同步。'; return }
            } else {
                Show-Tip '上游没有变化，无需同步。'
                return
            }
        }
    }
    $arg = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}" -Once' -f $PSCommandPath
    try {
        $script:syncProc = Start-Process -FilePath 'powershell.exe' -ArgumentList $arg -WindowStyle Hidden -PassThru
        $notify.Icon = $iconBusy
        $poll.Enabled = $true
    } catch {
        $notify.Icon = $iconFail
        Show-Tip ('启动同步失败：' + $_.Exception.Message)
    }
}

# 注意：变量名不能叫 $menu —— 会与 -Menu 开关参数同名冲突，导致右键菜单异常
$ctxMenu = New-Object System.Windows.Forms.ContextMenuStrip

function Invoke-MenuAction([scriptblock]$Action, [string]$Name) {
    try { & $Action }
    catch {
        # 出错也要让用户看得见，而不是右键"没反应"
        Write-TrayError "菜单项[$Name]出错: $($_.Exception.Message)"
        [void][System.Windows.Forms.MessageBox]::Show("操作失败：$($_.Exception.Message)", 'InfiniteGithubUpstreamSync',
            [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
    }
}

$itemSync = $ctxMenu.Items.Add('立即同步一次（全部上游）')
$itemSync.add_Click({ Invoke-MenuAction { Start-SyncNow } '立即同步一次' })

$itemStatus = $ctxMenu.Items.Add('查看状态')
$itemStatus.add_Click({
        Invoke-MenuAction {
            $last = '尚未运行'
            if (Test-Path -LiteralPath $LogFile) { $last = (Get-Content -LiteralPath $LogFile -Tail 1) }
            $lines = @()
            foreach ($r in (Get-Upstreams)) {
                $lines += '  · ' + $r.Url + ' → ' + $(if ($r.TargetDir) { $r.TargetDir } else { '根目录' }) +
                    $(if ($r.Enabled) { '' } else { '（已停用）' })
            }
            if ($lines.Count -eq 0) { $lines += '  （未配置上游仓库）' }
            $txt = "上游仓库（$($lines.Count) 个）：`r`n" + ($lines -join "`r`n") +
                "`r`n间隔：$Interval 分钟`r`n下次：$($script:nextRun.ToString('MM-dd HH:mm'))`r`n最近：$last"
            Show-Dialog $txt
        } '查看状态'
    })

$itemLog = $ctxMenu.Items.Add('查看实时日志')
$itemLog.add_Click({ Invoke-MenuAction { Open-LiveLog } '查看实时日志' })

$itemGui = $ctxMenu.Items.Add('打开 GUI 设置窗口')
$itemGui.add_Click({ Invoke-MenuAction { Open-Gui } '打开 GUI 设置窗口' })

$itemCheck = $ctxMenu.Items.Add('检测更新')
$itemCheck.add_Click({
        Invoke-MenuAction {
            Show-Tip '正在检测更新，请稍候…'
            $report = @(Get-UpstreamUpdateReport)
            $txt = ''
            foreach ($u in $report) {
                if ($report.Count -gt 1) { $txt += '[' + $u.Tag + '] ' }
                $txt += $(if ($u.Error) { $u.Error } elseif ($u.Files.Count -eq 0) { '上游已是最新' } else { "上游 $($u.Files.Count) 个文件有更新" }) + "`n"
            }
            if ($report.Count -eq 0) { $txt += "未配置上游仓库`n" }
            $t = Test-ToolUpdate
            if ($t.Error) { $txt += '工具：未配置更新源' }
            elseif ($t.HasNew) { $txt += "工具：发现新版 $($t.Latest)"; Write-TrayError ('发现工具新版: ' + $t.Latest + ' ' + $t.Url) }
            else { $txt += '工具：已是最新' }
            Show-Dialog $txt
        } '检测更新'
    })

$itemConsole = $ctxMenu.Items.Add('回到控制台')
$itemConsole.add_Click({
        Invoke-MenuAction {
            $bat = Join-Path $Root '双击启动同步.bat'
            if (Test-Path -LiteralPath $bat) { Start-Process -FilePath 'cmd.exe' -ArgumentList ('/c ""{0}""' -f $bat) }
            else { Open-LiveLog }
        } '回到控制台'
    })

[void]$ctxMenu.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))

$itemExit = $ctxMenu.Items.Add('退出')
$itemExit.add_Click({
        Invoke-MenuAction {
            $notify.Visible = $false
            $notify.Dispose()
            [System.Windows.Forms.Application]::Exit()
        } '退出'
    })

$notify.ContextMenuStrip = $ctxMenu

$notify.add_MouseDoubleClick({ Open-LiveLog })

# 失败重试：1 → 5 → 15 分钟退避，成功后清零
$script:failCount = 0
$retryTimer = New-Object System.Windows.Forms.Timer
$retryTimer.add_Tick({
        $retryTimer.Enabled = $false
        Start-SyncNow
    })

$poll = New-Object System.Windows.Forms.Timer
$poll.Interval = 2000
$poll.add_Tick({
        if ($script:syncProc -and $script:syncProc.HasExited) {
            $poll.Enabled = $false
            $code = $script:syncProc.ExitCode
            $script:syncProc = $null
            if ($code -eq 0) {
                $script:failCount = 0
                $retryTimer.Enabled = $false
                $notify.Icon = $iconOk
                $script:nextRun = (Get-Date).AddMinutes($Interval)
                Show-Tip '同步完成。'
            } else {
                $notify.Icon = $iconFail
                $script:failCount++
                $idx = [Math]::Min($script:failCount - 1, 2)
                $mins = @(1, 5, 15)[$idx]
                $retryTimer.Interval = $mins * 60 * 1000
                $retryTimer.Enabled = $true
                Show-Tip ("同步失败（退出码 $code），$mins 分钟后自动重试。右键 → 查看实时日志 了解详情。")
            }
        }
    })

$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = [int][Math]::Min($Interval * 60 * 1000, [int]::MaxValue)
$timer.add_Tick({ Start-SyncNow })
$timer.Enabled = $true

# 启动 5 秒后先同步一次（补做关机期间错过的同步）
$kick = New-Object System.Windows.Forms.Timer
$kick.Interval = 5000
$kick.add_Tick({ $kick.Enabled = $false; Start-SyncNow })
$kick.Enabled = $true

Show-Tip ('InfiniteGithubUpstreamSync 已就绪，' + (Get-EnabledUpstreams).Count + ' 个上游，每 ' + $Interval + ' 分钟同步一次。')
[System.Windows.Forms.Application]::Run()
