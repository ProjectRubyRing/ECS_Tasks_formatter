<#
.SYNOPSIS
  AWS CLI で ECS のタスク定義を取得し、JSON を保存して Excel にする (任意の機能)。
.DESCRIPTION
  引数なし: クラスターとサービスを番号で選ぶ。サービスは複数選べる。選んだサービスが今使っているタスク定義を取得する。
  -Cluster と -Service: 選ばずに指定する (-Service を省くとクラスターの全サービス)。
  -TaskDefinition: サービスを経由せず、ファミリー名、family:revision、ARN で指定する。
  使うのは参照だけのコマンド: list-clusters、list-services、describe-services、describe-task-definition
  JSON は input フォルダに <family>_<revision>.json の名前で保存する。
#>
[CmdletBinding(PositionalBinding = $false)]
param(
    [string]$Cluster,
    [string[]]$Service,
    [string[]]$TaskDefinition,
    [string]$AwsProfile,
    [string]$Region,
    [string]$SaveDir,
    [string]$OutputPath,
    [switch]$NoConvert,
    [switch]$NoOpen
)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'EcsCommon.ps1')

$cfg = Get-ToolConfig
if (-not $AwsProfile) { $AwsProfile = [string]$cfg.AwsProfile }
if (-not $Region) { $Region = [string]$cfg.AwsRegion }
if (-not $SaveDir) { $SaveDir = Join-Path (Get-ToolRoot) 'input' }
$SaveDir = Resolve-ToolPath $SaveDir
# bat から -File で渡した "a,b" は 1 つの文字列になるため、カンマで分ける
$Service = @($Service | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
$TaskDefinition = @($TaskDefinition | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })

$awsCommand = Get-Command aws -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
if (-not $awsCommand) {
    Write-Host 'AWS CLI (aws コマンド) が見つかりません。' -ForegroundColor Red
    Write-Host 'AWS CLI がなくても、コンソールの JSON をコピーして 1_ または 2_ の bat を使えば Excel にできます。'
    exit 2
}

function Invoke-AwsCli {
    # aws を実行し、標準出力を文字列で返す。失敗したら aws のメッセージで例外にする
    param([string[]]$Arguments)
    $all = @($Arguments) + @('--output', 'json')
    if ($AwsProfile) { $all += @('--profile', $AwsProfile) }
    if ($Region) { $all += @('--region', $Region) }
    foreach ($a in $all) { if ($a -notmatch '^[\w\-:./@+=, ]+$') { throw "使えない文字を含む名前です: $a" } }
    $line = (@($all | ForEach-Object { if ($_.Contains(' ')) { '"' + $_ + '"' } else { $_ } }) -join ' ')

    $psi = [Diagnostics.ProcessStartInfo]::new()
    $exe = $awsCommand.Source
    if ($exe -match '\.(cmd|bat)$') { $psi.FileName = $env:ComSpec; $psi.Arguments = "/d /s /c "" ""$exe"" $line """ }
    else { $psi.FileName = $exe; $psi.Arguments = $line }
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.EnvironmentVariables['AWS_CLI_OUTPUT_ENCODING'] = 'utf-8'
    $psi.StandardErrorEncoding = [Text.Encoding]::UTF8
    $p = [Diagnostics.Process]::Start($psi)
    try {
        # 標準出力はバイト列で受け取る。古い AWS CLI は Shift_JIS で出すため、文字コードは後で判定する
        $err = $p.StandardError.ReadToEndAsync()
        $ms = [IO.MemoryStream]::new()
        $p.StandardOutput.BaseStream.CopyTo($ms)
        $p.WaitForExit()
        if ($p.ExitCode -ne 0) { throw ("aws {0} {1} が失敗しました。`n{2}" -f $Arguments[0], $Arguments[1], $err.Result.Trim()) }
        return (ConvertFrom-TextBytes $ms.ToArray())
    } finally { $p.Dispose() }
}

function Get-JsonStringList {
    param($Node)
    if ($null -eq $Node -or $Node.Kind -ne 'array') { return }
    foreach ($i in $Node.Items) { $i.Text }
}

function Select-Name {
    # 番号で選ぶ。-Multiple は「1,3」「2-4」と、Enter だけですべて
    param([string]$Title, [string[]]$Names, [switch]$Multiple)
    Write-Host ''
    Write-Host $Title -ForegroundColor Cyan
    for ($i = 0; $i -lt $Names.Count; $i++) { Write-Host ('  {0,3}: {1}' -f ($i + 1), $Names[$i]) }
    while ($true) {
        $in = (Read-Host $(if ($Multiple) { '番号 (例: 1,3 や 2-4。Enter だけならすべて)' } else { '番号' })).Trim()
        if ($Multiple -and -not $in) { return $Names }
        $picked = [System.Collections.Generic.List[string]]::new()
        $ok = [bool]$in
        foreach ($part in ($in -split '[,、\s]+' | Where-Object { $_ })) {
            if ($part -notmatch '^(\d{1,5})(?:-(\d{1,5}))?$') { $ok = $false; break }
            $from = [int]$Matches[1]
            $to = if ($Matches[2]) { [int]$Matches[2] } else { $from }
            if ($from -lt 1 -or $to -gt $Names.Count -or $from -gt $to) { $ok = $false; break }
            foreach ($n in $from..$to) { if (-not $picked.Contains($Names[$n - 1])) { $picked.Add($Names[$n - 1]) } }
        }
        if ($ok -and ($Multiple -or $picked.Count -eq 1)) { return $picked.ToArray() }
        Write-Host '  一覧にある番号を入力してください。' -ForegroundColor Yellow
    }
}

try {
    Write-Host '=== AWS CLI で ECS のタスク定義を取得する ==='
    if (-not $TaskDefinition.Count) {
        if (-not $Cluster) {
            $names = @(Get-JsonStringList (Get-JsonProp (ConvertFrom-EcsJson (Invoke-AwsCli @('ecs', 'list-clusters')))[0] 'clusterArns') | ForEach-Object { ($_ -split '/')[-1] } | Sort-Object)
            if (-not $names.Count) { throw 'クラスターがありません。プロファイルとリージョンを確認してください。' }
            $Cluster = if ($names.Count -eq 1) { $names[0] } else { @(Select-Name 'クラスターを選んでください' $names)[0] }
            Write-Host "クラスター: $Cluster"
            $askService = -not $Service.Count
        }
        if (-not $Service.Count) {
            $names = @(Get-JsonStringList (Get-JsonProp (ConvertFrom-EcsJson (Invoke-AwsCli @('ecs', 'list-services', '--cluster', $Cluster)))[0] 'serviceArns') | ForEach-Object { ($_ -split '/')[-1] } | Sort-Object)
            if (-not $names.Count) { throw "クラスター $Cluster にサービスがありません。" }
            $Service = if ($askService -and $names.Count -gt 1) { @(Select-Name 'サービスを選んでください' $names -Multiple) } else { $names }
        }
        Write-Host ''
        # describe-services は 1 回に 10 件まで
        for ($i = 0; $i -lt $Service.Count; $i += 10) {
            $chunk = @($Service[$i..([Math]::Min($i + 9, $Service.Count - 1))])
            $r = (ConvertFrom-EcsJson (Invoke-AwsCli (@('ecs', 'describe-services', '--cluster', $Cluster, '--services') + $chunk)))[0]
            foreach ($s in (Get-JsonProp $r 'services').Items) {
                $arns = @((Get-JsonText $s 'taskDefinition') | Where-Object { $_ })
                # 外部のデプロイコントローラーのサービスは、タスクセットごとにタスク定義を持つ
                $sets = Get-JsonProp $s 'taskSets'
                if (-not $arns.Count -and $null -ne $sets) { $arns = @($sets.Items | ForEach-Object { Get-JsonText $_ 'taskDefinition' } | Where-Object { $_ }) }
                foreach ($a in $arns) {
                    Write-Host ('  サービス {0} → {1}' -f (Get-JsonText $s 'serviceName'), ($a -split '/')[-1])
                    if ($TaskDefinition -cnotcontains $a) { $TaskDefinition += $a }
                }
            }
            $missing = Get-JsonProp $r 'failures'
            if ($null -ne $missing) { foreach ($f in $missing.Items) { Write-Host ('  [NG] サービスを取得できません: {0} ({1})' -f ((Get-JsonText $f 'arn') -split '/')[-1], (Get-JsonText $f 'reason')) -ForegroundColor Yellow } }
        }
        if (-not $TaskDefinition.Count) { throw 'タスク定義を使っているサービスが見つかりませんでした。' }
    }

    if (-not (Test-Path -LiteralPath $SaveDir)) { New-Item -ItemType Directory -Path $SaveDir -Force | Out-Null }
    $saved = @()
    foreach ($t in $TaskDefinition) {
        $base = @('ecs', 'describe-task-definition', '--task-definition', $t)
        try { $text = Invoke-AwsCli ($base + @('--include', 'TAGS')) }
        catch {
            # タグを読む権限がないときは、タグなしで取得する
            if ($_.Exception.Message -notmatch 'AccessDenied|ListTagsForResource') { throw }
            $text = Invoke-AwsCli $base
            Write-Host '  (権限がないため、タグは取得していません)' -ForegroundColor Yellow
        }
        $d = (Get-EcsTaskDefinition $text 'AWS CLI')[0]
        $file = Join-Path $SaveDir (('{0}_{1}' -f $d.Family, $d.Revision) + '.json')
        [IO.File]::WriteAllText($file, $text, [Text.UTF8Encoding]::new($false))
        Write-Host ('  [保存] {0}' -f $file) -ForegroundColor Green
        $saved += $file
    }
} catch {
    Write-Host $_.Exception.Message -ForegroundColor Red
    exit 2
}
if ($NoConvert) { exit 0 }
Write-Host ''
$opt = @{ Path = $saved }
if ($OutputPath) { $opt.OutputPath = $OutputPath }
& (Join-Path $PSScriptRoot 'Convert-EcsTaskDefinition.ps1') @opt -NoOpen:$NoOpen
exit $LASTEXITCODE
