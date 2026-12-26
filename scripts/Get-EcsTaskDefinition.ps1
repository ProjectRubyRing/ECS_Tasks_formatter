<#
.SYNOPSIS
  AWS CLI で ECS のタスク定義を取得し、JSON を保存して Excel ブックにする (任意の機能)。
.DESCRIPTION
  引数なし: クラスターとサービスを番号で選ぶ。サービスは複数選べる。選んだサービスが今使っているタスク定義を取得する。
  -Cluster と -Service: 選ばずに指定する (-Service を省くとクラスターの全サービス)。
  -TaskDefinition: サービスを経由せず、ファミリー名、family:revision、ARN で指定する。
  使うのは参照だけのコマンド: list-clusters、list-services、describe-services、describe-task-definition
  JSON は input フォルダに <family>_<revision>.json の名前で保存する。
  取得できないタスク定義があっても、残りで続ける。
  終了コード: 0 = 取得した、2 = 失敗した。続けて Excel ブックにするときは Convert-EcsTaskDefinition.ps1 の終了コード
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
. "$PSScriptRoot/EcsCommon.ps1"

# 同時に実行する aws コマンドの数。時間のほとんどは aws の起動待ちなので、同時に実行すると大きく縮む
$script:MaxJobs = [Math]::Max(2, [Math]::Min(6, [Environment]::ProcessorCount))
$script:FirstCallDone = $false

function Start-AwsCli {
    # aws を起動する (終わるのは待たない)。結果は Receive-AwsCli で受け取る
    param([string[]]$Arguments)
    $all = @($Arguments) + @('--output', 'json')
    if ($AwsProfile) { $all += @('--profile', $AwsProfile) }
    if ($Region) { $all += @('--region', $Region) }
    $line = ''
    foreach ($a in $all) {
        if ($a -notmatch '^[\w\-:./@+=, ]+\z') { throw "使えない文字を含む名前です: $a" }
        $line += if ($a.Contains(' ')) { " ""$a""" } else { " $a" }
    }
    $psi = [Diagnostics.ProcessStartInfo]::new()
    $exe = $script:AwsCommand.Source
    if ($exe -match '\.(cmd|bat)$') { $psi.FileName = $env:ComSpec; $psi.Arguments = "/d /s /c "" ""$exe""$line """ }
    else { $psi.FileName = $exe; $psi.Arguments = $line }
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.EnvironmentVariables['AWS_CLI_OUTPUT_ENCODING'] = 'utf-8'
    $p = [Diagnostics.Process]::Start($psi)
    # 出力はバイト列で受け取る。古い AWS CLI は Shift_JIS で出すため、文字コードは後で判定する
    $out = [IO.MemoryStream]::new(); $err = [IO.MemoryStream]::new()
    return @{
        Name = "aws $($Arguments[0]) $($Arguments[1])"; Process = $p; Out = $out; Err = $err
        Copies = @($p.StandardOutput.BaseStream.CopyToAsync($out), $p.StandardError.BaseStream.CopyToAsync($err))
    }
}

function Receive-AwsCli {
    # aws が終わるのを待って、標準出力を文字列で返す。失敗したら aws のメッセージで例外にする
    param($Job)
    try {
        foreach ($c in $Job.Copies) { $c.Wait() }
        $Job.Process.WaitForExit()
        if ($Job.Process.ExitCode -ne 0) { throw "$($Job.Name) が失敗しました: $((ConvertFrom-TextBytes $Job.Err.ToArray()).Trim())" }
        return (ConvertFrom-TextBytes $Job.Out.ToArray())
    } finally { $Job.Process.Dispose(); $script:FirstCallDone = $true }
}

function Invoke-AwsCli { param([string[]]$Arguments) return (Receive-AwsCli (Start-AwsCli $Arguments)) }

function Invoke-AwsCliAll {
    # 複数の aws を同時に実行する。Calls: 引数の配列の配列。戻り値: 同じ順の @{ Text; Error } の配列
    param([object[]]$Calls)
    $results = [object[]]::new($Calls.Count)
    $running = [System.Collections.Generic.Queue[object]]::new()
    $next = 0
    try {
        while ($next -lt $Calls.Count -or $running.Count) {
            # 最初の 1 回だけは単独で実行する (認証コードの入力などが重ならないように)
            $limit = if ($script:FirstCallDone) { $script:MaxJobs } else { 1 }
            while ($next -lt $Calls.Count -and $running.Count -lt $limit) {
                $results[$next] = @{ Text = ''; Error = '' }
                try { $running.Enqueue(@{ Index = $next; Job = (Start-AwsCli $Calls[$next]) }) } catch { $results[$next].Error = Get-ErrorText $_ }
                $next++
            }
            if (-not $running.Count) { continue }
            $r = $running.Dequeue()
            try { $results[$r.Index].Text = Receive-AwsCli $r.Job } catch { $results[$r.Index].Error = Get-ErrorText $_ }
        }
    } finally {
        # 途中でやめたときは、実行中の aws を残さない
        foreach ($r in $running) { try { $r.Job.Process.Kill() } catch { }; $r.Job.Process.Dispose() }
    }
    return , $results
}

function Get-ArnName { param([string]$Arn) return ($Arn -split '/')[-1] }

function Get-NameList {
    # list-clusters などの結果にある ARN の配列を、名前順の名前の一覧にする
    param([string[]]$Arguments, [string]$Key)
    $list = Get-JsonProp (ConvertFrom-EcsJson (Invoke-AwsCli $Arguments))[0] $Key
    if ($null -eq $list -or $null -eq $list.Items) { return }
    return (@(foreach ($i in $list.Items) { Get-ArnName $i.Text }) | Sort-Object)
}

function Select-Name {
    # 番号で選ぶ。-Multiple は「1,3」「2-4」と、Enter だけですべて
    param([string]$Title, [string[]]$Names, [switch]$Multiple)
    Write-Line ''
    Write-Line $Title Cyan
    for ($i = 0; $i -lt $Names.Count; $i++) { Write-Line ('  {0,3}: {1}' -f ($i + 1), $Names[$i]) }
    while ($true) {
        $answer = Read-Host $(if ($Multiple) { '番号 (例: 1,3 や 2-4。Enter だけですべて選択)' } else { '番号' })
        if ($null -eq $answer) { throw '番号の入力を受け取れませんでした。-Cluster と -Service で指定してください。' }
        # 日本語入力のままの「１、３」「２～４」も受け付ける
        $answer = $answer.Normalize([Text.NormalizationForm]::FormKC).Trim() -replace '[~〜ー−–]', '-'
        if ($Multiple -and -not $answer) { return $Names }
        $picked = [System.Collections.Generic.List[string]]::new()
        $ok = [bool]$answer
        foreach ($part in ($answer -split '[,、\s]+')) {
            if (-not $part) { continue }
            if ($part -notmatch '^([0-9]{1,5})(?:-([0-9]{1,5}))?\z') { $ok = $false; break }
            $from = [int]$Matches[1]
            $to = if ($Matches[2]) { [int]$Matches[2] } else { $from }
            if ($from -lt 1 -or $to -gt $Names.Count -or $from -gt $to) { $ok = $false; break }
            foreach ($n in $from..$to) { if (-not $picked.Contains($Names[$n - 1])) { $picked.Add($Names[$n - 1]) } }
        }
        if ($ok -and $picked.Count -and ($Multiple -or $picked.Count -eq 1)) { return $picked.ToArray() }
        Write-Line '  一覧にある番号を入力してください。' Yellow
    }
}

$failed = 0
$saved = [System.Collections.Generic.List[string]]::new()
try {
    Write-Line '=== AWS CLI で ECS のタスク定義を取得します ==='
    $cfg = Get-ToolConfig
    if (-not $AwsProfile) { $AwsProfile = [string]$cfg.AwsProfile }
    if (-not $Region) { $Region = [string]$cfg.AwsRegion }
    if (-not $SaveDir) { $SaveDir = [IO.Path]::Combine((Get-ToolRoot), 'input') }
    $SaveDir = Resolve-ToolPath $SaveDir
    if ($OutputPath) { $OutputPath = Resolve-OutputFile $OutputPath }
    # bat から -File で渡した "a,b" は 1 つの文字列になるため、カンマで分ける
    $Service = @(foreach ($s in ($Service -split ',')) { if ($s.Trim()) { $s.Trim() } })
    $TaskDefinition = @(foreach ($s in ($TaskDefinition -split ',')) { if ($s.Trim()) { $s.Trim() } })

    $script:AwsCommand = Get-Command aws -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $script:AwsCommand) { throw "AWS CLI (aws コマンド) が見つかりません。`nAWS CLI がなくても、コンソールの JSON をコピーして 1_ または 2_ の bat を使えば、Excel ブックにできます。" }

    if (-not $TaskDefinition.Count) {
        $askService = $false
        if (-not $Cluster) {
            $names = @(Get-NameList @('ecs', 'list-clusters') 'clusterArns')
            if (-not $names.Count) { throw 'クラスターがありません。プロファイルとリージョンを確認してください。' }
            $Cluster = if ($names.Count -eq 1) { $names[0] } else { @(Select-Name 'クラスターを選んでください' $names)[0] }
            Write-Line "クラスター: $Cluster"
            $askService = -not $Service.Count
        }
        if (-not $Service.Count) {
            $names = @(Get-NameList @('ecs', 'list-services', '--cluster', $Cluster) 'serviceArns')
            if (-not $names.Count) { throw "クラスター $Cluster にサービスがありません。" }
            $Service = if ($askService -and $names.Count -gt 1) { @(Select-Name 'サービスを選んでください' $names -Multiple) } else { $names }
        }
        Write-Line ''
        # describe-services は 1 回に 10 件まで
        $calls = @(for ($i = 0; $i -lt $Service.Count; $i += 10) { , (@('ecs', 'describe-services', '--cluster', $Cluster, '--services') + $Service[$i..([Math]::Min($i + 9, $Service.Count - 1))]) })
        foreach ($r in (Invoke-AwsCliAll $calls)) {
            if ($r.Error) { throw $r.Error }
            $root = (ConvertFrom-EcsJson $r.Text)[0]
            foreach ($s in (Get-JsonProp $root 'services').Items) {
                $arns = @(Get-JsonText $s 'taskDefinition')
                # 外部のデプロイコントローラーのサービスは、タスクセットごとにタスク定義を持つ
                if (-not $arns[0]) { $arns = @(foreach ($t in (Get-JsonProp $s 'taskSets').Items) { Get-JsonText $t 'taskDefinition' }) }
                foreach ($a in $arns) {
                    if (-not $a) { continue }
                    Write-Line "  サービス $(Get-JsonText $s 'serviceName') → $(Get-ArnName $a)"
                    if ($TaskDefinition -cnotcontains $a) { $TaskDefinition += $a }
                }
            }
            foreach ($f in (Get-JsonProp $root 'failures').Items) { $failed++; Write-Line "  [NG] サービスを取得できません: $(Get-ArnName (Get-JsonText $f 'arn')) ($(Get-JsonText $f 'reason'))" Red }
        }
        if (-not $TaskDefinition.Count) { throw 'タスク定義を使っているサービスが見つかりませんでした。' }
    }

    Write-Line "タスク定義を取得しています... ($($TaskDefinition.Count) 件)"
    $results = Invoke-AwsCliAll @(foreach ($t in $TaskDefinition) { , @('ecs', 'describe-task-definition', '--task-definition', $t, '--include', 'TAGS') })
    # タグを読む権限がないときは、タグなしで取得し直す
    $retry = @(for ($i = 0; $i -lt $results.Count; $i++) { if ($results[$i].Error -match 'AccessDenied|ListTagsForResource') { $i } })
    if ($retry.Count) {
        $again = Invoke-AwsCliAll @(foreach ($i in $retry) { , @('ecs', 'describe-task-definition', '--task-definition', $TaskDefinition[$i]) })
        $noTags = 0
        for ($k = 0; $k -lt $retry.Count; $k++) { $results[$retry[$k]] = $again[$k]; if (-not $again[$k].Error) { $noTags++ } }
        if ($noTags) { Write-Line "  [注意] タグを読む権限がないため、$noTags 件はタグなしで取得しました。" Yellow }
    }
    [void][IO.Directory]::CreateDirectory($SaveDir)
    for ($i = 0; $i -lt $results.Count; $i++) {
        try {
            if ($results[$i].Error) { throw $results[$i].Error }
            $d = (Get-EcsTaskDefinition $results[$i].Text 'AWS CLI')[0]
            $file = [IO.Path]::Combine($SaveDir, "$($d.Family)_$($d.Revision).json")
            [IO.File]::WriteAllText($file, $results[$i].Text, [Text.UTF8Encoding]::new($false))
            Write-Line "  [保存] $file" Green
            $saved.Add($file)
        } catch { $failed++; Write-Line "  [NG] $(Get-ArnName $TaskDefinition[$i]): $(Get-ErrorText $_)" Red }
    }
    if (-not $saved.Count) { throw 'タスク定義を 1 件も取得できませんでした。' }
} catch {
    Write-Line (Get-ErrorText $_) Red
    exit 2
}
$code = 0
if (-not $NoConvert) {
    Write-Line ''
    $opt = @{ Path = $saved.ToArray(); NoOpen = $NoOpen }
    if ($OutputPath) { $opt.OutputPath = $OutputPath }
    & "$PSScriptRoot/Convert-EcsTaskDefinition.ps1" @opt
    $code = $LASTEXITCODE
}
if ($failed) { Write-Line "取得できなかったものが $failed 件あります。上の [NG] の行を確認してください。" Yellow }
exit $code
