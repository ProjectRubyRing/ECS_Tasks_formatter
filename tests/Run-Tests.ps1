# 自動テスト。追加のモジュールは使わない。失敗が 1 件でもあれば終了コード 1
# 実行: powershell -NoProfile -ExecutionPolicy Bypass -File tests\Run-Tests.ps1
# 時間を縮めるため、次の組を別々のプロセスで同時に実行する。1 つだけ実行するときは -Group で指定する
#   core      : JSON の解析とシートの組み立て
#   cli       : 変換スクリプトと bat の実行
#   aws       : AWS CLI での取得 (aws コマンドは偽物を使い、AWS には接続しない)
#   clipboard : 本物のクリップボードを使うもの (Windows のみ)。クリップボードは 1 つしかないので、この中では順番に実行する
param([ValidateSet('core', 'cli', 'aws', 'clipboard')][string]$Group)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$onWindows = [Environment]::OSVersion.Platform -eq 'Win32NT'
$shell = (Get-Process -Id $PID).Path
$utf8 = [Text.UTF8Encoding]::new($false)

if (-not $Group) {
    Write-Host "PowerShell $($PSVersionTable.PSVersion)"
    $groups = @('core', 'cli', 'aws') + $(if ($onWindows) { 'clipboard' })
    $jobs = @(foreach ($g in $groups) {
            $psi = [Diagnostics.ProcessStartInfo]::new($shell, "-NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`" -Group $g")
            $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true; $psi.RedirectStandardOutput = $true; $psi.StandardOutputEncoding = $utf8
            $p = [Diagnostics.Process]::Start($psi)
            @{ Name = $g; Process = $p; Text = $p.StandardOutput.ReadToEndAsync() }
        })
    $bad = 0
    foreach ($j in $jobs) {
        Write-Host $j.Text.Result.TrimEnd()
        $j.Process.WaitForExit()
        if ($j.Process.ExitCode) { $bad++ }
    }
    if ($bad) { Write-Host "失敗した組が $bad 個あります" -ForegroundColor Red; exit 1 }
    Write-Host 'すべて成功しました' -ForegroundColor Green
    exit 0
}

[Console]::OutputEncoding = $utf8
. (Join-Path $root 'scripts/EcsCommon.ps1')
. (Join-Path $root 'scripts/EcsXlsx.ps1')
. (Join-Path $root 'scripts/EcsWorkbook.ps1')
$work = Join-Path ([IO.Path]::GetTempPath()) ('ecs-test-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work | Out-Null
$script:Pass = 0; $script:Fail = 0

function Test-Case {
    param([string]$Name, [scriptblock]$Body)
    try { & $Body; $script:Pass++; Write-Host "  OK  $Name" }
    catch { $script:Fail++; Write-Host "  NG  $Name`n      $($_.Exception.Message)`n      $($_.ScriptStackTrace)" -ForegroundColor Red }
}
function Assert-Equal { param($Expected, $Actual, [string]$What = '値') if ([string]$Expected -cne [string]$Actual) { throw "$What : 期待 [$Expected] 実際 [$Actual]" } }
function Assert-True { param($Cond, [string]$What) if (-not $Cond) { throw $What } }
function Assert-Throws {
    param([scriptblock]$Body, [string]$Like)
    try { & $Body } catch { if ($_.Exception.Message -notlike $Like) { throw "メッセージが違います: $($_.Exception.Message)" }; return }
    throw "例外が出ませんでした ($Like)"
}

function Read-Book {
    # .xlsx を読み、シート名 → @{ Cells = セル番地と文字列; Xml } にする
    param([string]$Path)
    $fs = [IO.File]::OpenRead($Path)
    try {
        $zip = [IO.Compression.ZipArchive]::new($fs, [IO.Compression.ZipArchiveMode]::Read)
        $get = {
            param($n)
            $r = [IO.StreamReader]::new($zip.GetEntry($n).Open(), [Text.Encoding]::UTF8)
            $d = [Xml.XmlDocument]::new(); $d.PreserveWhitespace = $true
            try { $d.LoadXml($r.ReadToEnd()) } finally { $r.Dispose() }
            return $d
        }
        $book = [ordered]@{}
        $i = 0
        foreach ($s in (& $get 'xl/workbook.xml').DocumentElement.GetElementsByTagName('sheet')) {
            $i++
            $x = & $get "xl/worksheets/sheet$i.xml"
            $cells = [ordered]@{}
            foreach ($t in $x.DocumentElement.GetElementsByTagName('t')) { $cells[$t.ParentNode.ParentNode.GetAttribute('r')] = $t.InnerText.Replace('_x005F_', '_') }
            $book[$s.GetAttribute('name')] = @{ Cells = $cells; Xml = $x }
        }
        return $book
    } finally { $fs.Dispose() }
}

function Get-RowText {
    # 整形シートの行を「セル ¦ セル」の文字列にした配列
    param($Sheet)
    $rows = [ordered]@{}
    foreach ($k in $Sheet.Cells.Keys) { $r = $k -replace '^[A-Z]+', ''; $rows[$r] = @($rows[$r]) + @($Sheet.Cells[$k]) }
    foreach ($r in $rows.Values) { @($r | Where-Object { $null -ne $_ }) -join ' ¦ ' }
}

function Get-FormattedRow {
    # JSON を整形シートにして、行の文字列の配列を返す
    param([string]$Json)
    $p = Join-Path $work ([guid]::NewGuid().ToString('N') + '.xlsx')
    Export-EcsWorkbook @(Get-EcsTaskDefinition $Json 'x') $p
    return @(Get-RowText (Read-Book $p)[0])
}

function Get-Leaf {
    # JSON のすべての値 (空の配列などを含む) とキー
    param($Node, $Out)
    if ($Node.Kind -eq 'object') { foreach ($p in $Node.Props) { [void]$Out.Keys.Add($p.Name); Get-Leaf $p $Out }; if (-not $Node.Props.Count) { [void]$Out.Values.Add('{}') } }
    elseif ($Node.Kind -eq 'array') { foreach ($i in $Node.Items) { Get-Leaf $i $Out }; if (-not $Node.Items.Count) { [void]$Out.Values.Add('[]') } }
    elseif ($Node.Kind -eq 'null') { [void]$Out.Values.Add('null') }
    elseif ($Node.Text -eq '') { [void]$Out.Values.Add('(空文字)') }
    else { [void]$Out.Values.Add($Node.Text) }
}

function Assert-AllShown {
    # JSON のすべてのキーと値が整形シートに出ていること
    param($Item, $Sheet)
    $out = @{ Keys = [System.Collections.Generic.HashSet[string]]::new(); Values = [System.Collections.Generic.HashSet[string]]::new() }
    Get-Leaf $(if ($Item.Envelope) { $Item.Envelope } else { $Item.Def }) $out
    # 分けた行をつなげても探せるよう、列ごとに連結した文字列でも調べる
    $all = (@($Sheet.Cells.Values) -join "`n")
    $flat = (@($Sheet.Cells.Keys | Where-Object { $_ -match '^D' } | ForEach-Object { $Sheet.Cells[$_] }) -join '') -replace "`n", ''
    foreach ($v in $out.Values) {
        $t = (ConvertTo-CellText $v).TrimEnd("`n")
        if ($all.IndexOf($t, [StringComparison]::Ordinal) -lt 0 -and $flat.IndexOf(($t -replace "`n", ''), [StringComparison]::Ordinal) -lt 0) { throw "値が出ていません: $t" }
    }
    # taskDefinition は外側の入れ物なので、キーとしては出さない
    foreach ($k in $out.Keys) { if ($k -cne 'taskDefinition' -and $all.IndexOf($k, [StringComparison]::Ordinal) -lt 0) { throw "キーが出ていません: $k" } }
}

function Invoke-Tool {
    # スクリプトを別プロセスで実行する。戻り値: 終了コードと出力
    param([string]$Script, [string[]]$Arguments, [string]$ToolRoot = $root)
    $o = & $shell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $ToolRoot "scripts/$Script") @Arguments 2>&1 | Out-String
    return @{ Code = $LASTEXITCODE; Out = $o }
}

function Invoke-Convert {
    # クリップボードの代わりに、Copies の文字列を順に渡して変換スクリプトを実行する
    param([string]$Mode, [string]$OutputPath, [string[]]$Copies)
    $f = Join-Path $work ([guid]::NewGuid().ToString('N') + '.ps1')
    $list = @($Copies | ForEach-Object { "'" + $_.Replace("'", "''") + "'" }) -join ', '
    $code = "`$global:Copies = [System.Collections.Queue]::new(@($list))`n" +
        "& '$root/scripts/Convert-EcsTaskDefinition.ps1' $Mode -NoOpen -OutputPath '$OutputPath' -ClipboardProvider { if (`$global:Copies.Count) { `$global:Copies.Dequeue() } }`nexit `$LASTEXITCODE"
    [IO.File]::WriteAllText($f, $code, [Text.UTF8Encoding]::new($true))
    $o = & $shell -NoProfile -ExecutionPolicy Bypass -File $f 2>&1 | Out-String
    return @{ Code = $LASTEXITCODE; Out = $o }
}

function Invoke-Bat {
    # bat を cmd で実行する。最後の pause で止まらないよう、標準入力は nul にする
    param([string]$Bat, [string]$Arguments, [string]$Folder = $work)
    $log = Join-Path $work 'bat.log'
    $p = Start-Process cmd.exe -WorkingDirectory $Folder -ArgumentList "/d /s /c `"`"$(Join-Path $root $Bat)`" $Arguments < nul`"" -Wait -PassThru -NoNewWindow -RedirectStandardOutput $log
    return @{ Code = $p.ExitCode; Out = [IO.File]::ReadAllText($log, $utf8) }
}

function New-AwsMock {
    # 偽物の aws コマンドを作り、そのフォルダを返す。答えは同じフォルダの JSON ファイル。
    # <名前>.denied がある定義は、タグ付き (--include) で頼むと権限エラーにする
    $m = Join-Path $work ('mock' + [guid]::NewGuid().ToString('N')); New-Item -ItemType Directory -Path $m | Out-Null
    $arn = 'arn:aws:ecs:ap-northeast-1:123456789012:'
    $file = { param($n, $t) [IO.File]::WriteAllText((Join-Path $m $n), $t, [Text.Encoding]::GetEncoding(932)) }
    & $file 'list-clusters.json' "{`"clusterArns`":[`"${arn}cluster/c1`"]}"
    & $file 'list-services.json' "{`"serviceArns`":[`"${arn}service/c1/web`",`"${arn}service/c1/api`",`"${arn}service/c1/api2`"]}"
    & $file 'describe-services.json' "{`"services`":[{`"serviceName`":`"api`",`"taskDefinition`":`"${arn}task-definition/svc-a:3`"},{`"serviceName`":`"api2`",`"taskDefinition`":`"${arn}task-definition/svc-a:3`"},{`"serviceName`":`"web`",`"taskDefinition`":`"${arn}task-definition/svc-b:7`"}],`"failures`":[]}"
    & $file 'svc-a_3.json' "{`"taskDefinition`":$min,`"tags`":[{`"key`":`"担当`",`"value`":`"基盤`"}]}"
    & $file 'svc-b_7.json' ('{"taskDefinition":' + $min.Replace('svc-a', 'svc-b').Replace('3', '7') + '}')
    $denied = 'An error occurred (AccessDeniedException) when calling the DescribeTaskDefinition operation: not authorized to perform: ecs:ListTagsForResource'
    $missing = 'An error occurred (ClientException) when calling the DescribeTaskDefinition operation: Unable to describe task definition.'
    if ($onWindows) {
        $code = "@echo off`r`nif not `"%2`"==`"describe-task-definition`" (type `"%~dp0%2.json`" & exit /b 0)`r`nset `"T=%4`"`r`nset `"T=%T:*task-definition/=%`"`r`nset `"T=%T::=_%`"`r`n" +
            "if exist `"%~dp0%T%.denied`" if `"%5`"==`"--include`" goto denied`r`nif not exist `"%~dp0%T%.json`" goto missing`r`ntype `"%~dp0%T%.json`"`r`nexit /b 0`r`n" +
            ":denied`r`necho $denied>&2`r`nexit /b 254`r`n:missing`r`necho $missing>&2`r`nexit /b 254`r`n"
        [IO.File]::WriteAllText((Join-Path $m 'aws.cmd'), ($code -replace '\((AccessDeniedException|ClientException)\)', '^($1^)'))
    } else {
        [IO.File]::WriteAllText((Join-Path $m 'aws'), "#!/bin/sh`nd=`$(dirname `"`$0`")`nif [ `"`$2`" != describe-task-definition ]; then cat `"`$d/`$2.json`"; exit; fi`nt=`${4##*/}; t=`$(echo `$t | tr : _)`n" +
            "if [ -e `"`$d/`$t.denied`" ] && [ `"`$5`" = --include ]; then echo '$denied' >&2; exit 254; fi`nif [ ! -e `"`$d/`$t.json`" ]; then echo '$missing' >&2; exit 254; fi`ncat `"`$d/`$t.json`"`n")
        & chmod +x (Join-Path $m 'aws')
    }
    return $m
}

$min = '{"family":"svc-a","revision":3,"containerDefinitions":[{"name":"app","image":"img:1"}]}'

if ($Group -eq 'core') {
    Write-Host '--- JSON の解析'
    Test-Case '文字列、数値、真偽値、null をそのまま読む' {
        $n = (ConvertFrom-EcsJson '{"a":"\u3042\n\"x\\","d":"2026-12-20T10:15:30.123Z","n":1766225730.123,"big":12345678901234567890,"e":1.50,"b":true,"z":null}')[0]
        Assert-Equal "あ`n`"x\" (Get-JsonText $n 'a')
        Assert-Equal '2026-12-20T10:15:30.123Z' (Get-JsonText $n 'd')
        Assert-Equal '1766225730.123' (Get-JsonText $n 'n')
        Assert-Equal '12345678901234567890' (Get-JsonText $n 'big')
        Assert-Equal '1.50' (Get-JsonText $n 'e')
        Assert-Equal 'true' (Get-JsonText $n 'b')
        Assert-Equal 'null' (Get-JsonProp $n 'z').Kind
        $n = (ConvertFrom-EcsJson '["\b\f\n\r\t\/\\\"\ud83d\ude00", "C:\\temp\\u0041", {}, [ ], [[1]]]')[0]
        Assert-Equal ([string][char]8 + [char]12 + "`n`r`t/\`"" + [char]0xD83D + [char]0xDE00) $n.Items[0].Text
        Assert-Equal 'C:\temp\u0041' $n.Items[1].Text
        Assert-Equal '0 0 1' "$($n.Items[2].Props.Count) $($n.Items[3].Items.Count) $($n.Items[4].Items[0].Items[0].Text)"
    }
    Test-Case '大文字と小文字だけが違うキーと、重複したキーを残す' {
        $n = (ConvertFrom-EcsJson '{"Env":"1","env":"2","env":"3"}')[0]
        Assert-Equal 3 $n.Props.Count
        Assert-Equal '2' (Get-JsonText $n 'env')
    }
    Test-Case '途中で切れた JSON を、位置付きで知らせる' {
        Assert-Throws { ConvertFrom-EcsJson "{`n `"a`": [1, 2" } '*途中で切れています*2 行目*'
        Assert-Throws { ConvertFrom-EcsJson '{"a":"abc' } '*文字列の途中で切れています*1 行目の 6 文字目*'
        # どこで切れても「途中で切れています」と知らせる (キー、「:」、エスケープ、true の途中など)
        $json = '{"k":"a\\b\u3042","n":[true,-1.5],"o":{"x":null}}'
        for ($i = 1; $i -lt $json.Length; $i++) { Assert-Throws { ConvertFrom-EcsJson $json.Substring(0, $i) } '*途中で切れています*' }
    }
    Test-Case '壊れた JSON の理由を知らせる' {
        Assert-Throws { ConvertFrom-EcsJson "{`"a`":`"ab`nc`"}" } '*途中に改行*'
        Assert-Throws { ConvertFrom-EcsJson "{`"a`":1,`n `"b`":`"C:\\dir\q`"}" } '*「\q」*2 行目の 14 文字目*'
        Assert-Throws { ConvertFrom-EcsJson "{`"a`":`"x`ty`"}" } '*制御文字 (U+0009)*'
        Assert-Throws { ConvertFrom-EcsJson '{"a":1 "b":2}' } '*間に ,*'
        Assert-Throws { ConvertFrom-EcsJson '[1 2]' } '*要素の間に ,*'
        Assert-Throws { ConvertFrom-EcsJson '{"a":1,}' } '*余分な ,*'
        Assert-Throws { ConvertFrom-EcsJson '{"a":[1}' } '*かっこの対応*「]」*「}」*'
        Assert-Throws { ConvertFrom-EcsJson '{"a" 1}' } '*キーの後に :*'
        Assert-Throws { ConvertFrom-EcsJson '{"a":}' } '*値が必要な位置に「}」*'
        Assert-Throws { ConvertFrom-EcsJson '"family": "a", "revision": 1}' } '*先頭の { がありません*'
        Assert-Throws { ConvertFrom-EcsJson 'hello' } '*JSON として読めない*「h」*'
        Assert-Throws { ConvertFrom-EcsJson ('[' * 200) } '*入れ子が深すぎます*'
        foreach ($t in '', '  ', "$([char]0xFEFF)`r`n") { Assert-Throws { ConvertFrom-EcsJson $t } '*空*' }
    }
    Test-Case '文字コードを判定する' {
        $t = '{"k":"日本語"}'
        foreach ($e in @([Text.UTF8Encoding]::new($false), [Text.UTF8Encoding]::new($true), [Text.UnicodeEncoding]::new($false, $true), [Text.UnicodeEncoding]::new($true, $true), [Text.UnicodeEncoding]::new($false, $false), [Text.Encoding]::GetEncoding(932))) {
            Assert-Equal $t (ConvertFrom-TextBytes ([byte[]]($e.GetPreamble() + $e.GetBytes($t)))) $e.WebName
        }
    }

    Write-Host '--- タスク定義の取り出し'
    Test-Case 'コンソール、AWS CLI、配列、続けて並べた JSON から取り出す' {
        Assert-Equal 'svc-a:3' (Get-EcsDisplayName (Get-EcsTaskDefinition $min 'x')[0])
        $r = Get-EcsTaskDefinition ('{"taskDefinition":' + $min + ',"tags":[]}') 'x'
        Assert-Equal 1 $r.Count; Assert-True ($null -ne $r[0].Envelope) '外側がありません'
        Assert-Equal 2 (Get-EcsTaskDefinition "[$min,$min]" 'x').Count
        $r = Get-EcsTaskDefinition "$min`n{`"taskDefinition`":$min}`n" 'x'
        Assert-Equal 2 $r.Count; Assert-Equal $min $r[0].RawText
        Assert-Equal 'svc-z:9' (Get-EcsDisplayName (Get-EcsTaskDefinition '{"taskDefinitionArn":"arn:aws:ecs:ap-northeast-1:123456789012:task-definition/svc-z:9","containerDefinitions":[]}' 'x')[0])
    }
    Test-Case '一緒に入っていた、タスク定義ではない JSON の数を返す' {
        $n = 0
        Assert-Equal 1 (Get-EcsTaskDefinition "$min {`"services`":[]} [1]" 'x' ([ref]$n)).Count
        Assert-Equal 2 $n
    }
    Test-Case 'タスク定義ではない JSON は理由を知らせる' {
        Assert-Throws { Get-EcsTaskDefinition '{"services":[]}' 'x' } '*describe-services*'
        Assert-Throws { Get-EcsTaskDefinition '{"taskDefinitionArns":[]}' 'x' } '*list-task-definitions*'
        Assert-Throws { Get-EcsTaskDefinition '{"Resources":{}}' 'x' } '*CloudFormation*'
        Assert-Throws { Get-EcsTaskDefinition '{"a":1}' 'x' } '*containerDefinitions*'
    }

    Write-Host '--- シート'
    Test-Case 'サンプル: すべてのキーと値が整形シートに出る。生データは元のまま' {
        $items = @(foreach ($f in (Get-ChildItem (Join-Path $root 'samples') -Filter *.json | Sort-Object Name)) { Get-EcsTaskDefinition (ConvertFrom-TextBytes ([IO.File]::ReadAllBytes($f.FullName))) $f.Name })
        Assert-Equal 3 $items.Count
        $p = Join-Path $work 'samples.xlsx'
        Export-EcsWorkbook $items $p
        $b = Read-Book $p
        Assert-Equal 7 $b.Count
        Assert-Equal '一覧' @($b.Keys)[0]
        for ($i = 0; $i -lt 3; $i++) {
            Assert-AllShown $items[$i] $b[1 + $i * 2]
            $raw = $b[2 + $i * 2].Cells
            $got = @($raw.Keys | Where-Object { $_ -match '^B' -and $_ -ne 'B1' } | ForEach-Object { $raw[$_] }) -join "`n"
            Assert-Equal ($items[$i].RawText -replace "`r", '').TrimEnd() $got '生データ'
        }
    }
    Test-Case 'API の全項目と、ツールが知らない項目を落とさない' {
        $p = Join-Path $work 'full.xlsx'
        $items = @(Get-EcsTaskDefinition (ConvertFrom-TextBytes ([IO.File]::ReadAllBytes((Join-Path $PSScriptRoot 'all_fields.json')))) 'all_fields.json')
        Export-EcsWorkbook $items $p
        $b = Read-Book $p
        Assert-Equal 2 $b.Count '1 件のときは一覧を付けない'
        Assert-AllShown $items[0] $b[0]
        $text = @($b[0].Cells.Values) -join "`n"
        foreach ($w in 'その他の項目', '値が空の項目') { Assert-True $text.Contains($w) "$w がありません" }
    }
    Test-Case '数式に見える値、制御文字、_x000D_、32,767 文字を超える値' {
        $long = 'x' * 40000
        $json = '{"family":"svc","containerDefinitions":[{"name":"app","environment":[{"name":"F","value":"=1+1"},{"name":"C","value":"a\u001bb\u0000"},{"name":"X","value":"_x000D_"},{"name":"S","value":" <&> \ud800 "},{"name":"L","value":"' + $long + '"}]}]}'
        $p = Join-Path $work 'edge.xlsx'
        $items = @(Get-EcsTaskDefinition $json 'x')
        Export-EcsWorkbook $items $p
        $b = Read-Book $p
        $v = @($b[0].Cells.Values)
        Assert-True ($v -ccontains '=1+1') '数式'
        Assert-Equal 0 $b[0].Xml.DocumentElement.GetElementsByTagName('f').Count '数式の数'
        Assert-True ($v -ccontains 'a\u001Bb\u0000') '制御文字'
        Assert-True ($v -ccontains '_x000D_' -and $b[0].Xml.OuterXml.Contains('>_x005F_x000D_<')) '_x000D_'
        Assert-True ($v -ccontains ' <&> \uD800 ') '記号'
        Assert-Equal 40000 (($v | Where-Object { $_ -cmatch '^x+$' }) -join '').Length '長い値'
        foreach ($s in $b.Values) { foreach ($t in $s.Cells.Values) { Assert-True ($t.Length -le 32767) 'セルの文字数' } }
        Assert-Equal $json (@($b[1].Cells.Keys | Where-Object { $_ -match '^B' -and $_ -ne 'B1' } | ForEach-Object { $b[1].Cells[$_] }) -join '') '生データ'
        foreach ($r in $b[0].Xml.DocumentElement.GetElementsByTagName('row')) { Assert-True ([double]::Parse($r.GetAttribute('ht'), [Globalization.CultureInfo]::InvariantCulture) -le 409) '行の高さ' }
        # 見出しに使う値が長すぎても、セルの上限を超えない
        Export-EcsWorkbook @(Get-EcsTaskDefinition ('{"family":"' + $long + '","containerDefinitions":[]}') 'x') (Join-Path $work 'long.xlsx')
        foreach ($s in (Read-Book (Join-Path $work 'long.xlsx')).Values) { foreach ($t in $s.Cells.Values) { Assert-True ($t.Length -le 32767) '見出しの文字数' } }
    }
    Test-Case '想定と違う型でも止まらず、値を出す' {
        foreach ($j in '{"containerDefinitions":[]}', '{"containerDefinitions":{"a":"b1"}}', '{"containerDefinitions":[1,"b2"],"volumes":"v3","tags":{"k":"v4"}}',
            '{"containerDefinitions":[{"portMappings":"p5","environment":{"A":"v6"},"logConfiguration":"l7","dependsOn":[{"containerName":["x8"]}],"dockerLabels":{"a":{"b":"c9"}},"image":{"z":"i10"}}],"family":null}',
            '{"containerDefinitions":[{}],"volumes":[{}]}', '{"containerDefinitions":[{"name":"c","dependsOn":["d11"],"portMappings":[{"protocol":"udp"}]}]}') {
            $items = @(Get-EcsTaskDefinition $j 'x')
            $p = Join-Path $work ([guid]::NewGuid().ToString('N') + '.xlsx')
            Export-EcsWorkbook $items $p
            Assert-AllShown $items[0] (Read-Book $p)[0]
        }
    }
    Test-Case '重複したキーは、片方が空でも両方を出す' {
        $rows = Get-FormattedRow '{"family":"a","containerDefinitions":[],"futureKey":"V1","futureKey":null,"cpu":"256","cpu":"512"}'
        Assert-True ($rows -ccontains 'futureKey ¦ futureKey ¦ V1') '値のあるほう'
        Assert-True (@($rows -clike '*futureKey = null*').Count -eq 1) '空のほう'
        Assert-True ($rows -ccontains 'CPU (ユニット) ¦ cpu ¦ 256 (0.25 vCPU)' -and $rows -ccontains 'CPU (ユニット) ¦ cpu ¦ 512') 'cpu'
    }
    Test-Case '利用者が決めたキーには、項目の日本語名を付けない' {
        $rows = Get-FormattedRow '{"family":"a","containerDefinitions":[],"volumes":[{"name":"v","dockerVolumeConfiguration":{"labels":{"com.example.name":"L1"},"driverOpts":{"type":"nfs"}}}]}'
        Assert-True ($rows -ccontains 'com.example.name ¦ dockerVolumeConfiguration.labels.com.example.name ¦ L1') 'ラベル'
        Assert-True ($rows -ccontains 'type ¦ dockerVolumeConfiguration.driverOpts.type ¦ nfs') 'オプション'
    }
    Test-Case 'ログ設定の知らない項目を、シークレットの見出しの下に出さない' {
        $rows = Get-FormattedRow '{"family":"a","containerDefinitions":[{"name":"c","logConfiguration":{"logDriver":"awslogs","options":{"mode":"x"},"secretOptions":[{"name":"n1","valueFrom":"v1"}],"futureLogKey":"F1"}}]}'
        $at = [Array]::IndexOf($rows, 'futureLogKey ¦ logConfiguration.futureLogKey ¦ F1')
        $secret = [Array]::IndexOf($rows, 'ログ設定のシークレット  logConfiguration.secretOptions')
        Assert-True ($at -ge 0 -and $at -lt $secret) "$at $secret"
    }
    Test-Case '見た目で分からない値を、言葉で示す' {
        $rows = Get-FormattedRow '{"family":"a","memory":"2 GB","cpu":"1024","containerDefinitions":[{"name":"c","command":["","  ","x"],"environment":[{"name":"E","value":""},{"name":"S","value":"  "}]}]}'
        Assert-True ($rows -ccontains 'E ¦ (空文字)' -and $rows -ccontains 'S ¦ (空白のみ、2 文字)') '空文字と空白'
        Assert-True ($rows -ccontains "コマンド ¦ command ¦ `"`"`n`"  `"`nx") 'コマンド'
        Assert-True ($rows -ccontains 'メモリ ¦ memory ¦ 2 GB' -and $rows -ccontains 'CPU (ユニット) ¦ cpu ¦ 1024 (1 vCPU)') '単位'
    }
    Test-Case '折り返しと行の分割' {
        # 1 行の幅 = 7500 (1 em = 1000)。a は 580、b は 608、空白は 340、ハイフンは 439
        Assert-Equal '0' ((Get-WrapStarts ('a' * 12) 7500) -join ',')
        Assert-Equal '0,12,24' ((Get-WrapStarts ('a' * 30) 7500) -join ',')
        Assert-Equal '0,5,17' ((Get-WrapStarts 'aaaa bbbbbbbbbbb-cc' 7500) -join ',') '空白とハイフンの後'
        Assert-Equal '0,2,3' ((Get-WrapStarts "a`n`nb" 7500) -join ',') '改行'
        $p = Split-CellText ((1..60 | ForEach-Object { "l$_" }) -join "`n") 50000
        Assert-Equal '27 27 6' (@($p | ForEach-Object { $_.Lines }) -join ' ')
        Assert-Equal ((1..60 | ForEach-Object { "l$_" }) -join "`n") (@($p | ForEach-Object { $_.Text }) -join "`n")
        Assert-Equal 2 (Split-CellText "a`nb`n" 50000)[0].Lines '末尾の改行'
    }
    Test-Case 'シート名: 31 文字、記号、重複、予約名' {
        $u = [System.Collections.Generic.HashSet[string]]::new()
        $a = New-SheetName 'production-ecommerce-platform-inter-api-service' '_12' $u
        $b = New-SheetName 'production-ecommerce-platform-intra-web-service' '_12' $u
        $c = New-SheetName 'production-ecommerce-platform-inter-api-service' '_12_JSON' $u
        $d = New-SheetName 'PRODUCTION-ecommerce-platform-inter-api-service' '_12' $u
        foreach ($n in $a, $b, $c, $d) { Assert-True ($n.Length -le 31) $n }
        Assert-True $a.Contains('inter-api-service') $a
        Assert-Equal 'a_b_c' (New-SheetName 'a:b/c' '' $u)
        Assert-Equal 'History(2)' (New-SheetName 'History' '' $u)
    }
    Test-Case '同じ family と revision で内容が違うものも両方出す' {
        $items = @((Get-EcsTaskDefinition $min 'a')[0], (Get-EcsTaskDefinition $min.Replace('img:1', 'img:2') 'b')[0])
        $p = Join-Path $work 'dup.xlsx'
        Export-EcsWorkbook $items $p
        Assert-Equal '一覧|svc-a_3|svc-a_3_JSON|svc-a(2)_3|svc-a(2)_3_JSON' (@((Read-Book $p).Keys) -join '|')
    }
    Test-Case 'リンク先のシートとセルがある' {
        $b = Read-Book (Join-Path $work 'samples.xlsx')
        $n = 0
        foreach ($s in $b.Values) {
            foreach ($l in $s.Xml.DocumentElement.GetElementsByTagName('hyperlink')) {
                Assert-True ($l.GetAttribute('location') -match "^'(.+)'!([A-Z]+[0-9]+)$") $l.GetAttribute('location')
                $t = $b[$Matches[1]]
                Assert-True ($null -ne $t) "シートがありません: $($Matches[1])"
                if ($Matches[2] -ne 'A1') { Assert-True ($t.Cells[$Matches[2]] -like 'コンテナ*') "リンク先: $($Matches[2])" }
                $n++
            }
        }
        Assert-True ($n -ge 12) "リンクの数 $n"
    }
    Test-Case '登録日時の補足' {
        Assert-True ((Get-TimeNote '1766225730.123') -match '^2025/12/2\d \d\d:\d\d:30 UTC[+-]\d\d:\d\d$') (Get-TimeNote '1766225730.123')
        Assert-True ((Get-TimeNote '2026-12-20T10:15:30.123Z') -match '^2026/12/2') 'ISO'
        Assert-Equal '' (Get-TimeNote 'abc')
    }
    Test-Case 'bat は ASCII と CRLF、ps1 と psd1 は BOM 付き' {
        foreach ($f in Get-ChildItem $root -Filter *.bat) {
            $t = [Text.Encoding]::GetEncoding(28591).GetString([IO.File]::ReadAllBytes($f.FullName))
            Assert-True ($t -notmatch '[^\x00-\x7F]' -and $t -notmatch '(?<!\r)\n') $f.Name
        }
        foreach ($f in @(Get-ChildItem $root -Recurse -Include *.ps1, *.psd1)) { $h = [IO.File]::ReadAllBytes($f.FullName); Assert-True ($h[0] -eq 0xEF -and $h[1] -eq 0xBB) $f.Name }
    }
}

if ($Group -eq 'cli') {
    Write-Host '--- 変換スクリプト'
    Test-Case 'ファイル: 同じ内容は 1 回、壊れたファイルがあっても残りを作る' {
        $d = Join-Path $work 'in [1] 日本語'; New-Item -ItemType Directory -Path $d | Out-Null
        [IO.File]::WriteAllText((Join-Path $d 'a.json'), $min)
        [IO.File]::WriteAllText((Join-Path $d 'b.txt'), $min + "`r`n", [Text.Encoding]::Unicode)
        [IO.File]::WriteAllText((Join-Path $d 'c.json'), '{"x":')
        [IO.File]::WriteAllText((Join-Path $d 'd.md'), 'JSON ではないので読まない')
        $out = Join-Path $work 'out [2]/files out.xlsx'
        $r = Invoke-Tool 'Convert-EcsTaskDefinition.ps1' @('-NoOpen', '-OutputPath', $out, $d)
        Assert-Equal 0 $r.Code $r.Out
        Assert-Equal 2 (Read-Book $out).Count
        Assert-True ($r.Out -match '\[スキップ\] svc-a:3' -and $r.Out -match '\[NG\] c\.json: .*途中で切れています' -and $r.Out -notmatch 'd\.md') $r.Out
        $r = Invoke-Tool 'Convert-EcsTaskDefinition.ps1' @('-NoOpen', (Join-Path $d 'c.json'))
        Assert-Equal 2 $r.Code $r.Out
    }
    Test-Case '出力先の誤りは、取り込みの前に知らせて終了コード 2 にする' {
        $exists = Join-Path $work 'exists.xlsx'; [IO.File]::WriteAllText($exists, 'x')
        foreach ($o in 'a.xls', $exists) {
            $r = Invoke-Convert '-Collect' $o @($min)
            Assert-Equal 2 $r.Code $r.Out
            Assert-True ($r.Out -match '\[NG\] 出力先に' -and $r.Out -notmatch 'svc-a' -and $r.Out -notmatch 'CategoryInfo') $r.Out
        }
        Assert-Equal 'x' ([IO.File]::ReadAllText($exists)) '元のファイル'
    }
    Test-Case 'クリップボード: 変換と、空のとき' {
        $out = Join-Path $work 'clip.xlsx'
        $r = Invoke-Convert '-Clipboard' $out @($min)
        Assert-Equal 0 $r.Code $r.Out
        Assert-Equal 'svc-a_3|svc-a_3_JSON' (@((Read-Book $out).Keys) -join '|')
        $r = Invoke-Convert '-Clipboard' (Join-Path $work 'none.xlsx') @('')
        Assert-Equal 1 $r.Code $r.Out
    }
    Test-Case '複数の取り込み: 無関係なコピーと重複を飛ばして 1 つのブックにする' {
        $out = Join-Path $work 'multi.xlsx'
        $r = Invoke-Convert '-Collect' $out @('memo', $min, $min, 'https://example.com/', '{"broken":', $min.Replace('svc-a', 'svc-b'), $min, '"family": "x"}')
        Assert-Equal 0 $r.Code $r.Out
        Assert-Equal '一覧|svc-a_3|svc-a_3_JSON|svc-b_3|svc-b_3_JSON' (@((Read-Book $out).Keys) -join '|')
        Assert-Equal 2 ([regex]::Matches($r.Out, '無視しました').Count) $r.Out
        Assert-Equal 2 ([regex]::Matches($r.Out, '\[NG\]').Count) $r.Out
    }
    Test-Case '設定ファイル: 値を読む。書き間違いは行番号付きで知らせる' {
        $t = Join-Path $work 'tool'; New-Item -ItemType Directory -Path $t | Out-Null
        Copy-Item (Join-Path $root 'scripts') $t -Recurse
        $check = Join-Path $t 'check.ps1'
        [IO.File]::WriteAllText($check, ". `"`$PSScriptRoot/scripts/EcsCommon.ps1`"`ntry { `$c = Get-ToolConfig; `"`$(`$c.OpenOutput)|`$(`$c.AwsProfile)|`$(`$c.AwsRegion)`" } catch { Get-ErrorText `$_ }", [Text.UTF8Encoding]::new($true))
        $cfg = Join-Path $t 'config.psd1'
        foreach ($c in @(@($null, 'True||*'), @("@{ OpenOutput = `$false; AwsProfile = 'stg' }", 'False|stg|*'), @("@{`n OpenOutput =`n}", '*config.psd1 の 2 行目*'), @('@{ OpenOutput = false }', '*使えない値*$false*'))) {
            if ($null -ne $c[0]) { [IO.File]::WriteAllText($cfg, $c[0]) }
            $o = & $shell -NoProfile -ExecutionPolicy Bypass -File $check 2>&1 | Out-String
            Assert-True ($o -like $c[1]) $o
        }
    }
    if ($onWindows) {
        Test-Case 'bat: 相対パスは、コマンドを実行したフォルダを基準にする (Windows のみ)' {
            $d = Join-Path $work 'elsewhere'; New-Item -ItemType Directory -Path $d | Out-Null
            [IO.File]::WriteAllText((Join-Path $d 'rel.json'), $min)
            $r = Invoke-Bat '3_JsonFilesToExcel.bat' '-NoOpen -OutputPath rel.xlsx rel.json' $d
            Assert-Equal 0 $r.Code $r.Out
            Assert-Equal 2 (Read-Book (Join-Path $d 'rel.xlsx')).Count
        }
    }
}

if ($Group -eq 'aws') {
    Write-Host '--- AWS CLI での取得 (aws コマンドは偽物)'
    $m = New-AwsMock
    $env:PATH = $m + [IO.Path]::PathSeparator + $env:PATH
    $save = Join-Path $work 'saved'
    Test-Case 'サービスからタスク定義を取得する' {
        $out = Join-Path $work 'aws.xlsx'
        $r = Invoke-Tool 'Get-EcsTaskDefinition.ps1' @('-Cluster', 'c1', '-SaveDir', $save, '-OutputPath', $out, '-NoOpen')
        Assert-Equal 0 $r.Code $r.Out
        Assert-Equal '一覧|svc-a_3|svc-a_3_JSON|svc-b_7|svc-b_7_JSON' (@((Read-Book $out).Keys) -join '|')
        Assert-True ((@((Read-Book $out)[1].Cells.Values) -join ' ').Contains('基盤')) 'タグの日本語'
        Assert-Equal 'svc-a_3.json|svc-b_7.json' (@(Get-ChildItem $save | Sort-Object Name | ForEach-Object Name) -join '|')
    }
    Test-Case '番号で選ぶ (全角の数字も使える)。入力がないときは理由を知らせる' {
        $out = Join-Path $work 'aws2.xlsx'
        $answer = Join-Path $work 'answer.txt'; [IO.File]::WriteAllText($answer, "9`n１～２、３`n", $utf8)
        $o = Get-Content $answer -Encoding UTF8 | & { $OutputEncoding = $utf8; $input | & $shell -NoProfile -ExecutionPolicy Bypass -Command "[Console]::InputEncoding = [Text.Encoding]::UTF8; & '$root/scripts/Get-EcsTaskDefinition.ps1' -SaveDir '$save' -OutputPath '$out' -NoOpen; exit `$LASTEXITCODE" 2>&1 } | Out-String
        Assert-Equal 0 $LASTEXITCODE $o
        Assert-Equal 5 (Read-Book $out).Count
        if ($onWindows) {
            $log = Join-Path $work 'eof.log'
            $p = Start-Process cmd.exe -ArgumentList "/d /s /c `"`"$shell`" -NoProfile -ExecutionPolicy Bypass -File `"$root\scripts\Get-EcsTaskDefinition.ps1`" -NoOpen < nul`"" -Wait -PassThru -NoNewWindow -RedirectStandardOutput $log
            Assert-Equal 2 $p.ExitCode
            Assert-True ([IO.File]::ReadAllText($log, $utf8).Contains('番号の入力を受け取れませんでした')) ([IO.File]::ReadAllText($log, $utf8))
        }
    }
    Test-Case '取得できないものがあっても、順番を保って残りで作る。タグを読めないときはタグなしにする' {
        [IO.File]::WriteAllText((Join-Path $m 'svc-a_3.denied'), '')
        $names = @(1..9 | ForEach-Object { $n = "svc-m$_"; [IO.File]::WriteAllText((Join-Path $m "${n}_1.json"), '{"taskDefinition":' + $min.Replace('svc-a', $n).Replace(':3', ':1') + '}'); "${n}:1" })
        $out = Join-Path $work 'aws3.xlsx'
        $r = Invoke-Tool 'Get-EcsTaskDefinition.ps1' @('-TaskDefinition', (@('svc-a:3', 'nothing:1', 'nai&calc') + $names -join ','), '-SaveDir', $save, '-OutputPath', $out, '-NoOpen')
        Assert-Equal 0 $r.Code $r.Out
        Assert-Equal ((@('svc-a_3') + @(1..9 | ForEach-Object { "svc-m${_}_1" })) -join '|') (@((Read-Book $out).Keys | Where-Object { $_ -notmatch '_JSON$|^一覧$' }) -join '|')
        Assert-True ($r.Out -match '\[NG\] nothing:1: aws ecs describe-task-definition が失敗しました' -and $r.Out -match '使えない文字を含む名前です: nai&calc' -and $r.Out -match '1 件はタグなし' -and $r.Out -match '取得できなかったものが 2 件') $r.Out
        $r = Invoke-Tool 'Get-EcsTaskDefinition.ps1' @('-TaskDefinition', 'nai&calc', '-SaveDir', $save, '-NoOpen')
        Assert-Equal 2 $r.Code $r.Out
    }
}

if ($Group -eq 'clipboard') {
    Write-Host '--- 本物のクリップボード'
    # 終わったら、テストの前の内容に戻す
    Add-Type -AssemblyName System.Windows.Forms
    $before = [Windows.Forms.DataObject]::new(); $formats = 0
    $data = [Windows.Forms.Clipboard]::GetDataObject()
    foreach ($f in 'UnicodeText', 'HTML Format', 'Rich Text Format') { if ($data -and $data.GetDataPresent($f)) { $before.SetData($f, $data.GetData($f)); $formats++ } }

    $old = $min.Replace('svc-a', 'svc-old')
    Test-Case 'bat: コピーした JSON を変換する。ファイルと AWS CLI の変換では、クリップボードの内容を取り込まない' {
        Set-Clipboard -Value ([IO.File]::ReadAllText((Join-Path $root 'samples/02_intra-web_cli.json')))
        $out = Join-Path $work 'bat clip.xlsx'
        $r = Invoke-Bat '1_ClipboardToExcel.bat' "-NoOpen -OutputPath `"$out`""
        Assert-Equal 0 $r.Code $r.Out
        $b = Read-Book $out
        Assert-Equal 2 $b.Count
        Assert-True ((@($b[0].Cells.Values) -join ' ').Contains('基盤チーム')) 'クリップボードの日本語'
        Set-Clipboard -Value $old
        $out = Join-Path $work 'bat files.xlsx'
        $r = Invoke-Bat '3_JsonFilesToExcel.bat' "-NoOpen -OutputPath `"$out`" `"$(Join-Path $root 'samples')`""
        Assert-Equal 0 $r.Code $r.Out
        Assert-Equal 7 (Read-Book $out).Count
        $path = $env:PATH
        try {
            $env:PATH = (New-AwsMock) + [IO.Path]::PathSeparator + $path
            $out = Join-Path $work 'bat aws.xlsx'
            $r = Invoke-Bat '4_DownloadFromAWS.bat' "-TaskDefinition svc-b:7 -NoOpen -SaveDir `"$(Join-Path $work 'saved')`" -OutputPath `"$out`""
            Assert-Equal 0 $r.Code $r.Out
            Assert-Equal 'svc-b_7|svc-b_7_JSON' (@((Read-Book $out).Keys) -join '|')
        } finally { $env:PATH = $path }
    }
    Test-Case '複数の取り込み: 本物のコンソールで、コピーを見張って Enter で作る' {
        # 起動前の内容 (svc-old) が 1 件目にならないこと、起動後にコピーし直せば取り込むこと、同じ内容の 2 回目を飛ばすこと、
        # コピーした直後に Enter を押しても最後のコピーを取りこぼさないことを確かめる。
        # 別のコンソールで起動し、画面の出力 (log) を見ながら順にコピーして、そのコンソールに Enter を送る
        $wrapper = Join-Path $work 'collect.ps1'
        $out = Join-Path $work 'collect.xlsx'
        $go = Join-Path $work 'go.txt'
        $log = Join-Path $work 'collect.log'
        $code = @"
Add-Type -TypeDefinition @'
using System; using System.IO; using System.Threading; using System.Runtime.InteropServices;
public static class EcsKey {
  [StructLayout(LayoutKind.Explicit, Size = 20)] struct Rec {
    [FieldOffset(0)] public ushort Type; [FieldOffset(4)] public int Down; [FieldOffset(8)] public ushort Repeat;
    [FieldOffset(10)] public ushort Vk; [FieldOffset(12)] public ushort Scan; [FieldOffset(14)] public ushort Ch; [FieldOffset(16)] public uint Ctrl; }
  [DllImport("kernel32.dll")] static extern IntPtr GetStdHandle(int n);
  [DllImport("kernel32.dll", EntryPoint = "WriteConsoleInputW")] static extern bool WriteConsoleInput(IntPtr h, Rec[] r, uint n, out uint w);
  public static void EnterWhen(string file) {
    var t = new Thread(() => { while (!File.Exists(file)) Thread.Sleep(5); uint w;
      WriteConsoleInput(GetStdHandle(-10), new[] { new Rec { Type = 1, Down = 1, Repeat = 1, Vk = 13, Scan = 28, Ch = 13 } }, 1, out w); });
    t.IsBackground = true; t.Start(); } }
'@
[Console]::OutputEncoding = [Text.UTF8Encoding]::new(`$false)
[EcsKey]::EnterWhen('$go')
& '$(Join-Path $root 'scripts/Convert-EcsTaskDefinition.ps1')' -Collect -NoOpen -OutputPath '$out'
exit `$LASTEXITCODE
"@
        [IO.File]::WriteAllText($wrapper, $code, [Text.UTF8Encoding]::new($true))
        $wait = {
            # 画面に Pattern が Count 回出るまで待つ
            param([string]$Pattern, [int]$Count = 1)
            for ($i = 0; $i -lt 300; $i++) {
                $t = ''
                if ([IO.File]::Exists($log)) {
                    $fs = [IO.FileStream]::new($log, 'Open', 'Read', 'ReadWrite'); $sr = [IO.StreamReader]::new($fs, $utf8)
                    try { $t = $sr.ReadToEnd() } finally { $sr.Dispose() }
                }
                if ([regex]::Matches($t, $Pattern).Count -ge $Count) { return }
                Start-Sleep -Milliseconds 100
            }
            throw "画面に「$Pattern」が出ませんでした: $t"
        }
        Set-Clipboard -Value $old
        $p = Start-Process cmd.exe -ArgumentList "/d /s /c `"`"$shell`" -NoProfile -ExecutionPolicy Bypass -File `"$wrapper`" > `"$log`"`"" -PassThru -WindowStyle Hidden
        [void]$p.Handle
        try {
            & $wait '準備ができました'
            Assert-True (-not (Get-Clipboard -Raw)) '起動前のクリップボードが残っています'
            Set-Clipboard -Value $min; & $wait '取り込み済み: 1 件'
            Set-Clipboard -Value $old; & $wait '取り込み済み: 2 件'
            Set-Clipboard -Value $min; & $wait '取り込み済み: 2 件' 2
            # コピーを見張る間隔 (0.3 秒) より前に Enter を押す
            Set-Clipboard -Value $min.Replace('svc-a', 'svc-last')
            [IO.File]::WriteAllText($go, '')
            Assert-True ($p.WaitForExit(30000)) 'Enter で終わりませんでした'
            Assert-Equal 0 $p.ExitCode '終了コード'
        } finally { if (-not $p.HasExited) { & taskkill.exe /PID $p.Id /T /F | Out-Null } }
        Assert-Equal '一覧|svc-a_3|svc-a_3_JSON|svc-old_3|svc-old_3_JSON|svc-last_3|svc-last_3_JSON' (@((Read-Book $out).Keys) -join '|')
    }
    if ($formats) { [Windows.Forms.Clipboard]::SetDataObject($before, $true, 10, 100) } else { [Windows.Forms.Clipboard]::Clear() }
}

Remove-Item -LiteralPath $work -Recurse -Force
Write-Host ("{0}: 成功 {1} 件 / 失敗 {2} 件" -f $Group, $script:Pass, $script:Fail)
if ($script:Fail) { exit 1 }
exit 0
