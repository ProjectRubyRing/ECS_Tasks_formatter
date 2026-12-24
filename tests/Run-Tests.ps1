# 自動テスト。追加のモジュールは使わない。失敗が 1 件でもあれば終了コード 1
# 実行: powershell -NoProfile -ExecutionPolicy Bypass -File tests\Run-Tests.ps1
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
. (Join-Path $root 'scripts/EcsCommon.ps1')
. (Join-Path $root 'scripts/EcsXlsx.ps1')
. (Join-Path $root 'scripts/EcsWorkbook.ps1')
$onWindows = [Environment]::OSVersion.Platform -eq 'Win32NT'
$shell = (Get-Process -Id $PID).Path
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

function Get-Leaf {
    # JSON のすべての値 (空の配列などを含む) とキー
    param($Node, $Out)
    if ($Node.Kind -eq 'object') { foreach ($p in $Node.Props) { [void]$Out.Keys.Add($p.Name); Get-Leaf $p.Node $Out }; if (-not $Node.Props.Count) { [void]$Out.Values.Add('{}') } }
    elseif ($Node.Kind -eq 'array') { foreach ($i in $Node.Items) { Get-Leaf $i $Out }; if (-not $Node.Items.Count) { [void]$Out.Values.Add('[]') } }
    elseif ($Node.Kind -eq 'string' -and $Node.Text -eq '') { [void]$Out.Values.Add('(空文字)') }
    else { [void]$Out.Values.Add($Node.Text) }
}

function Assert-AllShown {
    # JSON のすべてのキーと値が整形シートに出ていること
    param($Item, $Sheet)
    $out = @{ Keys = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal); Values = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal) }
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
    param([string]$Script, [string[]]$Arguments)
    $o = & $shell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root "scripts/$Script") @Arguments 2>&1 | Out-String
    return @{ Code = $LASTEXITCODE; Out = $o }
}

$min = '{"family":"svc-a","revision":3,"containerDefinitions":[{"name":"app","image":"img:1"}]}'

Write-Host "PowerShell $($PSVersionTable.PSVersion)"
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
}
Test-Case '大文字と小文字だけが違うキーと、重複したキーを残す' {
    $n = (ConvertFrom-EcsJson '{"Env":"1","env":"2","env":"3"}')[0]
    Assert-Equal 3 $n.Props.Count
    Assert-Equal '2' (Get-JsonText $n 'env')
}
Test-Case '途中で切れた JSON、壊れた JSON を行番号付きで知らせる' {
    Assert-Throws { ConvertFrom-EcsJson "{`n `"a`": [1, 2" } '*途中で切れています*2 行目*'
    Assert-Throws { ConvertFrom-EcsJson '{"a":"abc' } '*文字列の途中で切れています*'
    Assert-Throws { ConvertFrom-EcsJson "{`"a`":`"ab`nc`"}" } '*途中に改行*'
    Assert-Throws { ConvertFrom-EcsJson '{"a":1 "b":2}' } '*間に ,*'
    Assert-Throws { ConvertFrom-EcsJson 'hello' } '*JSON として読めない*'
    Assert-Throws { ConvertFrom-EcsJson '  ' } '*空*'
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
}
Test-Case '想定と違う型でも止まらず、値を出す' {
    foreach ($j in '{"containerDefinitions":[]}', '{"containerDefinitions":{"a":"b1"}}', '{"containerDefinitions":[1,"b2"],"volumes":"v3","tags":{"k":"v4"}}',
        '{"containerDefinitions":[{"portMappings":"p5","environment":{"A":"v6"},"logConfiguration":"l7","dependsOn":[{"containerName":["x8"]}],"dockerLabels":{"a":{"b":"c9"}},"image":{"z":"i10"}}],"family":null}') {
        $items = @(Get-EcsTaskDefinition $j 'x')
        $p = Join-Path $work ([guid]::NewGuid().ToString('N') + '.xlsx')
        Export-EcsWorkbook $items $p
        Assert-AllShown $items[0] (Read-Book $p)[0]
    }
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

Write-Host '--- スクリプト'
Test-Case 'ファイル: 同じ内容は 1 回、壊れたファイルがあっても残りを作る' {
    $d = Join-Path $work 'in [1] 日本語'; New-Item -ItemType Directory -Path $d | Out-Null
    [IO.File]::WriteAllText((Join-Path $d 'a.json'), $min)
    [IO.File]::WriteAllText((Join-Path $d 'b.txt'), $min + "`r`n", [Text.Encoding]::Unicode)
    [IO.File]::WriteAllText((Join-Path $d 'c.json'), '{"x":')
    $out = Join-Path $work 'files out.xlsx'
    $r = Invoke-Tool 'Convert-EcsTaskDefinition.ps1' @('-NoOpen', '-OutputPath', $out, $d)
    Assert-Equal 0 $r.Code $r.Out
    Assert-Equal 2 (Read-Book $out).Count
    $r = Invoke-Tool 'Convert-EcsTaskDefinition.ps1' @('-NoOpen', (Join-Path $d 'c.json'))
    Assert-Equal 2 $r.Code $r.Out
}
Test-Case 'クリップボード: 変換と、空のとき' {
    $out = Join-Path $work 'clip.xlsx'
    & (Join-Path $root 'scripts/Convert-EcsTaskDefinition.ps1') -Clipboard -NoOpen -OutputPath $out -ClipboardProvider { $min } 6>$null
    Assert-Equal 0 $LASTEXITCODE
    Assert-Equal 'svc-a_3|svc-a_3_JSON' (@((Read-Book $out).Keys) -join '|')
    & (Join-Path $root 'scripts/Convert-EcsTaskDefinition.ps1') -Clipboard -NoOpen -ClipboardProvider { '' } 6>$null
    Assert-Equal 1 $LASTEXITCODE
}
Test-Case '複数の取り込み: 無関係なコピーと重複を飛ばして 1 つのブックにする' {
    $global:EcsTestQueue = [System.Collections.Generic.Queue[object]]::new()
    foreach ($t in 'memo', $min, $min, 'https://example.com/', '{"broken":', $min.Replace('svc-a', 'svc-b'), $min) { $global:EcsTestQueue.Enqueue($t) }
    $out = Join-Path $work 'multi.xlsx'
    & (Join-Path $root 'scripts/Convert-EcsTaskDefinition.ps1') -Collect -NoOpen -OutputPath $out -ClipboardProvider { if ($global:EcsTestQueue.Count) { $global:EcsTestQueue.Dequeue() } } 6>$null
    Assert-Equal 0 $LASTEXITCODE
    Assert-Equal '一覧|svc-a_3|svc-a_3_JSON|svc-b_3|svc-b_3_JSON' (@((Read-Book $out).Keys) -join '|')
}

Test-Case 'AWS CLI: サービスからタスク定義を取得する (aws コマンドは偽物)' {
    $m = Join-Path $work 'mock'; New-Item -ItemType Directory -Path $m | Out-Null
    $arn = 'arn:aws:ecs:ap-northeast-1:123456789012:'
    $put = { param($n, $t) [IO.File]::WriteAllText((Join-Path $m $n), $t, [Text.Encoding]::GetEncoding(932)) }
    & $put 'list-clusters.json' "{`"clusterArns`":[`"${arn}cluster/c1`"]}"
    & $put 'list-services.json' "{`"serviceArns`":[`"${arn}service/c1/web`",`"${arn}service/c1/api`",`"${arn}service/c1/api2`"]}"
    & $put 'describe-services.json' "{`"services`":[{`"serviceName`":`"api`",`"taskDefinition`":`"${arn}task-definition/svc-a:3`"},{`"serviceName`":`"api2`",`"taskDefinition`":`"${arn}task-definition/svc-a:3`"},{`"serviceName`":`"web`",`"taskDefinition`":`"${arn}task-definition/svc-b:7`"}],`"failures`":[]}"
    & $put 'svc-a_3.json' "{`"taskDefinition`":$min,`"tags`":[{`"key`":`"担当`",`"value`":`"基盤`"}]}"
    & $put 'svc-b_7.json' ('{"taskDefinition":' + $min.Replace('svc-a', 'svc-b').Replace('3', '7') + '}')
    if ($onWindows) {
        [IO.File]::WriteAllText((Join-Path $m 'aws.cmd'), "@echo off`r`nif not `"%2`"==`"describe-task-definition`" (type `"%~dp0%2.json`" & exit /b 0)`r`nset `"T=%4`"`r`nset `"T=%T:*task-definition/=%`"`r`nset `"T=%T::=_%`"`r`ntype `"%~dp0%T%.json`"`r`n")
    } else {
        [IO.File]::WriteAllText((Join-Path $m 'aws'), "#!/bin/sh`nd=`$(dirname `"`$0`")`nif [ `"`$2`" != describe-task-definition ]; then cat `"`$d/`$2.json`"; exit; fi`nt=`${4##*/}`ncat `"`$d/`$(echo `$t | tr : _).json`"`n")
        & chmod +x (Join-Path $m 'aws')
    }
    $path = $env:PATH
    try {
        $env:PATH = $m + [IO.Path]::PathSeparator + $path
        # AWS CLI での取得も、クリップボードの内容を取り込まない
        if ($onWindows) { Set-Clipboard -Value $min.Replace('svc-a', 'svc-old') }
        $out = Join-Path $work 'aws.xlsx'
        $save = Join-Path $work 'saved'
        $r = Invoke-Tool 'Get-EcsTaskDefinition.ps1' @('-Cluster', 'c1', '-SaveDir', $save, '-OutputPath', $out, '-NoOpen')
        Assert-Equal 0 $r.Code $r.Out
        Assert-Equal '一覧|svc-a_3|svc-a_3_JSON|svc-b_7|svc-b_7_JSON' (@((Read-Book $out).Keys) -join '|')
        Assert-True ((@((Read-Book $out)[1].Cells.Values) -join ' ').Contains('基盤')) 'タグの日本語'
        Assert-Equal 'svc-a_3.json|svc-b_7.json' (@(Get-ChildItem $save | Sort-Object Name | ForEach-Object Name) -join '|')
        # 番号で選ぶ
        $out2 = Join-Path $work 'aws2.xlsx'
        $answer = Join-Path $work 'answer.txt'; [IO.File]::WriteAllText($answer, "9`n1-2,3`n")
        $o = Get-Content $answer | & $shell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root 'scripts/Get-EcsTaskDefinition.ps1') -SaveDir $save -OutputPath $out2 -NoOpen 2>&1 | Out-String
        Assert-Equal 0 $LASTEXITCODE $o
        Assert-Equal 5 (Read-Book $out2).Count
        $r = Invoke-Tool 'Get-EcsTaskDefinition.ps1' @('-TaskDefinition', 'nai&calc', '-SaveDir', $save, '-NoOpen')
        Assert-Equal 2 $r.Code $r.Out
    } finally { $env:PATH = $path }
}

if ($onWindows) {
    function Invoke-Bat {
        # bat を cmd で実行する。最後の pause で止まらないよう、標準入力は nul にする
        param([string]$Bat, [string]$Arguments)
        $log = Join-Path $work 'bat.log'
        $p = Start-Process cmd.exe -ArgumentList "/d /s /c `"`"$(Join-Path $root $Bat)`" $Arguments < nul`"" -Wait -PassThru -NoNewWindow -RedirectStandardOutput $log
        return @{ Code = $p.ExitCode; Out = [IO.File]::ReadAllText($log, [Text.Encoding]::GetEncoding(932)) }
    }
    Test-Case 'bat: 本物のクリップボードと、ファイルの変換 (Windows のみ)' {
        Set-Clipboard -Value ([IO.File]::ReadAllText((Join-Path $root 'samples/02_intra-web_cli.json')))
        $out = Join-Path $work 'bat clip.xlsx'
        $r = Invoke-Bat '1_ClipboardToExcel.bat' "-NoOpen -OutputPath `"$out`""
        Assert-Equal 0 $r.Code $r.Out
        $b = Read-Book $out
        Assert-Equal 2 $b.Count
        Assert-True ((@($b[0].Cells.Values) -join ' ').Contains('基盤チーム')) 'クリップボードの日本語'
        # ファイルの変換は、クリップボードにタスク定義があっても取り込まない
        Set-Clipboard -Value $min.Replace('svc-a', 'svc-old')
        $out = Join-Path $work 'bat files.xlsx'
        $r = Invoke-Bat '3_JsonFilesToExcel.bat' "-NoOpen -OutputPath `"$out`" `"$(Join-Path $root 'samples')`""
        Assert-Equal 0 $r.Code $r.Out
        Assert-Equal 7 (Read-Book $out).Count
    }
    Test-Case '複数の取り込み: 本物のコンソールで、コピーを見張って Enter で作る (Windows のみ)' {
        # 起動前の内容 (svc-old) が 1 件目にならないこと、起動後にコピーし直せば取り込むこと、同じ内容の 2 回目を飛ばすことを確かめる。
        # 別のコンソールで起動し、クリップボードが空になってから順にコピーして、そのコンソールに Enter を送る
        $wrapper = Join-Path $work 'collect.ps1'
        $out = Join-Path $work 'collect.xlsx'
        $go = Join-Path $work 'go.txt'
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
    var t = new Thread(() => { while (!File.Exists(file)) Thread.Sleep(100); uint w;
      WriteConsoleInput(GetStdHandle(-10), new[] { new Rec { Type = 1, Down = 1, Repeat = 1, Vk = 13, Scan = 28, Ch = 13 } }, 1, out w); });
    t.IsBackground = true; t.Start(); } }
'@
[EcsKey]::EnterWhen('$go')
& '$(Join-Path $root 'scripts/Convert-EcsTaskDefinition.ps1')' -Collect -NoOpen -OutputPath '$out'
exit `$LASTEXITCODE
"@
        [IO.File]::WriteAllText($wrapper, $code, [Text.UTF8Encoding]::new($true))
        $old = $min.Replace('svc-a', 'svc-old')
        Set-Clipboard -Value $old
        $p = Start-Process $shell -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$wrapper`"" -PassThru -WindowStyle Hidden
        [void]$p.Handle
        try {
            for ($i = 0; $i -lt 100 -and (Get-Clipboard -Raw); $i++) { Start-Sleep -Milliseconds 200 }
            Assert-True (-not (Get-Clipboard -Raw)) '起動前のクリップボードが残っています'
            foreach ($t in $min, $old, $min) { Start-Sleep -Milliseconds 1500; Set-Clipboard -Value $t }
            Start-Sleep -Milliseconds 1500
            [IO.File]::WriteAllText($go, '')
            Assert-True ($p.WaitForExit(30000)) 'Enter で終わりませんでした'
            Assert-Equal 0 $p.ExitCode '終了コード'
        } finally { if (-not $p.HasExited) { $p.Kill() } }
        Assert-Equal '一覧|svc-a_3|svc-a_3_JSON|svc-old_3|svc-old_3_JSON' (@((Read-Book $out).Keys) -join '|')
    }
    Test-Case 'bat は ASCII と CRLF、ps1 と psd1 は BOM 付き' {
        foreach ($f in Get-ChildItem $root -Filter *.bat) {
            $t = [Text.Encoding]::GetEncoding(28591).GetString([IO.File]::ReadAllBytes($f.FullName))
            Assert-True ($t -notmatch '[^\x00-\x7F]' -and $t -notmatch '(?<!\r)\n') $f.Name
        }
        foreach ($f in @(Get-ChildItem $root -Recurse -Include *.ps1, *.psd1)) { $h = [IO.File]::ReadAllBytes($f.FullName); Assert-True ($h[0] -eq 0xEF -and $h[1] -eq 0xBB) $f.Name }
    }
}

Remove-Item -LiteralPath $work -Recurse -Force
Write-Host ("成功 {0} 件 / 失敗 {1} 件" -f $script:Pass, $script:Fail)
if ($script:Fail) { exit 1 }
exit 0
