# 共通処理: 文字コードの判定、JSON の解析、タスク定義の取り出し、クリップボードの読み取り
#
# JSON は ConvertFrom-Json を使わずに解析する。ConvertFrom-Json には次の問題があり、「書かれている値をそのまま出す」ことができないため。
#   - PowerShell 7 は日時らしい文字列を DateTime に変えてしまう
#   - 大きな数値や小数の表記が変わる (1766000000.123 など)
#   - 大文字と小文字だけが違うキー (dockerLabels など) があるとエラーになる
# 解析結果のノード: Kind (object / array / string / number / bool / null)、Text (値)、Props (Name と Node)、Items、Start / End (元の文字列での位置)

$script:JsonTokenRx = [regex]::new('\G[\s\uFEFF]*(?:(?<p>[{}\[\]:,])|"(?<s>[^"\\\x00-\x1F]*(?:\\(?:["\\/bfnrt]|u[0-9A-Fa-f]{4})[^"\\\x00-\x1F]*)*)"|(?<n>-?(?:0|[1-9][0-9]*)(?:\.[0-9]+)?(?:[eE][+-]?[0-9]+)?)|(?<w>true|false|null)|(?<e>\z))')
$script:JsonEscapeRx = [regex]::new('\\(?:u([0-9A-Fa-f]{4})|(.))')
$script:JsonEscapeEvaluator = [System.Text.RegularExpressions.MatchEvaluator] {
    param($m)
    if ($m.Groups[1].Success) { return [string][char][Convert]::ToInt32($m.Groups[1].Value, 16) }
    switch -CaseSensitive ($m.Groups[2].Value) {
        'n' { return "`n" }
        't' { return "`t" }
        'r' { return "`r" }
        'b' { return [string][char]8 }
        'f' { return [string][char]12 }
        default { return $m.Groups[2].Value }
    }
}

function Get-ToolRoot { return (Split-Path -Parent $PSScriptRoot) }

function Get-ToolConfig {
    $cfg = @{ OpenOutput = $true; AwsProfile = ''; AwsRegion = '' }
    $path = Join-Path (Get-ToolRoot) 'config.psd1'
    if (Test-Path -LiteralPath $path) {
        $user = Import-PowerShellDataFile -LiteralPath $path
        foreach ($k in @($user.Keys)) { $cfg[$k] = $user[$k] }
    }
    return $cfg
}

function Resolve-ToolPath {
    # 相対パスは PowerShell の現在のフォルダを基準にする
    param([string]$Path)
    return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
}

function ConvertFrom-TextBytes {
    # BOM、UTF-16、UTF-8、Shift_JIS の順に判定して文字列にする
    param([byte[]]$Bytes)
    $n = $Bytes.Length
    if ($n -ge 3 -and $Bytes[0] -eq 0xEF -and $Bytes[1] -eq 0xBB -and $Bytes[2] -eq 0xBF) { return [Text.Encoding]::UTF8.GetString($Bytes, 3, $n - 3) }
    if ($n -ge 2 -and $Bytes[0] -eq 0xFF -and $Bytes[1] -eq 0xFE) { return [Text.Encoding]::Unicode.GetString($Bytes, 2, $n - 2) }
    if ($n -ge 2 -and $Bytes[0] -eq 0xFE -and $Bytes[1] -eq 0xFF) { return [Text.Encoding]::BigEndianUnicode.GetString($Bytes, 2, $n - 2) }
    # BOM のない UTF-16。JSON の先頭は必ず ASCII なので、0 の位置で分かる
    if ($n -ge 2 -and $Bytes[1] -eq 0 -and $Bytes[0] -ne 0) { return [Text.Encoding]::Unicode.GetString($Bytes) }
    if ($n -ge 2 -and $Bytes[0] -eq 0 -and $Bytes[1] -ne 0) { return [Text.Encoding]::BigEndianUnicode.GetString($Bytes) }
    try { return [Text.UTF8Encoding]::new($false, $true).GetString($Bytes) }
    catch { return [Text.Encoding]::GetEncoding(932).GetString($Bytes) }
}

# ---------------------------------------------------------------- JSON の解析
function Get-JsonPositionText {
    param([string]$Text, [int]$Pos)
    if ($Pos -gt $Text.Length) { $Pos = $Text.Length }
    $before = $Text.Substring(0, $Pos)
    $line = $before.Split("`n").Length
    return ('{0} 行目の {1} 文字目' -f $line, ($Pos - ($before.LastIndexOf("`n") + 1) + 1))
}

function Stop-JsonParse {
    param([string]$Message, [int]$Pos)
    throw ('{0} ({1})' -f $Message, (Get-JsonPositionText $script:JsonText $Pos))
}

function Read-JsonToken {
    # 次のトークンを $script:Tok に入れる
    $m = $script:JsonTokenRx.Match($script:JsonText, $script:JsonPos)
    if (-not $m.Success) {
        $p = $script:JsonPos
        while ($p -lt $script:JsonText.Length -and ([char]::IsWhiteSpace($script:JsonText[$p]) -or $script:JsonText[$p] -eq [char]0xFEFF)) { $p++ }
        if ($script:JsonText[$p] -eq '"') {
            $rest = $script:JsonText.Substring($p + 1)
            if ($rest -match '^[^"\\\x00-\x1F]*(?:\\.[^"\\\x00-\x1F]*)*\z') { Stop-JsonParse 'JSON が文字列の途中で切れています。先頭の { から末尾の } まで全体をコピーしてください。' $p }
            if ($rest -match '^[^"\\\x00-\x1F]*(?:\\.[^"\\\x00-\x1F]*)*[\r\n]') { Stop-JsonParse 'JSON の文字列の途中に改行が入っています。画面の折り返しごとコピーした可能性があります。' $p }
            Stop-JsonParse 'JSON の文字列に使えない文字があります。' $p
        }
        Stop-JsonParse ('JSON として読めない文字「{0}」があります。' -f $script:JsonText[$p]) $p
    }
    $script:JsonPos = $m.Index + $m.Length
    if ($m.Groups['p'].Success) { $script:Tok = @{ T = $m.Groups['p'].Value; Start = $m.Groups['p'].Index } }
    elseif ($m.Groups['s'].Success) { $script:Tok = @{ T = 's'; V = $m.Groups['s'].Value; Start = $m.Groups['s'].Index - 1 } }
    elseif ($m.Groups['n'].Success) { $script:Tok = @{ T = 'n'; V = $m.Groups['n'].Value; Start = $m.Groups['n'].Index } }
    elseif ($m.Groups['w'].Success) { $script:Tok = @{ T = 'w'; V = $m.Groups['w'].Value; Start = $m.Groups['w'].Index } }
    else { $script:Tok = @{ T = 'e'; Start = $script:JsonText.Length } }
}

function New-JsonNode {
    param([string]$Kind, $Text, $Props, $Items, [int]$Start)
    return [pscustomobject]@{ Kind = $Kind; Text = $Text; Props = $Props; Items = $Items; Start = $Start; End = $script:JsonPos }
}

function Expand-JsonString {
    param([string]$Raw)
    if ($Raw.IndexOf('\') -lt 0) { return $Raw }
    return $script:JsonEscapeRx.Replace($Raw, $script:JsonEscapeEvaluator)
}

$script:JsonCutMessage = 'JSON が途中で切れています。先頭の { から末尾の } まで全体をコピーしてください。'

function Read-JsonValue {
    # $script:Tok を先頭とする値を読む
    param([int]$Depth)
    if ($Depth -gt 100) { Stop-JsonParse 'JSON の入れ子が深すぎます。' $script:Tok.Start }
    $t = $script:Tok
    switch -CaseSensitive ($t.T) {
        's' { return (New-JsonNode 'string' (Expand-JsonString $t.V) $null $null $t.Start) }
        'n' { return (New-JsonNode 'number' $t.V $null $null $t.Start) }
        'w' { return (New-JsonNode $(if ($t.V -ceq 'null') { 'null' } else { 'bool' }) $t.V $null $null $t.Start) }
        'e' { Stop-JsonParse $script:JsonCutMessage $t.Start }
        '{' {
            $props = [System.Collections.Generic.List[object]]::new()
            Read-JsonToken
            if ($script:Tok.T -ceq '}') { return (New-JsonNode 'object' $null $props $null $t.Start) }
            while ($true) {
                if ($script:Tok.T -ceq 'e') { Stop-JsonParse $script:JsonCutMessage $script:Tok.Start }
                if ($script:Tok.T -cne 's') { Stop-JsonParse 'JSON のキー (" で囲んだ文字列) があるはずの位置です。' $script:Tok.Start }
                $name = Expand-JsonString $script:Tok.V
                Read-JsonToken
                if ($script:Tok.T -ceq 'e') { Stop-JsonParse $script:JsonCutMessage $script:Tok.Start }
                if ($script:Tok.T -cne ':') { Stop-JsonParse 'JSON のキーの後に : がありません。' $script:Tok.Start }
                Read-JsonToken
                $props.Add([pscustomobject]@{ Name = $name; Node = (Read-JsonValue ($Depth + 1)) })
                Read-JsonToken
                if ($script:Tok.T -ceq '}') { break }
                if ($script:Tok.T -ceq 'e') { Stop-JsonParse $script:JsonCutMessage $script:Tok.Start }
                if ($script:Tok.T -cne ',') { Stop-JsonParse 'JSON の項目の間に , がありません。' $script:Tok.Start }
                Read-JsonToken
            }
            return (New-JsonNode 'object' $null $props $null $t.Start)
        }
        '[' {
            $items = [System.Collections.Generic.List[object]]::new()
            Read-JsonToken
            if ($script:Tok.T -ceq ']') { return (New-JsonNode 'array' $null $null $items $t.Start) }
            while ($true) {
                $items.Add((Read-JsonValue ($Depth + 1)))
                Read-JsonToken
                if ($script:Tok.T -ceq ']') { break }
                if ($script:Tok.T -ceq 'e') { Stop-JsonParse $script:JsonCutMessage $script:Tok.Start }
                if ($script:Tok.T -cne ',') { Stop-JsonParse 'JSON の配列の要素の間に , がありません。' $script:Tok.Start }
                Read-JsonToken
            }
            return (New-JsonNode 'array' $null $null $items $t.Start)
        }
        default { Stop-JsonParse ('JSON の値があるはずの位置に「{0}」があります。' -f $t.T) $t.Start }
    }
}

function ConvertFrom-EcsJson {
    # 戻り値: 最上位の値のリスト。複数の JSON を続けて並べたもの (AWS CLI の結果を追記したファイルなど) も読む
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { throw '内容が空です。' }
    $script:JsonText = $Text
    $script:JsonPos = 0
    $roots = [System.Collections.Generic.List[object]]::new()
    Read-JsonToken
    while ($script:Tok.T -cne 'e') {
        $roots.Add((Read-JsonValue 0))
        Read-JsonToken
        if ($script:Tok.T -ceq ',') { Read-JsonToken }
    }
    return , $roots
}

function Get-JsonProp {
    # オブジェクトの子ノード。なければ $null (キーの大文字と小文字は区別する)
    param($Node, [string]$Name)
    if ($null -eq $Node -or $Node.Kind -ne 'object') { return $null }
    foreach ($p in $Node.Props) { if ($p.Name -ceq $Name) { return $p.Node } }
    return $null
}

function Get-JsonText {
    # 'a.b' の形のパスにある値の文字列。なければ空文字
    param($Node, [string]$Path)
    foreach ($k in $Path.Split('.')) { $Node = Get-JsonProp $Node $k }
    if ($null -eq $Node -or $Node.Kind -in @('object', 'array', 'null')) { return '' }
    return [string]$Node.Text
}

# ---------------------------------------------------------------- タスク定義の取り出し
function Add-EcsDefinition {
    param($Node, $List)
    if ($Node.Kind -eq 'array') { foreach ($i in $Node.Items) { Add-EcsDefinition $i $List }; return }
    if ($Node.Kind -ne 'object') { return }
    if ($null -ne (Get-JsonProp $Node 'containerDefinitions')) {
        $List.Add([pscustomobject]@{ Def = $Node; Envelope = $null; Raw = $Node }); return
    }
    # aws ecs describe-task-definition の結果: { "taskDefinition": { ... }, "tags": [ ... ] }
    $td = Get-JsonProp $Node 'taskDefinition'
    if ($null -ne (Get-JsonProp $td 'containerDefinitions')) {
        $List.Add([pscustomobject]@{ Def = $td; Envelope = $Node; Raw = $Node }); return
    }
    $tds = Get-JsonProp $Node 'taskDefinitions'
    if ($null -ne $tds) { Add-EcsDefinition $tds $List }
}

function Get-RawSlice {
    # ノードの範囲を元の文字列のまま切り出す。行の先頭にあるノードは、2 行目以降と桁がそろうように字下げも含める
    param([string]$Text, $Node)
    $s = $Node.Start
    while ($s -gt 0 -and ($Text[$s - 1] -eq ' ' -or $Text[$s - 1] -eq "`t")) { $s-- }
    if ($s -gt 0 -and $Text[$s - 1] -ne "`n") { $s = $Node.Start }
    return $Text.Substring($s, $Node.End - $s)
}

function Get-EcsTaskDefinition {
    # 文字列からタスク定義をすべて取り出す。戻り値: Def / Envelope / RawText / Source / Family / Revision のリスト
    param([string]$Text, [string]$Source)
    $roots = ConvertFrom-EcsJson $Text
    $found = [System.Collections.Generic.List[object]]::new()
    foreach ($r in $roots) { Add-EcsDefinition $r $found }
    if ($found.Count -eq 0) {
        $r = $roots[0]
        if ($null -ne (Get-JsonProp $r 'services')) { throw 'サービスの情報 (describe-services の結果) です。タスク定義の JSON を指定してください。' }
        if ($null -ne (Get-JsonProp $r 'taskDefinitionArns')) { throw 'タスク定義の一覧 (list-task-definitions の結果) です。タスク定義の JSON を指定してください。' }
        if ($null -ne (Get-JsonProp $r 'Resources') -or $null -ne (Get-JsonProp $r 'ContainerDefinitions')) { throw 'CloudFormation のテンプレートには対応していません。ECS のコンソールの「JSON」タブの内容を指定してください。' }
        throw 'ECS のタスク定義ではありません (containerDefinitions がありません)。'
    }
    $result = [System.Collections.Generic.List[object]]::new()
    foreach ($f in $found) {
        $raw = if ($found.Count -eq 1 -and $roots.Count -eq 1) { $Text } else { Get-RawSlice $Text $f.Raw }
        $family = Get-JsonText $f.Def 'family'
        $revision = Get-JsonText $f.Def 'revision'
        # family がない場合は ARN の末尾 (family:revision) から補う
        if ((-not $family -or -not $revision) -and (Get-JsonText $f.Def 'taskDefinitionArn') -match 'task-definition/([^:/]+):([0-9]+)$') {
            if (-not $family) { $family = $Matches[1] }
            if (-not $revision) { $revision = $Matches[2] }
        }
        $result.Add([pscustomobject]@{ Def = $f.Def; Envelope = $f.Envelope; RawText = $raw; Source = $Source; Family = $family; Revision = $revision })
    }
    return , $result
}

function Get-EcsDefinitionKey {
    # 同じ内容の取り込みを 1 回にするためのキー (改行コードと前後の空白の違いは同じとみなす)
    param($Item)
    return ($Item.RawText -replace "`r`n?", "`n").Trim([char[]]@(' ', "`t", "`n", [char]0xFEFF))
}

function Get-EcsDisplayName {
    param($Item)
    $n = if ($Item.Family) { $Item.Family } else { '(family なし)' }
    if ($Item.Revision) { $n += ':' + $Item.Revision }
    return $n
}

# ---------------------------------------------------------------- クリップボード
function Read-ClipboardText {
    # 他のアプリがクリップボードを使っている瞬間は読めないため、空のときは少し待って読み直す
    param([int]$Retry = 5)
    for ($i = 0; $i -lt $Retry; $i++) {
        $t = $null
        try { $t = Get-Clipboard -Raw -ErrorAction Stop } catch { Write-Verbose $_.Exception.Message }
        if (-not [string]::IsNullOrEmpty([string]$t)) { return [string]$t }
        if ($i -lt $Retry - 1) { Start-Sleep -Milliseconds 100 }
    }
    return ''
}

function Clear-ClipboardText {
    # クリップボードを空にする。戻り値: 空にできたら $true (他のアプリが使っている瞬間は失敗するため、少し待ってやり直す)
    param([int]$Retry = 10)
    for ($i = 0; $i -lt $Retry; $i++) {
        try { Set-Clipboard -Value $null -ErrorAction Stop; return $true } catch { Write-Verbose $_.Exception.Message }
        Start-Sleep -Milliseconds 100
    }
    return $false
}
