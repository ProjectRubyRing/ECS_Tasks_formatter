# 共通処理: 文字コードの判定、JSON の解析、タスク定義の取り出し、クリップボードの読み取り
#
# JSON は ConvertFrom-Json を使わずに解析する。ConvertFrom-Json には次の問題があり、「書かれている値をそのまま出す」ことができないため。
#   - PowerShell 7 は日時らしい文字列を DateTime に変えてしまう
#   - 大きな数値や小数の表記が変わる (1766000000.123 など)
#   - 大文字と小文字だけが違うキー (dockerLabels など) があるとエラーになる
#
# Write-Host や Test-Path などのコマンドは、最初に使うときのモジュールの読み込みに 0.3 秒以上かかる。
# 起動のたびに待つことになるので、画面表示、ファイル、クリップボードは .NET の機能を直接使う。

class JsonNode {
    [string]$Kind      # object / array / string / number / bool / null
    [string]$Name      # キー (オブジェクトの項目のとき)
    [string]$Text      # 値 (object、array、null では空)
    [System.Collections.Generic.List[object]]$Props   # object の項目 (JsonNode)
    [System.Collections.Generic.List[object]]$Items   # array の要素 (JsonNode)
    [int]$Start        # 元の文字列での範囲 (object と array だけ)
    [int]$End
}

# 1 回の照合で「"キー": 値,」か「値,」をまとめて読む (記号ごとに照合すると、大きな JSON で時間がかかるため)
# 1 = キー、2 = 文字列、3 = 数値 / true / false / null、4 = 後に続く「,」、5 = 開きかっこ
$jsonSpace = '[\s\uFEFF]*'
$jsonChars = '(?>[^"\\\x00-\x1F]*(?:\\(?:["\\/bfnrt]|u[0-9A-Fa-f]{4})[^"\\\x00-\x1F]*)*)'
$jsonLiteral = '-?(?:0|[1-9][0-9]*)(?:\.[0-9]+)?(?:[eE][+-]?[0-9]+)?|true|false|null'
$script:JsonItemRx = [regex]::new("\G$jsonSpace(?:""($jsonChars)""${jsonSpace}:$jsonSpace)?(?:(?:""($jsonChars)""|($jsonLiteral))$jsonSpace(,$jsonSpace)?|([{\[])$jsonSpace)")
$script:JsonCloseRx = [regex]::new("\G[}\]]$jsonSpace(,$jsonSpace)?")
# エラーの説明用: 1 語と、文字列として読めるところまで
$script:JsonWordRx = [regex]::new("\G(?:""$jsonChars""|$jsonLiteral)")
$script:JsonHeadRx = [regex]::new("\G""$jsonChars")

function Write-Line {
    # 画面に 1 行出す (Write-Host の代わり)
    param([string]$Text, $Color)
    if ($null -eq $Color) { $Host.UI.WriteLine($Text) } else { $Host.UI.WriteLine([ConsoleColor]$Color, $Host.UI.RawUI.BackgroundColor, $Text) }
}

function Get-ErrorText {
    # 例外の説明。.NET の呼び出しで起きた例外は「"1" 個の引数を指定して…」で包まれているので、中身の説明を使う
    param($ErrorRecord)
    $e = $ErrorRecord.Exception
    while ($null -ne $e.InnerException) { $e = $e.InnerException }
    return $e.Message
}

function Get-ToolRoot { return [IO.Path]::GetDirectoryName($PSScriptRoot) }

function Get-ToolConfig {
    $cfg = @{ OpenOutput = $true; AwsProfile = ''; AwsRegion = '' }
    $path = [IO.Path]::Combine((Get-ToolRoot), 'config.psd1')
    if ([IO.File]::Exists($path)) {
        # Import-PowerShellDataFile と同じ方法で読む (コードは実行しない)
        $errors = $null
        $table = [Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$errors).Find({ param($a) $a -is [Management.Automation.Language.HashtableAst] }, $false)
        if ($errors.Count) { throw ('config.psd1 の {0} 行目を読み込めません。書き方を確認してください。({1})' -f $errors[0].Extent.StartLineNumber, $errors[0].Message) }
        try { $user = $table.SafeGetValue() } catch { throw "config.psd1 に使えない値があります。値は `$true、`$false、'文字列' のどれかで書いてください。" }
        foreach ($k in @($user.Keys)) { $cfg[$k] = $user[$k] }
    }
    return $cfg
}

function Resolve-ToolPath {
    # 相対パスは、コマンドを実行したフォルダを基準にする
    param([string]$Path)
    return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
}

function Resolve-OutputFile {
    # -OutputPath を確かめて、絶対パスにする
    param([string]$Path)
    $full = Resolve-ToolPath $Path
    if ([IO.Path]::GetExtension($full) -ne '.xlsx') { throw "出力先には、拡張子が .xlsx のファイル名を指定してください: $Path" }
    if ([IO.File]::Exists($full) -or [IO.Directory]::Exists($full)) { throw "出力先に同じ名前のファイルがあります。別の名前を指定してください: $full" }
    return $full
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
function ConvertFrom-EcsJson {
    # 戻り値: 最上位の値 (JsonNode) のリスト。複数の JSON を続けて並べたもの (AWS CLI の結果を追記したファイルなど) も読む
    param([string]$Text)
    if ($Text -notmatch '[^\s\uFEFF]') { throw '内容が空です。' }
    $itemRx = $script:JsonItemRx; $closeRx = $script:JsonCloseRx
    $roots = [System.Collections.Generic.List[object]]::new()
    $open = [System.Collections.Generic.Stack[object]]::new()   # 開いている { と [
    $cur = $null            # いちばん内側の { か [。最上位では $null
    $inObject = $false      # $cur が { か
    $last = 'open'          # 直前に読んだもの: open = 開きかっこ (最初も含む)、comma = 「,」、value = 値
    $pos = 0; $length = $Text.Length
    while ($pos -lt $length) {
        if ($null -ne $cur -and $last -cne 'comma') {
            $c = $Text[$pos]
            if (($inObject -and $c -ceq '}') -or (-not $inObject -and $c -ceq ']')) {
                $m = $closeRx.Match($Text, $pos)
                $cur.End = $pos + 1
                $pos += $m.Length
                if ($m.Groups[1].Success) { $last = 'comma' } else { $last = 'value' }
                [void]$open.Pop()
                if ($open.Count) { $cur = $open.Peek(); $inObject = $null -ne $cur.Props } else { $cur = $null; $inObject = $false }
                continue
            }
            if ($last -ceq 'value') { Stop-JsonParse $Text $pos $cur $last }
        }
        $m = $itemRx.Match($Text, $pos)
        $g = $m.Groups
        # キーは、オブジェクトの中では必要で、それ以外では使えない
        if (-not $m.Success -or $g[1].Success -ne $inObject) { Stop-JsonParse $Text $pos $cur $last }
        if ($open.Count -gt 100) { throw ('JSON の入れ子が深すぎます。 ({0})' -f (Get-JsonPositionText $Text $pos)) }

        $pos += $m.Length
        $node = [JsonNode]::new()
        if ($inObject) {
            $v = $g[1].Value
            # \n や \u3042 を元の文字に戻す。JSON で使えるエスケープの意味は正規表現と同じ (使えないものは照合のときに除いてある)
            if ($v.IndexOf([char]'\') -ge 0) { $v = [regex]::Unescape($v) }
            $node.Name = $v
            $cur.Props.Add($node)
        } elseif ($null -ne $cur) { $cur.Items.Add($node) } else { $roots.Add($node) }

        if ($g[2].Success) {
            $v = $g[2].Value
            if ($v.IndexOf([char]'\') -ge 0) { $v = [regex]::Unescape($v) }
            $node.Kind = 'string'; $node.Text = $v
        } elseif ($g[3].Success) {
            $v = $g[3].Value
            if ($v -ceq 'null') { $node.Kind = 'null' }
            else {
                $node.Text = $v
                if ($v -ceq 'true' -or $v -ceq 'false') { $node.Kind = 'bool' } else { $node.Kind = 'number' }
            }
        } else {
            $node.Start = $g[5].Index
            $inObject = $g[5].Value -ceq '{'
            if ($inObject) { $node.Kind = 'object'; $node.Props = [System.Collections.Generic.List[object]]::new() }
            else { $node.Kind = 'array'; $node.Items = [System.Collections.Generic.List[object]]::new() }
            $open.Push($node); $cur = $node; $last = 'open'
            continue
        }
        if ($g[4].Success) { $last = 'comma' } else { $last = 'value' }
    }
    if ($null -ne $cur) { Stop-JsonParse $Text $pos $cur $last }
    return , $roots
}

function Get-JsonPositionText {
    param([string]$Text, [int]$Pos)
    $before = $Text.Substring(0, [Math]::Min($Pos, $Text.Length))
    return ('{0} 行目の {1} 文字目' -f ($before -split "`n").Length, ($before.Length - $before.LastIndexOf([char]10)))
}

function Get-JsonWord {
    # 位置 Pos の後にある 1 語の種類 (記号はその文字、ほかは string / literal / end)。読めない場合は理由を例外にする (エラーの説明用)
    param([string]$Text, [int]$Pos)
    while ($Pos -lt $Text.Length -and ([char]::IsWhiteSpace($Text[$Pos]) -or $Text[$Pos] -ceq [char]0xFEFF)) { $Pos++ }
    if ($Pos -ge $Text.Length) { return @{ Kind = 'end'; Start = $Pos; Next = $Pos } }
    $c = [string]$Text[$Pos]
    if ('{}[]:,'.Contains($c)) { return @{ Kind = $c; Start = $Pos; Next = $Pos + 1 } }
    $m = $script:JsonWordRx.Match($Text, $Pos)
    if ($m.Success) { return @{ Kind = $(if ($c -ceq '"') { 'string' } else { 'literal' }); Start = $Pos; Next = $Pos + $m.Length } }

    $at = $Pos
    if ($c -ceq '"') {
        $at += $script:JsonHeadRx.Match($Text, $Pos).Length
        $rest = $Text.Substring($at)
        if ($rest -cmatch '^(?:\\(?:u[0-9A-Fa-f]{0,3})?)?\z') { $at = $Pos; $why = 'JSON が文字列の途中で切れています。先頭の { から末尾の } まで全体をコピーしてください。' }
        elseif ($rest -match '^\\?[\r\n]') { $why = 'JSON の文字列の途中に改行が入っています。画面の折り返しごとコピーした可能性があります。' }
        elseif ($rest -match '^\\.') { $why = 'JSON の文字列で「{0}」という書き方は使えません。\ そのものは \\ と書きます。' -f $Matches[0] }
        else { $why = 'JSON の文字列に、そのままでは書けない制御文字 (U+{0:X4}) があります。' -f [int]$rest[0] }
    } elseif ($Text.Substring($Pos) -cmatch '^(?:-|\.|[eE][+-]?|t|tr|tru|f|fa|fal|fals|n|nu|nul)\z') { $why = 'JSON が途中で切れています。先頭の { から末尾の } まで全体をコピーしてください。' }
    else { $why = 'JSON として読めない文字「{0}」があります。' -f [Globalization.StringInfo]::GetNextTextElement($Text, $Pos) }
    throw ('{0} ({1})' -f $why, (Get-JsonPositionText $Text $at))
}

function Stop-JsonParse {
    # 解析できなかった理由を調べて、位置付きの例外にする。Cur と Last は ConvertFrom-EcsJson での状態
    param([string]$Text, [int]$Pos, $Cur, [string]$Last)
    $inObject = $null -ne $Cur -and $Cur.Kind -ceq 'object'
    $why = ''
    $w = Get-JsonWord $Text $Pos
    if ($Last -ceq 'value' -and $w.Kind -cne 'end') {
        $why = if ($w.Kind -in '}', ']') { 'JSON のかっこの対応が合っていません。「{0}」が必要な位置に「{1}」があります。' -f $(if ($inObject) { '}' } else { ']' }), $w.Kind }
        elseif ($inObject) { 'JSON の項目の間に , がありません。' } else { 'JSON の配列の要素の間に , がありません。' }
    } elseif ($Last -ceq 'comma' -and $w.Kind -in '}', ']') { $why = 'JSON の最後の項目の後に余分な , があります。' }
    elseif ($inObject -and $w.Kind -cne 'end') {
        if ($w.Kind -cne 'string') { $why = 'JSON のキー (" で囲んだ文字列) が必要な位置です。' }
        else {
            $w = Get-JsonWord $Text $w.Next
            if ($w.Kind -ceq ':') { $w = Get-JsonWord $Text $w.Next } elseif ($w.Kind -cne 'end') { $why = 'JSON のキーの後に : がありません。' }
        }
    } elseif ($w.Kind -ceq 'string') {
        # 配列や最上位の文字列の後に「:」がある
        $w = Get-JsonWord $Text $w.Next
        if ($w.Kind -ceq ':') { $why = if ($null -eq $Cur) { 'JSON の先頭の { がありません。先頭の { から末尾の } まで全体をコピーしてください。' } else { 'JSON の配列の要素の間に , がありません。' } }
    }
    if (-not $why) {
        $why = if ($w.Kind -ceq 'end') { 'JSON が途中で切れています。先頭の { から末尾の } まで全体をコピーしてください。' } else { 'JSON の値が必要な位置に「{0}」があります。' -f $w.Kind }
    }
    throw ('{0} ({1})' -f $why, (Get-JsonPositionText $Text $w.Start))
}

function Get-JsonProp {
    # オブジェクトの項目。なければ $null (キーの大文字と小文字は区別する)
    param($Node, [string]$Name)
    if ($null -eq $Node -or $null -eq $Node.Props) { return $null }
    foreach ($p in $Node.Props) { if ($p.Name -ceq $Name) { return $p } }
    return $null
}

function Get-JsonText {
    # 'a.b' の形のパスにある値の文字列。なければ空文字
    param($Node, [string]$Path)
    if ($Path.IndexOf([char]'.') -lt 0) { $Node = Get-JsonProp $Node $Path }
    else { foreach ($k in ($Path -split '\.')) { $Node = Get-JsonProp $Node $k } }
    if ($null -eq $Node) { return '' }
    return [string]$Node.Text
}

# ---------------------------------------------------------------- タスク定義の取り出し
function Add-EcsDefinition {
    # Node の中のタスク定義を Found に、それ以外の値を Other に入れる
    param($Node, $Found, $Other)
    if ($Node.Kind -eq 'array') { foreach ($i in $Node.Items) { Add-EcsDefinition $i $Found $Other }; return }
    if ($null -ne (Get-JsonProp $Node 'containerDefinitions')) {
        $Found.Add(@{ Def = $Node; Envelope = $null; Raw = $Node }); return
    }
    # aws ecs describe-task-definition の結果: { "taskDefinition": { ... }, "tags": [ ... ] }
    $td = Get-JsonProp $Node 'taskDefinition'
    if ($null -ne (Get-JsonProp $td 'containerDefinitions')) {
        $Found.Add(@{ Def = $td; Envelope = $Node; Raw = $Node }); return
    }
    $tds = Get-JsonProp $Node 'taskDefinitions'
    if ($null -ne $tds) { Add-EcsDefinition $tds $Found $Other } else { $Other.Add($Node) }
}

function Get-RawSlice {
    # ノードの範囲を元の文字列のまま切り出す。行の先頭にあるノードは、2 行目以降と桁がそろうように字下げも含める
    param([string]$Text, $Node)
    $s = $Node.Start
    while ($s -gt 0 -and ($Text[$s - 1] -ceq ' ' -or $Text[$s - 1] -ceq "`t")) { $s-- }
    if ($s -gt 0 -and $Text[$s - 1] -cne "`n") { $s = $Node.Start }
    return $Text.Substring($s, $Node.End - $s)
}

function Get-EcsTaskDefinition {
    # 文字列からタスク定義をすべて取り出す。戻り値: Def / Envelope / RawText / Source / Family / Revision のリスト
    # Ignored: 一緒に入っていた、タスク定義ではない値の数を受け取る
    param([string]$Text, [string]$Source, [ref]$Ignored)
    $roots = ConvertFrom-EcsJson $Text
    $found = [System.Collections.Generic.List[object]]::new()
    $other = [System.Collections.Generic.List[object]]::new()
    foreach ($r in $roots) { Add-EcsDefinition $r $found $other }
    if ($found.Count -eq 0) {
        $r = $roots[0]
        if ($null -ne (Get-JsonProp $r 'services')) { throw 'サービスの情報 (describe-services の結果) です。タスク定義の JSON を指定してください。' }
        if ($null -ne (Get-JsonProp $r 'taskDefinitionArns')) { throw 'タスク定義の一覧 (list-task-definitions の結果) です。タスク定義の JSON を指定してください。' }
        if ($null -ne (Get-JsonProp $r 'Resources') -or $null -ne (Get-JsonProp $r 'ContainerDefinitions')) { throw 'CloudFormation のテンプレートには対応していません。ECS のコンソールの「JSON」タブの内容を指定してください。' }
        throw 'ECS のタスク定義ではありません (containerDefinitions がありません)。'
    }
    if ($Ignored) { $Ignored.Value = $other.Count }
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
# 他のアプリがクリップボードを使っている瞬間は、読み取りも消去も失敗する。少し待ってやり直す
function Read-ClipboardText {
    param([int]$Retry = 5)
    [void][Reflection.Assembly]::LoadWithPartialName('System.Windows.Forms')
    for ($i = 1; $i -le $Retry; $i++) {
        $t = ''
        try { $t = [Windows.Forms.Clipboard]::GetText() } catch [Runtime.InteropServices.ExternalException] { }
        if ($t) { return $t }
        if ($i -lt $Retry) { [Threading.Thread]::Sleep(100) }
    }
    return ''
}

function Clear-ClipboardText {
    # 戻り値: 空にできたら $true
    param([int]$Retry = 10)
    [void][Reflection.Assembly]::LoadWithPartialName('System.Windows.Forms')
    for ($i = 1; $i -le $Retry; $i++) {
        try { [Windows.Forms.Clipboard]::Clear(); return $true } catch [Runtime.InteropServices.ExternalException] { [Threading.Thread]::Sleep(100) }
    }
    return $false
}
