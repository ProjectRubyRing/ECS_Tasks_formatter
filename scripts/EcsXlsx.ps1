# .xlsx の書き出し。Excel は不要 (Excel を起動せずに ZIP と XML を直接作る)
# シートは New-XlsxSheet で作り、Add-XlsxRow で上から順に行を足す。行の高さは文字数と列幅から見積もって指定する
# (結合したセルは Excel が高さを自動調整しないため)。
#
# セルは @(文字列, 書式, 結合する列数, リンク先) の配列で表す。後ろの 2 つは省ける。リンク先は @(シート名, セル番地)。
# Windows PowerShell は関数の呼び出しとオブジェクトの作成が遅い (1 回 0.1 ミリ秒ほど) ので、セルや文字ごとの処理には使わない。

[void][Reflection.Assembly]::LoadWithPartialName('System.IO.Compression')

$script:BodyFont = 'Meiryo UI'
$script:CodeFont = 'Consolas'
$script:MaxCellChars = 32767
# 1 行に収める表示行数の上限。行の高さは 409 pt までなので、超える分は次の行に分ける
$script:MaxRowLines = 27
# 1 表示行の高さと、セルの上下の余白 (ポイント。Meiryo UI 10 pt)
$script:LinePt = 14.4
$script:RowPadPt = 6.0
# Meiryo UI 10 pt の数字の幅 (ピクセル)。列幅 1 = 数字 1 文字分
$script:DigitPx = 8.0
$script:Invariant = [Globalization.CultureInfo]::InvariantCulture
# 列番号 → 列名 (A から Z まで)
$script:ColumnNames = [string[]]' ABCDEFGHIJKLMNOPQRSTUVWXYZ'.ToCharArray()

# 文字の幅の表 (1 em = 1000、添字は文字コード)。文字コードの順に「幅を文字にしたもの」を個数分並べて作る
$wide = [string]::new([char]1000, 0x1040) +  # 0x2000 から
    [string]::new([char]830, 0xC0) +         # 0x3040 から: ひらがなとカタカナ
    [string]::new([char]1000, 0xAB00) +      # 0x3100 から: 漢字など
    [string]::new([char]0, 0x400) +          # 0xDC00 から: サロゲート ペアの 2 文字目
    [string]::new([char]1000, 0x1F61) +      # 0xE000 から
    [string]::new([char]500, 0x3F) +         # 0xFF61 から: 半角カタカナ
    [string]::new([char]1000, 0x60)          # 0xFFA0 から
# Meiryo UI。ASCII 0x20 から 0x7E までは実際の幅
$script:CharEm = ([string]::new([char]640, 0x2000) + $wide).ToCharArray()
([char[]]@(
    340, 379, 449, 804, 621, 1032, 727, 259, 439, 439, 621, 804, 349, 439, 349, 449, 621, 621, 621, 621, 621, 621, 621, 621, 621, 621,
    430, 430, 804, 804, 804, 531, 1020, 678, 673, 672, 749, 618, 571, 728, 743, 403, 444, 661, 557, 831, 741, 762, 596, 762, 683, 635,
    636, 729, 683, 1001, 669, 631, 651, 439, 621, 439, 804, 621, 621, 580, 608, 507, 608, 577, 335, 607, 618, 254, 329, 551, 254, 959,
    618, 594, 608, 608, 413, 498, 379, 618, 566, 833, 556, 566, 506, 600, 439, 600, 804)).CopyTo($script:CharEm, 0x20)
$script:CharEm[9] = [char]1400
# Consolas (等幅)
$script:MonoEm = ([string]::new([char]550, 0x2000) + $wide).ToCharArray()

# ---------------------------------------------------------------- 書式 (モノトーン)
# Fill / Border がない場合は塗りつぶしなし / 罫線なし
$script:XlsxStyles = [ordered]@{
    default   = @{}
    title     = @{ Size = 16; Bold = $true; Color = '1F1F1F' }
    sub       = @{ Size = 9; Color = '6B6B6B' }
    section   = @{ Size = 11; Bold = $true; Color = 'FFFFFF'; Fill = '1F1F1F' }
    block     = @{ Size = 11; Bold = $true; Color = 'FFFFFF'; Fill = '5C5C5C' }
    group     = @{ Bold = $true; Color = '1F1F1F'; Fill = 'D0D0D0'; Border = $true }
    head      = @{ Size = 9; Bold = $true; Color = '333333'; Fill = 'E6E6E6'; Border = $true; Wrap = $true }
    label     = @{ Color = '262626'; Fill = 'F4F4F4'; Border = $true; Wrap = $true; Top = $true }
    key       = @{ Size = 9; Color = '6B6B6B'; Fill = 'F4F4F4'; Border = $true; Wrap = $true; Top = $true }
    value     = @{ Color = '1F1F1F'; Border = $true; Wrap = $true; Top = $true; Quote = $true }
    note      = @{ Color = '8C8C8C'; Border = $true; Wrap = $true; Top = $true }
    link      = @{ Color = '1F1F1F'; Border = $true; Wrap = $true; Top = $true; Underline = $true; Quote = $true }
    sublink   = @{ Size = 9; Color = '1F1F1F'; Underline = $true }
    codehead  = @{ Size = 9; Bold = $true; Color = 'FFFFFF'; Fill = '1F1F1F' }
    codelink  = @{ Size = 9; Color = 'FFFFFF'; Fill = '1F1F1F'; Underline = $true }
    codeline  = @{ Size = 9; Color = '8C8C8C'; Fill = 'F4F4F4'; Code = $true; Right = $true; Top = $true }
    code      = @{ Color = '1F1F1F'; Code = $true; Quote = $true }
    codewrap  = @{ Color = '1F1F1F'; Code = $true; Quote = $true; Wrap = $true; Top = $true }
}
$script:XlsxStyleIndex = @{}
$i = 0
foreach ($k in $script:XlsxStyles.Keys) { $script:XlsxStyleIndex[$k] = $i; $i++ }
foreach ($st in $script:XlsxStyles.Values) { if (-not $st.Size) { $st.Size = 10 } }
# 同じ順でもう 1 組、上下中央にそろえた書式を後ろに作る (表示が 1 行だけの行に使う)
$script:XlsxCenterOffset = $script:XlsxStyles.Count

# ---------------------------------------------------------------- 文字列
# XML に書けない文字 (制御文字、対になっていないサロゲート) と、Excel がエスケープと解釈する _xHHHH_ の形
$script:XmlBadRx = [regex]::new('[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]')
$script:XmlEscapeRx = [regex]::new('_(?=x[0-9A-Fa-f]{4}_)')
$script:XmlBadEvaluator = [System.Text.RegularExpressions.MatchEvaluator] { param($m) '\u{0:X4}' -f [int]$m.Value[0] }
# 上の置き換えや XML のエスケープが要るかもしれない文字。これがなければ、そのまま XML に書ける
$script:XmlSpecialRx = [regex]::new('[\x00-\x08\x0B-\x1F<>&"\uD800-\uDFFF\uFFFE\uFFFF]|_x')

function ConvertTo-CellText {
    # セルに入れる文字列。XML に書けない文字は \u001B のように見える形にし、改行は LF にそろえる
    param([string]$Text)
    $t = $Text.Replace("`r`n", "`n").Replace("`r", "`n")
    return $script:XmlBadRx.Replace($t, $script:XmlBadEvaluator)
}

function ConvertTo-XmlText {
    param([string]$Text)
    $t = $Text.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;').Replace('"', '&quot;')
    return $script:XmlEscapeRx.Replace($t, '_x005F_')
}

function Get-WrapStarts {
    # 折り返したときの、各表示行の開始位置。空白とハイフンの直後で折り返す
    # Limit: 1 行に入る幅 (1 em = 1000)。Em: 文字の幅の表 (CharEm か MonoEm)
    param([string]$Text, [double]$Limit, [char[]]$Em = $script:CharEm)
    $starts = [System.Collections.Generic.List[int]]::new()
    $starts.Add(0)
    $lf = [char]10; $space = [char]' '; $hyphen = [char]'-'
    $sum = 0; $start = 0; $wrapAt = 0; $sumAtWrap = 0; $i = 0
    foreach ($c in $Text.ToCharArray()) {
        if ($c -ceq $lf) { $start = $i + 1; $starts.Add($start); $sum = 0; $wrapAt = 0 }
        else {
            $w = $Em[$c]
            if ($sum + $w -gt $Limit -and $i -gt $start -and $c -cne $space) {
                if ($wrapAt -gt $start) { $start = $wrapAt; $sum -= $sumAtWrap } else { $start = $i; $sum = 0 }
                $starts.Add($start); $wrapAt = 0
            }
            $sum += $w
            if ($c -ceq $space -or $c -ceq $hyphen) { $wrapAt = $i + 1; $sumAtWrap = $sum }
        }
        $i++
    }
    return , $starts
}

function Split-CellText {
    # 折り返した後の表示行数を数え、1 行の高さに収まらない文字列は分ける。戻り値: Text と Lines (表示行数) のリスト
    param([string]$Text, [double]$Limit, [int]$MaxLines = $script:MaxRowLines)
    $starts = Get-WrapStarts $Text $Limit
    $parts = [System.Collections.Generic.List[object]]::new()
    for ($i = 0; $i -lt $starts.Count; $i += $MaxLines) {
        $from = $starts[$i]
        $isLast = $i + $MaxLines -ge $starts.Count
        $to = if ($isLast) { $Text.Length } else { $starts[$i + $MaxLines] }
        # 分け目の改行は行の区切りになるので除く
        if (-not $isLast -and $Text[$to - 1] -ceq [char]10) { $to-- }
        $n = [Math]::Min($MaxLines, $starts.Count - $i)
        # 末尾の改行だけでできる空の行は、高さに数えない
        if ($isLast -and $n -gt 1 -and $starts[$starts.Count - 1] -eq $Text.Length) { $n-- }
        $parts.Add(@{ Text = $Text.Substring($from, $to - $from); Lines = $n })
    }
    return , $parts
}

function Split-LongText {
    # セルの文字数の上限 (32,767 文字) で分ける。サロゲート ペアの途中では切らない
    param([string]$Text, [int]$Max = $script:MaxCellChars)
    $parts = [System.Collections.Generic.List[string]]::new()
    $p = 0
    while ($Text.Length - $p -gt $Max) {
        $n = $Max
        if ([char]::IsHighSurrogate($Text[$p + $n - 1])) { $n-- }
        $parts.Add($Text.Substring($p, $n)); $p += $n
    }
    $parts.Add($Text.Substring($p))
    return , $parts
}

# ---------------------------------------------------------------- シート
function New-XlsxSheet {
    # Widths: A 列からの列幅。FreezeRows: 上部に固定する行数
    param([string]$Name, [double[]]$Widths, [int]$FreezeRows = 0)
    return [pscustomobject]@{
        Name = $Name; Widths = $Widths; FreezeRows = $FreezeRows
        Xml = [Text.StringBuilder]::new(); Row = 0
        Merges = [System.Collections.Generic.List[string]]::new()
        Links = [System.Collections.Generic.List[object]]::new()
        SpanPx = @{}
    }
}

function Get-SpanPx {
    # Col 列から Span 列分の、文字を置ける幅 (ピクセル)
    param($Sheet, [int]$Col, [int]$Span)
    $w = 0.0
    for ($i = 0; $i -lt $Span; $i++) { $w += $Sheet.Widths[$Col - 1 + $i] }
    # セルの左右の余白、字下げ、見積もりの誤差の分を引く
    return ($w * $script:DigitPx - 18) * 0.96
}

function Add-XlsxRow {
    # 1 行を足す。戻り値: 行番号。高さに収まらない値は「(続き)」の行に分ける
    # 最もよく通る処理なので、Windows PowerShell で遅い書き方は避ける (「$x = if ...」の形、配列の範囲外を読む $cell[3] など)
    param($Sheet, [object[]]$Cells, [int]$StartCol = 2, [double]$Height = 0)
    $names = $script:ColumnNames; $styles = $script:XlsxStyles; $index = $script:XlsxStyleIndex
    $specialRx = $script:XmlSpecialRx; $em = $script:CharEm; $spanPx = $Sheet.SpanPx; $xml = $Sheet.Xml
    $count = $Cells.Count
    $texts = [string[]]::new($count)
    $spans = [int[]]::new($count)
    $special = [bool[]]::new($count)
    $parts = $null                 # 行を分けるセルがあるときだけ使う: セルの順番 → 分けた文字列
    $lines = 1; $rows = 1
    $col = $StartCol
    for ($i = 0; $i -lt $count; $i++) {
        $cell = $Cells[$i]
        $t = [string]$cell[0]
        if ($specialRx.IsMatch($t)) { $special[$i] = $true; $t = ConvertTo-CellText $t }
        $span = 1
        if ($cell.Count -gt 2 -and $cell[2]) { $span = $cell[2] }
        $spans[$i] = $span
        $style = $styles[$cell[1]]
        if ($style.Wrap) {
            $key = $col * 100 + $span
            $px = $spanPx[$key]
            if ($null -eq $px) { $px = Get-SpanPx $Sheet $col $span; $spanPx[$key] = $px }
            # 1 行に入る幅 (1 em = 1000)。太字は 1 割ほど幅が広い
            $limit = $px * 750.0 / $style.Size
            if ($style.Bold) { $limit /= 1.1 }
            # ほとんどの値は 1 行に収まるので、先に文字数と合計の幅だけで調べる
            $oneLine = $t.IndexOf([char]10) -lt 0
            if ($oneLine -and $t.Length * 1050 -gt $limit) {
                $sum = 0
                foreach ($c in $t.ToCharArray()) { $sum += $em[$c] }
                $oneLine = $sum -le $limit
            }
            if (-not $oneLine) {
                $split = Split-CellText $t $limit
                $t = $split[0].Text
                if ($split[0].Lines -gt $lines) { $lines = $split[0].Lines }
                if ($split.Count -gt 1) {
                    if ($null -eq $parts) { $parts = @{} }
                    $parts[$i] = $split
                    if ($split.Count -gt $rows) { $rows = $split.Count }
                }
            }
        } elseif ($t.Length -gt $script:MaxCellChars) {
            # 見出しは分けられないので、セルの上限で切る (見出しに使う値は、項目としても別に出している)
            $t = (Split-LongText $t ($script:MaxCellChars - 1))[0] + '…'
        }
        $texts[$i] = $t
        $col += $span
    }

    $first = $Sheet.Row + 1
    for ($k = 0; $k -lt $rows; $k++) {
        if ($k -gt 0) {
            $lines = 1
            for ($i = 0; $i -lt $count; $i++) {
                $texts[$i] = ''
                $split = $parts[$i]
                if ($null -ne $split -and $k -lt $split.Count) {
                    $texts[$i] = $split[$k].Text
                    if ($split[$k].Lines -gt $lines) { $lines = $split[$k].Lines }
                } elseif ($i -eq 0) { $texts[$i] = '(続き)' }
            }
        }
        $r = $first + $k
        # 表示が 1 行だけの行は、上下中央にそろえた書式を使う
        $offset = 0
        if ($lines -eq 1) { $offset = $script:XlsxCenterOffset }
        $h = $Height
        if ($h -le 0) { $h = [Math]::Min(409, $lines * $script:LinePt + $script:RowPadPt) }
        [void]$xml.Append("<row r=""$r"" ht=""").Append($h.ToString($script:Invariant)).Append('" customHeight="1">')
        $col = $StartCol
        for ($i = 0; $i -lt $count; $i++) {
            $cell = $Cells[$i]
            $s = $index[$cell[1]] + $offset
            $name = $names[$col]
            $t = $texts[$i]
            if ($t) {
                if ($special[$i]) { $t = ConvertTo-XmlText $t }
                [void]$xml.Append("<c r=""$name$r"" s=""$s"" t=""inlineStr""><is><t xml:space=""preserve"">$t</t></is></c>")
            } else { [void]$xml.Append("<c r=""$name$r"" s=""$s""/>") }
            if ($spans[$i] -gt 1) {
                for ($j = 1; $j -lt $spans[$i]; $j++) { $col++; $lastName = $names[$col]; [void]$xml.Append("<c r=""$lastName$r"" s=""$s""/>") }
                $Sheet.Merges.Add("$name${r}:$lastName$r")
            }
            if ($cell.Count -gt 3) { $Sheet.Links.Add(@{ Ref = "$name$r"; Target = $cell[3] }) }
            $col++
        }
        [void]$xml.Append('</row>')
    }
    $Sheet.Row = $first + $rows - 1
    return $first
}

function Add-XlsxGap {
    param($Sheet, [double]$Height = 10)
    $Sheet.Row++
    [void]$Sheet.Xml.Append("<row r=""$($Sheet.Row)"" ht=""$($Height.ToString($script:Invariant))"" customHeight=""1""/>")
}

function New-SheetName {
    # Excel のシート名の制約 (31 文字、使えない記号、重複、予約名 History) に合わせる。
    # 長い名前は、サービスの違いが出やすい末尾を多く残して途中を「~」で省く。Suffix は必ず残す
    param([string]$Name, [string]$Suffix, [System.Collections.Generic.HashSet[string]]$Used)
    $n = ($Name -replace '[\x00-\x1F\x7F\\/\?\*\[\]:'']', '_').Trim()
    if (-not $n) { $n = 'Sheet' }
    $no = 1
    while ($true) {
        $tail = $(if ($no -gt 1) { "($no)" } else { '' }) + $Suffix
        $max = 31 - $tail.Length
        $s = $n
        if ($s.Length -gt $max) { $s = $s.Substring(0, 9) + '~' + $s.Substring($s.Length - ($max - 10)) }
        $s += $tail
        if ($s -ne 'History' -and $Used.Add($s.ToLowerInvariant())) { return $s }
        $no++
    }
}

# ---------------------------------------------------------------- ブックの書き出し
function Get-StylesXml {
    $fonts = [System.Collections.Generic.List[string]]::new()
    $fills = [System.Collections.Generic.List[string]]::new()
    $fills.Add('<fill><patternFill patternType="none"/></fill>')
    $fills.Add('<fill><patternFill patternType="gray125"/></fill>')
    $xfs = [Text.StringBuilder]::new()
    foreach ($n in 0..($script:XlsxStyles.Count * 2 - 1)) {
        $st = $script:XlsxStyles[$n % $script:XlsxStyles.Count]
        $top = $st.Top -and $n -lt $script:XlsxStyles.Count
        $name = if ($st.Code) { $script:CodeFont } else { $script:BodyFont }
        $color = if ($st.Color) { $st.Color } else { '1F1F1F' }
        $f = '<font>' + $(if ($st.Bold) { '<b/>' }) + $(if ($st.Underline) { '<u/>' }) + "<sz val=""$($st.Size)""/><color rgb=""FF$color""/><name val=""$name""/><family val=""$(if ($st.Code) { 3 } else { 2 })""/></font>"
        $fi = $fonts.IndexOf($f); if ($fi -lt 0) { $fonts.Add($f); $fi = $fonts.Count - 1 }
        $li = 0
        if ($st.Fill) {
            $l = "<fill><patternFill patternType=""solid""><fgColor rgb=""FF$($st.Fill)""/><bgColor indexed=""64""/></patternFill></fill>"
            $li = $fills.IndexOf($l); if ($li -lt 0) { $fills.Add($l); $li = $fills.Count - 1 }
        }
        $bi = if ($st.Border) { 1 } else { 0 }
        $al = '<alignment vertical="' + $(if ($top) { 'top' } else { 'center' }) + '"' + $(if ($st.Right) { ' horizontal="right"' } elseif ($st.Border -or $st.Fill) { ' horizontal="left" indent="1"' }) + $(if ($st.Wrap) { ' wrapText="1"' }) + '/>'
        [void]$xfs.Append("<xf numFmtId=""0"" fontId=""$fi"" fillId=""$li"" borderId=""$bi"" xfId=""0""$(if ($st.Quote) { ' quotePrefix="1"' }) applyFont=""1"" applyFill=""1"" applyBorder=""1"" applyAlignment=""1"">$al</xf>")
    }
    $line = ''
    foreach ($n in 'left', 'right', 'top', 'bottom') { $line += "<$n style=""thin""><color rgb=""FFBFBFBF""/></$n>" }
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        "<fonts count=""$($fonts.Count)"">$($fonts -join '')</fonts><fills count=""$($fills.Count)"">$($fills -join '')</fills>" +
        "<borders count=""2""><border><left/><right/><top/><bottom/><diagonal/></border><border>$line<diagonal/></border></borders>" +
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
        "<cellXfs count=""$($script:XlsxStyles.Count * 2)"">$xfs</cellXfs>" +
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
}

function Write-ZipText {
    param($Zip, [string]$Name, [string[]]$Text)
    $entry = $Zip.CreateEntry($Name, [IO.Compression.CompressionLevel]::Optimal)
    $w = [IO.StreamWriter]::new($entry.Open(), [Text.UTF8Encoding]::new($false))
    try { foreach ($t in $Text) { $w.Write($t) } } finally { $w.Dispose() }
}

function Get-SheetXmlParts {
    param($Sheet, [bool]$Selected)
    $last = $script:ColumnNames[$Sheet.Widths.Length] + [Math]::Max(1, $Sheet.Row)
    $h = [Text.StringBuilder]::new()
    [void]$h.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>')
    [void]$h.Append("<dimension ref=""A1:$last""/><sheetViews><sheetView showGridLines=""0""$(if ($Selected) { ' tabSelected="1"' }) workbookViewId=""0"">")
    if ($Sheet.FreezeRows -gt 0) {
        $tl = "A$($Sheet.FreezeRows + 1)"
        [void]$h.Append("<pane ySplit=""$($Sheet.FreezeRows)"" topLeftCell=""$tl"" activePane=""bottomLeft"" state=""frozen""/><selection pane=""bottomLeft"" activeCell=""$tl"" sqref=""$tl""/>")
    }
    [void]$h.Append('</sheetView></sheetViews><sheetFormatPr defaultRowHeight="16"/><cols>')
    for ($i = 0; $i -lt $Sheet.Widths.Length; $i++) { [void]$h.Append("<col min=""$($i + 1)"" max=""$($i + 1)"" width=""$($Sheet.Widths[$i].ToString($script:Invariant))"" customWidth=""1""/>") }
    [void]$h.Append('</cols><sheetData>')
    $t = [Text.StringBuilder]::new()
    [void]$t.Append('</sheetData>')
    if ($Sheet.Merges.Count) {
        [void]$t.Append("<mergeCells count=""$($Sheet.Merges.Count)"">")
        foreach ($m in $Sheet.Merges) { [void]$t.Append("<mergeCell ref=""$m""/>") }
        [void]$t.Append('</mergeCells>')
    }
    if ($Sheet.Links.Count) {
        [void]$t.Append('<hyperlinks>')
        foreach ($l in $Sheet.Links) { [void]$t.Append("<hyperlink ref=""$($l.Ref)"" location=""$(ConvertTo-XmlText ("'" + $l.Target[0] + "'!" + $l.Target[1]))""/>") }
        [void]$t.Append('</hyperlinks>')
    }
    [void]$t.Append('<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>')
    [void]$t.Append("<pageSetup paperSize=""9"" orientation=""landscape"" fitToWidth=""1"" fitToHeight=""0""/>")
    [void]$t.Append('<headerFooter><oddFooter>&amp;L&amp;8&amp;A&amp;R&amp;8&amp;P / &amp;N</oddFooter></headerFooter>')
    # 数字だけの文字列に出る「数値が文字列として保存されています」の緑の三角を消す
    [void]$t.Append("<ignoredErrors><ignoredError sqref=""A1:$last"" numberStoredAsText=""1""/></ignoredErrors></worksheet>")
    return @($h.ToString(), $Sheet.Xml.ToString(), $t.ToString())
}

function Save-Xlsx {
    # 書き終えてから目的の名前にする (途中で失敗しても壊れたファイルを残さない)
    param([object[]]$Sheets, [string]$Path)
    $dir = [IO.Path]::GetDirectoryName($Path)
    [void][IO.Directory]::CreateDirectory($dir)
    $temp = [IO.Path]::Combine($dir, '.' + [guid]::NewGuid().ToString('N') + '.tmp')
    $ns = 'http://schemas.openxmlformats.org'
    $xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    try {
        $fs = [IO.File]::Open($temp, [IO.FileMode]::CreateNew)
        try {
            $zip = [IO.Compression.ZipArchive]::new($fs, [IO.Compression.ZipArchiveMode]::Create)
            try {
                $ct = ''; $sh = ''; $rl = ''
                for ($i = 1; $i -le $Sheets.Count; $i++) {
                    $ct += "<Override PartName=""/xl/worksheets/sheet$i.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>"
                    $sh += "<sheet name=""$(ConvertTo-XmlText $Sheets[$i - 1].Name)"" sheetId=""$i"" r:id=""rId$i""/>"
                    $rl += "<Relationship Id=""rId$i"" Type=""$ns/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet$i.xml""/>"
                }
                $sid = "rId$($Sheets.Count + 1)"
                Write-ZipText $zip '[Content_Types].xml' "$xml<Types xmlns=""$ns/package/2006/content-types""><Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/><Default Extension=""xml"" ContentType=""application/xml""/><Override PartName=""/xl/workbook.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml""/><Override PartName=""/xl/styles.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml""/>$ct</Types>"
                Write-ZipText $zip '_rels/.rels' "$xml<Relationships xmlns=""$ns/package/2006/relationships""><Relationship Id=""rId1"" Type=""$ns/officeDocument/2006/relationships/officeDocument"" Target=""xl/workbook.xml""/></Relationships>"
                Write-ZipText $zip 'xl/workbook.xml' "$xml<workbook xmlns=""$ns/spreadsheetml/2006/main"" xmlns:r=""$ns/officeDocument/2006/relationships""><bookViews><workbookView xWindow=""0"" yWindow=""0"" windowWidth=""28800"" windowHeight=""16000"" tabRatio=""850""/></bookViews><sheets>$sh</sheets></workbook>"
                Write-ZipText $zip 'xl/_rels/workbook.xml.rels' "$xml<Relationships xmlns=""$ns/package/2006/relationships"">$rl<Relationship Id=""$sid"" Type=""$ns/officeDocument/2006/relationships/styles"" Target=""styles.xml""/></Relationships>"
                Write-ZipText $zip 'xl/styles.xml' (Get-StylesXml)
                for ($i = 1; $i -le $Sheets.Count; $i++) { Write-ZipText $zip "xl/worksheets/sheet$i.xml" (Get-SheetXmlParts $Sheets[$i - 1] ($i -eq 1)) }
            } finally { $zip.Dispose() }
        } finally { $fs.Dispose() }
        [IO.File]::Move($temp, $Path)
    } finally { if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) } }
}
