# .xlsx の書き出し。Excel は不要 (Excel を起動せずに ZIP と XML を直接作る)
# シートは New-XlsxSheet で作り、Add-XlsxRow で上から順に行を足す。行の高さは文字数と列幅から見積もって指定する
# (結合したセルは Excel が高さを自動調整しないため)。

Add-Type -AssemblyName System.IO.Compression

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

# Meiryo UI の文字幅 (1 em = 1000。ASCII 0x20 から 0x7E まで)
$script:GlyphW = [int[]]@(
    340, 379, 449, 804, 621, 1032, 727, 259, 439, 439, 621, 804, 349, 439, 349, 449, 621, 621, 621, 621, 621, 621, 621, 621, 621, 621,
    430, 430, 804, 804, 804, 531, 1020, 678, 673, 672, 749, 618, 571, 728, 743, 403, 444, 661, 557, 831, 741, 762, 596, 762, 683, 635,
    636, 729, 683, 1001, 669, 631, 651, 439, 621, 439, 804, 621, 621, 580, 608, 507, 608, 577, 335, 607, 618, 254, 329, 551, 254, 959,
    618, 594, 608, 608, 413, 498, 379, 618, 566, 833, 556, 566, 506, 600, 439, 600, 804)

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
# 同じ順でもう 1 組、上下中央にそろえた書式を後ろに作る (表示が 1 行だけの行に使う)
$script:XlsxCenterOffset = $script:XlsxStyles.Count

# ---------------------------------------------------------------- 文字列
# XML に書けない文字 (制御文字、対になっていないサロゲート) と、Excel がエスケープと解釈する _xHHHH_ の形
$script:XmlBadRx = [regex]::new('[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]')
$script:XmlEscapeRx = [regex]::new('_(?=x[0-9A-Fa-f]{4}_)')
$script:XmlBadEvaluator = [System.Text.RegularExpressions.MatchEvaluator] { param($m) '\u{0:X4}' -f [int]$m.Value[0] }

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

function Get-CharEm {
    param([int]$C)
    if ($C -ge 0x20 -and $C -le 0x7E) { return $script:GlyphW[$C - 0x20] }
    if ($C -eq 9) { return 1400 }
    if ($C -ge 0xDC00 -and $C -le 0xDFFF) { return 0 }
    if ($C -ge 0x3040 -and $C -le 0x30FF) { return 830 }
    if ($C -lt 0x2000) { return 640 }
    return 1000
}

function Get-WrapStarts {
    # 幅 WidthPx で折り返したときの、各表示行の開始位置
    # -Mono: 等幅フォント (Consolas) の幅で計算する
    param([string]$Text, [double]$WidthPx, [double]$Size = 10, [switch]$Mono)
    $starts = [System.Collections.Generic.List[int]]::new()
    $starts.Add(0)
    # 1 em が最も広い文字でも収まる長さなら計算しない
    if ($Text.IndexOf("`n") -lt 0 -and $Text.Length * 1050 * $Size / 750.0 -le $WidthPx) { return , $starts }
    $limit = $WidthPx * 750.0 / $Size
    $em = 0; $break = -1; $emAtBreak = 0; $lineStart = 0
    for ($i = 0; $i -lt $Text.Length; $i++) {
        $c = [int]$Text[$i]
        if ($c -eq 10) { $lineStart = $i + 1; $starts.Add($lineStart); $em = 0; $break = -1; continue }
        $w = if ($Mono -and $c -lt 0x2000) { 550 } else { Get-CharEm $c }
        if ($em + $w -gt $limit -and $i -gt $lineStart -and $c -ne 32) {
            if ($break -gt $lineStart) { $lineStart = $break; $em -= $emAtBreak } else { $lineStart = $i; $em = 0 }
            $starts.Add($lineStart); $break = -1
        }
        $em += $w
        # 空白とハイフンの直後で折り返す
        if ($c -eq 32 -or $c -eq 45) { $break = $i + 1; $emAtBreak = $em }
    }
    return , $starts
}

function Split-CellText {
    # 1 行の高さに収まらない文字列を分ける。戻り値: Text と Lines (表示行数) のリスト
    param([string]$Text, [double]$WidthPx, [double]$Size = 10, [int]$MaxLines = $script:MaxRowLines)
    $starts = Get-WrapStarts $Text $WidthPx $Size
    $parts = [System.Collections.Generic.List[object]]::new()
    for ($i = 0; $i -lt $starts.Count; $i += $MaxLines) {
        $from = $starts[$i]
        $isLast = $i + $MaxLines -ge $starts.Count
        $to = if ($isLast) { $Text.Length } else { $starts[$i + $MaxLines] }
        $s = $Text.Substring($from, $to - $from)
        # 分け目の改行は行の区切りになるので除く
        if (-not $isLast -and $s.EndsWith("`n")) { $s = $s.Substring(0, $s.Length - 1) }
        $n = [Math]::Min($MaxLines, $starts.Count - $i)
        # 末尾の改行だけでできる空の行は、高さに数えない
        if ($isLast -and $n -gt 1 -and $starts[$starts.Count - 1] -eq $Text.Length) { $n-- }
        $parts.Add([pscustomobject]@{ Text = $s; Lines = $n })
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
function Get-ColumnName {
    param([int]$Index)
    $s = ''
    while ($Index -gt 0) { $r = ($Index - 1) % 26; $s = [string][char](65 + $r) + $s; $Index = [int][Math]::Floor(($Index - 1) / 26) }
    return $s
}

function New-XlsxSheet {
    # Widths: A 列からの列幅。FreezeRows: 上部に固定する行数
    param([string]$Name, [double[]]$Widths, [int]$FreezeRows = 0, [switch]$Portrait)
    return [pscustomobject]@{
        Name = $Name; Widths = $Widths; FreezeRows = $FreezeRows; Portrait = [bool]$Portrait
        Xml = [Text.StringBuilder]::new(); Row = 0
        Merges = [System.Collections.Generic.List[string]]::new()
        Links = [System.Collections.Generic.List[object]]::new()
    }
}

function New-Cell {
    # Link: リンク先の (シート名, セル)。Span: 結合する列数
    param([string]$Text, [string]$Style = 'value', [int]$Span = 1, $Link)
    return [pscustomobject]@{ Text = (ConvertTo-CellText $Text); Style = $Style; Span = $Span; Link = $Link }
}

function Get-SpanPx {
    param($Sheet, [int]$Col, [int]$Span)
    $w = 0.0
    for ($i = 0; $i -lt $Span; $i++) { $w += $Sheet.Widths[$Col - 1 + $i] }
    # セルの左右の余白、字下げ、見積もりの誤差の分を引く
    return ($w * $script:DigitPx - 18) * 0.96
}

function Write-XlsxCell {
    param($Sheet, [int]$Col, $Cell, [string]$Text, [bool]$Center)
    $s = $script:XlsxStyleIndex[$Cell.Style] + $(if ($Center) { $script:XlsxCenterOffset } else { 0 })
    $r = $Sheet.Row
    $ref = (Get-ColumnName $Col) + $r
    if ($Text.Length -gt 0) {
        [void]$Sheet.Xml.Append("<c r=""$ref"" s=""$s"" t=""inlineStr""><is><t xml:space=""preserve"">").Append((ConvertTo-XmlText $Text)).Append('</t></is></c>')
    } else { [void]$Sheet.Xml.Append("<c r=""$ref"" s=""$s""/>") }
    for ($i = 1; $i -lt $Cell.Span; $i++) { [void]$Sheet.Xml.Append("<c r=""$((Get-ColumnName ($Col + $i)) + $r)"" s=""$s""/>") }
    if ($Cell.Span -gt 1) { $Sheet.Merges.Add($ref + ':' + (Get-ColumnName ($Col + $Cell.Span - 1)) + $r) }
    if ($null -ne $Cell.Link) { $Sheet.Links.Add([pscustomobject]@{ Ref = $ref; Target = $Cell.Link }) }
}

function Add-XlsxRow {
    # 1 行を足す。戻り値: 行番号。高さに収まらない値は「(続き)」の行に分ける
    param($Sheet, [object[]]$Cells, [int]$StartCol = 2, [double]$Height = 0)
    $col = $StartCol; $parts = @(); $rows = 1
    foreach ($c in $Cells) {
        $st = $script:XlsxStyles[$c.Style]
        $size = if ($st.Size) { [double]$st.Size } else { 10.0 }
        if ($st.Wrap) { $sp = Split-CellText $c.Text (Get-SpanPx $Sheet $col $c.Span) $size }
        else { $sp = @([pscustomobject]@{ Text = $c.Text; Lines = 1 }) }
        $parts += , $sp
        if ($sp.Count -gt $rows) { $rows = $sp.Count }
        $col += $c.Span
    }
    $first = $Sheet.Row + 1
    for ($k = 0; $k -lt $rows; $k++) {
        $Sheet.Row++
        $lines = 1
        foreach ($sp in $parts) { if ($k -lt $sp.Count -and $sp[$k].Lines -gt $lines) { $lines = $sp[$k].Lines } }
        $h = if ($Height -gt 0) { $Height } else { [Math]::Min(409, $lines * $script:LinePt + $script:RowPadPt) }
        [void]$Sheet.Xml.Append("<row r=""$($Sheet.Row)"" ht=""$($h.ToString([Globalization.CultureInfo]::InvariantCulture))"" customHeight=""1"">")
        $col = $StartCol
        for ($i = 0; $i -lt $Cells.Count; $i++) {
            $t = if ($k -lt $parts[$i].Count) { $parts[$i][$k].Text } elseif ($i -eq 0 -and $k -gt 0) { '(続き)' } else { '' }
            Write-XlsxCell $Sheet $col $Cells[$i] $t ($lines -eq 1)
            $col += $Cells[$i].Span
        }
        [void]$Sheet.Xml.Append('</row>')
    }
    return $first
}

function Add-XlsxGap {
    param($Sheet, [double]$Height = 10)
    $Sheet.Row++
    [void]$Sheet.Xml.Append("<row r=""$($Sheet.Row)"" ht=""$($Height.ToString([Globalization.CultureInfo]::InvariantCulture))"" customHeight=""1""/>")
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
        $size = if ($st.Size) { $st.Size } else { 10 }
        $name = if ($st.Code) { $script:CodeFont } else { $script:BodyFont }
        $color = if ($st.Color) { $st.Color } else { '1F1F1F' }
        $f = '<font>' + $(if ($st.Bold) { '<b/>' }) + $(if ($st.Underline) { '<u/>' }) + "<sz val=""$size""/><color rgb=""FF$color""/><name val=""$name""/><family val=""$(if ($st.Code) { 3 } else { 2 })""/></font>"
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
    $side = { param($n) "<$n style=""thin""><color rgb=""FFBFBFBF""/></$n>" }
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        "<fonts count=""$($fonts.Count)"">$($fonts -join '')</fonts><fills count=""$($fills.Count)"">$($fills -join '')</fills>" +
        "<borders count=""2""><border><left/><right/><top/><bottom/><diagonal/></border><border>$(& $side 'left')$(& $side 'right')$(& $side 'top')$(& $side 'bottom')<diagonal/></border></borders>" +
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
    $inv = [Globalization.CultureInfo]::InvariantCulture
    $last = (Get-ColumnName $Sheet.Widths.Length) + [Math]::Max(1, $Sheet.Row)
    $h = [Text.StringBuilder]::new()
    [void]$h.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>')
    [void]$h.Append("<dimension ref=""A1:$last""/><sheetViews><sheetView showGridLines=""0""$(if ($Selected) { ' tabSelected="1"' }) workbookViewId=""0"">")
    if ($Sheet.FreezeRows -gt 0) {
        $tl = "A$($Sheet.FreezeRows + 1)"
        [void]$h.Append("<pane ySplit=""$($Sheet.FreezeRows)"" topLeftCell=""$tl"" activePane=""bottomLeft"" state=""frozen""/><selection pane=""bottomLeft"" activeCell=""$tl"" sqref=""$tl""/>")
    }
    [void]$h.Append('</sheetView></sheetViews><sheetFormatPr defaultRowHeight="16"/><cols>')
    for ($i = 0; $i -lt $Sheet.Widths.Length; $i++) { [void]$h.Append("<col min=""$($i + 1)"" max=""$($i + 1)"" width=""$($Sheet.Widths[$i].ToString($inv))"" customWidth=""1""/>") }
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
    [void]$t.Append("<pageSetup paperSize=""9"" orientation=""$(if ($Sheet.Portrait) { 'portrait' } else { 'landscape' })"" fitToWidth=""1"" fitToHeight=""0""/>")
    [void]$t.Append('<headerFooter><oddFooter>&amp;L&amp;8&amp;A&amp;R&amp;8&amp;P / &amp;N</oddFooter></headerFooter>')
    # 数字だけの文字列に出る「数値が文字列として保存されています」の緑の三角を消す
    [void]$t.Append("<ignoredErrors><ignoredError sqref=""A1:$last"" numberStoredAsText=""1""/></ignoredErrors></worksheet>")
    return @($h.ToString(), $Sheet.Xml.ToString(), $t.ToString())
}

function Save-Xlsx {
    # 書き終えてから目的の名前にする (途中で失敗しても壊れたファイルを残さない)
    param([object[]]$Sheets, [string]$Path)
    $dir = Split-Path -Parent $Path
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $temp = Join-Path $dir ('.' + [guid]::NewGuid().ToString('N') + '.tmp')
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
