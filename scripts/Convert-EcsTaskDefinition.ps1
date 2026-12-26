<#
.SYNOPSIS
  ECS のタスク定義の JSON を、整形したシートと生データのシートを持つ Excel ブックにする。
.DESCRIPTION
  -Clipboard : クリップボードの JSON を変換する。
  -Collect   : コピーするたびに取り込み、Enter でまとめて 1 つのブックにする (複数サービス用)。
               起動したときにクリップボードを空にするので、起動前にコピーした内容は取り込まない。
  -Path      : 指定したファイル、またはフォルダの中の *.json と *.txt を変換する。
  指定なし   : input フォルダの *.json と *.txt を変換する。
  -OutputPath: 出力先の .xlsx。省くと output フォルダに、名前と日時を付けて作る。
  相対パスは、コマンドを実行したフォルダが基準になる。
  AWS には接続しない。Excel も使わずに .xlsx を作り、できたブックを既定のアプリで開く (config.psd1 の OpenOutput、または -NoOpen)。
  終了コード: 0 = 作成した、1 = 変換するものがなかった (または作成をやめた)、2 = 失敗した
#>
[CmdletBinding(PositionalBinding = $false)]
param(
    [switch]$Clipboard,
    [switch]$Collect,
    [Parameter(Position = 0, ValueFromRemainingArguments = $true)][string[]]$Path,
    [string]$OutputPath,
    [switch]$NoOpen,
    # テスト用: クリップボードの代わりに文字列を返す。-Collect では $null を返したところで Enter とみなす
    [scriptblock]$ClipboardProvider
)
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/EcsCommon.ps1"
. "$PSScriptRoot/EcsXlsx.ps1"
. "$PSScriptRoot/EcsWorkbook.ps1"

$items = [System.Collections.Generic.List[object]]::new()
$seen = [System.Collections.Generic.HashSet[string]]::new()
$script:Failed = 0
$script:LastCopy = ''

function Add-SourceText {
    # 取り込んで、結果を表示する。同じ内容は 1 回だけ取り込む
    param([string]$Text, [string]$Source)
    $ignored = 0
    foreach ($d in (Get-EcsTaskDefinition $Text $Source ([ref]$ignored))) {
        $name = Get-EcsDisplayName $d
        if ($seen.Add((Get-EcsDefinitionKey $d))) { $items.Add($d); Write-Line "  [OK] $name" Green }
        else { Write-Line "  [スキップ] $name は取り込み済みです (同じ内容)" DarkGray }
    }
    if ($ignored) { Write-Line "  [注意] $Source には、タスク定義ではない JSON が $ignored 件含まれていました。この分は取り込んでいません。" Yellow }
}

function Add-CopiedText {
    # コピーされた文字列を取り込む。前と同じなら何もしない。戻り値: 取り込めない JSON だったら $false
    param([string]$Text)
    if (-not $Text -or [string]::Equals($Text, $script:LastCopy)) { return $true }
    $script:LastCopy = $Text
    # 「"family": ...」のように先頭の { が欠けたものは、JSON とみなして理由を知らせる
    if ($Text -notmatch '^[\s\uFEFF]*(?:[\{\[]|"[^"\r\n]*"\s*:)') { Write-Line '  JSON ではない内容がコピーされたので、無視しました。' DarkGray; return $true }
    try { Add-SourceText $Text 'クリップボード' }
    catch { Write-Line ('  [NG] ' + (Get-ErrorText $_)) Red; return $false }
    Write-Line "  取り込み済み: $($items.Count) 件   続けてコピーするか、Enter で Excel ブックを作成"
    return $true
}

function Read-CollectedClipboard {
    # コピーを見張って取り込む。戻り値: ブックを作るなら $true
    if ($ClipboardProvider) {
        while ($null -ne ($text = & $ClipboardProvider)) { [void](Add-CopiedText $text) }
        return $true
    }
    try { [void][Console]::KeyAvailable } catch { throw 'この画面ではキー入力を受け取れません。2_ClipboardToExcel_Multi.bat から起動してください。' }
    # 起動前にコピーした内容を 1 件目として取り込まないよう、先に空にする。
    # 読み飛ばすだけにすると、同じ内容をコピーし直しても変化が分からず、取り込めなくなる
    $before = Read-ClipboardText -Retry 1
    if (-not (Clear-ClipboardText)) { $script:LastCopy = $before }
    Write-Line '準備ができました。タスク定義の JSON を 1 件ずつコピーしてください。コピーするだけで取り込みます。' Green
    Write-Line '  (起動前にコピーした内容は取り込みません。必要な場合は、コピーし直してください)' DarkGray
    Write-Line '  Enter: 取り込んだ分で Excel ブックを作成    q: 作成せずに終了' Cyan
    while ($true) {
        while ([Console]::KeyAvailable) {
            $key = [Console]::ReadKey($true)
            if ($key.KeyChar -in 'q', 'ｑ') { return $false }
            if ($key.Key -ne [ConsoleKey]::Enter) { continue }
            # コピーした直後に Enter を押した場合に備えて、最後にもう一度読む
            if (-not (Add-CopiedText (Read-ClipboardText -Retry 3))) {
                Write-Line '  直前のコピーは取り込めませんでした。コピーし直してください。このまま作成する場合は、もう一度 Enter を押してください。' Yellow
            } elseif ($items.Count) { return $true }
            else { Write-Line '  まだ 1 件も取り込んでいません。タスク定義の JSON をコピーしてください。' Yellow }
        }
        [void](Add-CopiedText (Read-ClipboardText -Retry 1))
        [Threading.Thread]::Sleep(300)
    }
}

function Get-InputFile {
    # 変換するファイルのパスの一覧
    $list = [System.Collections.Generic.List[string]]::new()
    $known = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $targets = $Path
    if (-not $Path) {
        $targets = @([IO.Path]::Combine((Get-ToolRoot), 'input'))
        [void][IO.Directory]::CreateDirectory($targets[0])
    }
    foreach ($p in $targets) {
        if ([string]::IsNullOrWhiteSpace($p)) { continue }
        try {
            $full = Resolve-ToolPath $p.Trim().Trim('"')
            if ([IO.File]::Exists($full)) { if ($known.Add($full)) { $list.Add($full) } }
            elseif ([IO.Directory]::Exists($full)) {
                $files = [IO.Directory]::GetFiles($full)
                [Array]::Sort($files)
                foreach ($f in $files) {
                    $hidden = [IO.File]::GetAttributes($f) -band ([IO.FileAttributes]::Hidden -bor [IO.FileAttributes]::System)
                    if (-not $hidden -and [IO.Path]::GetExtension($f) -in '.json', '.txt' -and $known.Add($f)) { $list.Add($f) }
                }
            } else { $script:Failed++; Write-Line "  [NG] ファイルまたはフォルダが見つかりません: $full" Red }
        } catch { $script:Failed++; Write-Line ("  [NG] ${p}: " + (Get-ErrorText $_)) Red }
    }
    return , $list
}

function Get-OutputFile {
    # 出力先を指定していないときのファイル名: output フォルダの <family>_<revision>_<日時>.xlsx
    $stem = "ECS_TaskDefinitions_$($items.Count)"
    if ($items.Count -eq 1) { $stem = "$($items[0].Family)_$($items[0].Revision)".Trim('_') -replace '[^0-9A-Za-z_\-]', '_' }
    if (-not $stem) { $stem = 'ECS_TaskDefinition' }
    if ($stem.Length -gt 80) { $stem = $stem.Substring(0, 80) }
    $stem = [IO.Path]::Combine((Get-ToolRoot), 'output', "${stem}_$([datetime]::Now.ToString('yyyyMMdd_HHmmss', $script:Invariant))")
    $file = "$stem.xlsx"
    for ($i = 2; [IO.File]::Exists($file); $i++) { $file = "${stem}_$i.xlsx" }
    return $file
}

try {
    if (($Clipboard -or $Collect) -and $Path) { throw '-Clipboard と -Collect は、ファイルやフォルダの指定と同時には使えません。' }
    # 出力先の誤りは、取り込みを始める前に知らせる
    $out = if ($OutputPath) { Resolve-OutputFile $OutputPath } else { '' }

    if ($Collect) {
        Write-Line '=== コピーした ECS タスク定義を集めて、1 つの Excel ブックにします ==='
        if (-not (Read-CollectedClipboard)) { Write-Line '作成せずに終了しました。'; exit 1 }
    } elseif ($Clipboard) {
        Write-Line '=== クリップボードの ECS タスク定義を Excel ブックにします ==='
        $text = if ($ClipboardProvider) { [string](& $ClipboardProvider) } else { Read-ClipboardText }
        if ([string]::IsNullOrWhiteSpace($text)) {
            Write-Line 'クリップボードに文字がありません。タスク定義の JSON をコピーしてから、もう一度起動してください。' Yellow
            exit 1
        }
        Add-SourceText $text 'クリップボード'
    } else {
        Write-Line '=== ECS タスク定義の JSON ファイルを Excel ブックにします ==='
        $files = Get-InputFile
        foreach ($f in $files) {
            $name = [IO.Path]::GetFileName($f)
            try { Add-SourceText (ConvertFrom-TextBytes ([IO.File]::ReadAllBytes($f))) $name }
            catch { $script:Failed++; Write-Line "  [NG] ${name}: $(Get-ErrorText $_)" Red }
        }
        if (-not $files.Count -and -not $script:Failed) {
            Write-Line '変換するファイル (*.json、*.txt) がありません。' Yellow
            Write-Line "  $([IO.Path]::Combine((Get-ToolRoot), 'input')) に置くか、3_JsonFilesToExcel.bat にファイルをドラッグ＆ドロップしてください。"
            exit 1
        }
    }
    if (-not $items.Count) { Write-Line '変換できるタスク定義がありませんでした。' Red; exit 2 }

    if (-not $out) { $out = Get-OutputFile }
    Write-Line 'Excel ブックを作成しています...'
    Export-EcsWorkbook $items.ToArray() $out
    Write-Line "完了: $out (タスク定義 $($items.Count) 件)" Green
    if ($script:Failed) { Write-Line "変換できなかったファイルが $($script:Failed) 件あります。上の [NG] の行を確認してください。" Yellow }
} catch {
    Write-Line ('  [NG] ' + (Get-ErrorText $_)) Red
    exit 2
}
if ($NoOpen) { exit 0 }
$open = $true
try { $open = (Get-ToolConfig).OpenOutput } catch { Write-Line (Get-ErrorText $_) Yellow }
if ($open) {
    try { [void][Diagnostics.Process]::Start([Diagnostics.ProcessStartInfo]@{ FileName = $out; UseShellExecute = $true }) }
    catch { Write-Line "ブックを自動で開けませんでした。上の場所から開いてください。($(Get-ErrorText $_))" Yellow }
}
exit 0
