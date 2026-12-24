<#
.SYNOPSIS
  ECS のタスク定義の JSON を、整形したシートと生データのシートを持つ Excel ブックにする。
.DESCRIPTION
  -Clipboard : クリップボードの JSON を変換する。
  -Collect   : コピーするたびに取り込み、Enter でまとめて 1 つのブックにする (複数サービス用)。
               起動したときにクリップボードを空にするので、起動前にコピーした内容は取り込まない。
  -Path      : 指定したファイル、またはフォルダの中の *.json と *.txt を変換する。
  指定なし   : input フォルダの *.json と *.txt を変換する。
  AWS には接続しない。Excel も使わずに .xlsx を作り、できたブックを既定のアプリで開く (config.psd1 の OpenOutput、または -NoOpen)。
  終了コード: 0 = 作成した、1 = 変換するものがなかった、2 = 失敗した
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
. (Join-Path $PSScriptRoot 'EcsCommon.ps1')
. (Join-Path $PSScriptRoot 'EcsXlsx.ps1')
. (Join-Path $PSScriptRoot 'EcsWorkbook.ps1')

$items = [System.Collections.Generic.List[object]]::new()
$seen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)

function Add-SourceText {
    # 取り込んだ件数を返す。同じ内容は 1 回だけ取り込む
    param([string]$Text, [string]$Source)
    $added = 0
    foreach ($d in (Get-EcsTaskDefinition $Text $Source)) {
        if ($seen.Add((Get-EcsDefinitionKey $d))) {
            $items.Add($d); $added++
            Write-Host ('  [OK] {0}' -f (Get-EcsDisplayName $d)) -ForegroundColor Green
        } else { Write-Host ('  [スキップ] {0} は取り込み済みです (同じ内容)' -f (Get-EcsDisplayName $d)) -ForegroundColor DarkGray }
    }
    return $added
}

function Read-CollectedClipboard {
    # コピーを見張って取り込む。戻り値: ブックを作るなら $true
    $last = $null
    if (-not $ClipboardProvider) {
        try { [void][Console]::KeyAvailable } catch { throw 'この画面ではキー入力を受け取れません。2_ClipboardToExcel_Multi.bat から起動してください。' }
        # 起動前にコピーした内容を 1 件目として取り込まないよう、先に空にする。
        # 読み飛ばすだけにすると、同じ内容をコピーし直しても変化が分からず、取り込めなくなる
        $before = Read-ClipboardText -Retry 3
        if (-not (Clear-ClipboardText)) { $last = $before }
        Write-Host '準備ができました。タスク定義の JSON を 1 件ずつコピーしてください。コピーするだけで取り込みます。' -ForegroundColor Green
        Write-Host '  (起動前にコピーした内容は取り込みません。必要なときはコピーし直してください)' -ForegroundColor DarkGray
        Write-Host '  Enter: 取り込んだ分で Excel を作成    q: 作成せずに終了' -ForegroundColor Cyan
    }
    while ($true) {
        if ($ClipboardProvider) {
            $text = & $ClipboardProvider
            if ($null -eq $text) { return $true }
        } else {
            while ([Console]::KeyAvailable) {
                $key = [Console]::ReadKey($true)
                if ($key.Key -eq [ConsoleKey]::Enter) {
                    if ($items.Count) { return $true }
                    Write-Host '  まだ 1 件も取り込んでいません。タスク定義の JSON をコピーしてください。' -ForegroundColor Yellow
                }
                if ($key.KeyChar -eq 'q' -or $key.KeyChar -eq 'Q') { return $false }
            }
            $text = Read-ClipboardText -Retry 1
        }
        if ($text -and $text -cne $last) {
            $last = $text
            if ($text -match '^[\s\uFEFF]*[\{\[]') {
                try { [void](Add-SourceText $text 'クリップボード'); Write-Host ('  取り込み済み: {0} 件   続けてコピーするか、Enter で Excel を作成' -f $items.Count) }
                catch { Write-Host ('  [NG] {0}' -f $_.Exception.Message) -ForegroundColor Red }
            } else { Write-Host '  JSON ではないコピーを無視しました。' -ForegroundColor DarkGray }
        }
        if (-not $ClipboardProvider) { Start-Sleep -Milliseconds 300 }
    }
}

function Get-InputFile {
    # 変換するファイルの一覧
    $list = [System.Collections.Generic.List[object]]::new()
    $default = Join-Path (Get-ToolRoot) 'input'
    $targets = if ($Path) { $Path } else { @($default) }
    if (-not $Path -and -not (Test-Path -LiteralPath $default)) { New-Item -ItemType Directory -Path $default -Force | Out-Null }
    $known = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($p in $targets) {
        if ([string]::IsNullOrWhiteSpace($p)) { continue }
        $full = Resolve-ToolPath $p.Trim().Trim('"')
        if (Test-Path -LiteralPath $full -PathType Container) {
            foreach ($f in @(Get-ChildItem -LiteralPath $full -File | Where-Object { $_.Extension -in @('.json', '.txt') } | Sort-Object Name)) { if ($known.Add($f.FullName)) { $list.Add($f) } }
        } elseif (Test-Path -LiteralPath $full -PathType Leaf) {
            $f = Get-Item -LiteralPath $full
            if ($known.Add($f.FullName)) { $list.Add($f) }
        } else { $script:Failed++; Write-Host ('  [NG] 見つかりません: {0}' -f $full) -ForegroundColor Red }
    }
    return , $list
}

$script:Failed = 0
if (($Clipboard -or $Collect) -and $Path) { throw '-Clipboard と -Collect は、-Path と同時に指定できません。' }

if ($Collect) {
    Write-Host '=== 複数の ECS タスク定義をクリップボードから集めて Excel にする ==='
    if (-not (Read-CollectedClipboard)) { Write-Host '作成せずに終了しました。'; exit 1 }
} elseif ($Clipboard) {
    Write-Host '=== クリップボードの ECS タスク定義を Excel にする ==='
    $text = if ($ClipboardProvider) { [string](& $ClipboardProvider) } else { Read-ClipboardText }
    if ([string]::IsNullOrWhiteSpace($text)) {
        Write-Host 'クリップボードに文字がありません。タスク定義の JSON をコピーしてから、もう一度起動してください。' -ForegroundColor Yellow
        exit 1
    }
    try { [void](Add-SourceText $text 'クリップボード') }
    catch { Write-Host ('  [NG] {0}' -f $_.Exception.Message) -ForegroundColor Red; exit 2 }
} else {
    Write-Host '=== ECS タスク定義の JSON ファイルを Excel にする ==='
    $files = Get-InputFile
    foreach ($f in $files) {
        try { [void](Add-SourceText (ConvertFrom-TextBytes ([IO.File]::ReadAllBytes($f.FullName))) $f.Name) }
        catch { $script:Failed++; Write-Host ('  [NG] {0} : {1}' -f $f.Name, $_.Exception.Message) -ForegroundColor Red }
    }
    if (-not $files.Count -and -not $script:Failed) {
        Write-Host '変換するファイル (*.json、*.txt) がありません。' -ForegroundColor Yellow
        Write-Host ('  {0} に置くか、3_JsonFilesToExcel.bat にファイルをドラッグ＆ドロップしてください。' -f (Join-Path (Get-ToolRoot) 'input'))
        exit 1
    }
}
if (-not $items.Count) { Write-Host '変換できるタスク定義がありませんでした。' -ForegroundColor Red; exit 2 }

if ($OutputPath) {
    $out = Resolve-ToolPath $OutputPath
    if ([IO.Path]::GetExtension($out) -ne '.xlsx') { throw '出力先には .xlsx のファイル名を指定してください。' }
    if (Test-Path -LiteralPath $out) { throw "同じ名前のファイルがあります。別の名前を指定してください: $out" }
} else {
    $stem = if ($items.Count -eq 1) { (@($items[0].Family, $items[0].Revision) | Where-Object { $_ }) -join '_' } else { "ECS_TaskDefinitions_$($items.Count)" }
    $stem = ($stem -replace '[^0-9A-Za-z_\-]', '_')
    if (-not $stem) { $stem = 'ECS_TaskDefinition' }
    if ($stem.Length -gt 80) { $stem = $stem.Substring(0, 80) }
    $stem = Join-Path (Join-Path (Get-ToolRoot) 'output') ('{0}_{1:yyyyMMdd_HHmmss}' -f $stem, (Get-Date))
    $out = "$stem.xlsx"
    for ($i = 2; Test-Path -LiteralPath $out; $i++) { $out = "${stem}_$i.xlsx" }
}
Write-Host 'Excel ファイルを作成しています...'
Export-EcsWorkbook $items.ToArray() $out
Write-Host ('完了: {0} ({1} 件のタスク定義)' -f $out, $items.Count) -ForegroundColor Green
if ($script:Failed) { Write-Host ('変換できなかった入力が {0} 件あります。上の [NG] の行を確認してください。' -f $script:Failed) -ForegroundColor Yellow }
if (-not $NoOpen -and (Get-ToolConfig).OpenOutput) {
    try { Invoke-Item -LiteralPath $out } catch { Write-Host ('ファイルを開けませんでした: {0}' -f $_.Exception.Message) -ForegroundColor Yellow }
}
exit 0
