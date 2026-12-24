# タスク定義を「整形シート」「生データシート」「一覧シート」にする
#
# JSON の項目を黙って落とさないための作り:
#   キーを 1 つずつ「取り出して」表示し (Pop-Prop)、最後に残ったものを「その他の項目」に、値が空のものを「値が空の項目」に出す。
#   ツールが知らないキー、想定と違う型の値、重複したキーもどちらかに必ず出る。

# 整形シートの列: A = 余白、B = 項目名、C = JSON のキー、D から I = 値
$script:SheetWidths = [double[]]@(2, 29, 40, 16, 16, 16, 16, 16, 16)
$script:SheetSlots = 8

# JSON のキーの日本語名。親のキーによって意味が変わるものは「親.キー」で書く
$script:Labels = @{
    # タスク
    family = 'ファミリー'; revision = 'リビジョン'; taskDefinitionArn = 'タスク定義の ARN'; status = '状態'
    requiresCompatibilities = '起動タイプ (指定)'; compatibilities = '起動タイプ (利用可能)'; networkMode = 'ネットワークモード'
    cpu = 'CPU (ユニット)'; memory = 'メモリ 上限 (MiB)'; memoryReservation = 'メモリ 予約 (MiB)'
    operatingSystemFamily = 'OS'; cpuArchitecture = 'CPU アーキテクチャ'
    taskRoleArn = 'タスクロール'; executionRoleArn = 'タスク実行ロール'; sizeInGiB = '一時ストレージ (GiB)'
    pidMode = 'PID モード'; ipcMode = 'IPC モード'; enableFaultInjection = '障害の注入 (Fault Injection)'
    isolationMode = '分離モード'; attestationPolicy = '構成証明ポリシー'
    registeredAt = '登録日時'; registeredBy = '登録者'; deregisteredAt = '登録解除日時'; deleteRequestedAt = '削除の要求日時'
    # コンテナ
    name = '名前'; image = 'イメージ'; essential = '必須コンテナ'; user = '実行ユーザー'; workingDirectory = '作業ディレクトリ'
    entryPoint = 'エントリポイント'; command = 'コマンド'; readonlyRootFilesystem = 'ルートを読み取り専用にする'
    privileged = '特権モード'; startTimeout = '開始タイムアウト (秒)'; stopTimeout = '停止タイムアウト (秒)'
    versionConsistency = 'イメージのバージョン固定'; hostname = 'ホスト名'; interactive = '標準入力を開く'; pseudoTerminal = '疑似端末 (TTY)'
    disableNetworking = 'ネットワークを無効にする'; links = 'リンク'; dnsServers = 'DNS サーバー'; dnsSearchDomains = 'DNS 検索ドメイン'
    dockerSecurityOptions = 'Docker セキュリティ オプション'; credentialSpecs = '認証情報の仕様'
    'repositoryCredentials.credentialsParameter' = 'レジストリの認証情報'
    'restartPolicy.enabled' = '再起動ポリシー'; ignoredExitCodes = '再起動しない終了コード'; restartAttemptPeriod = '再起動の試行間隔 (秒)'
    # ポート
    containerPort = 'コンテナポート'; hostPort = 'ホストポート'; protocol = 'プロトコル'; appProtocol = 'アプリのプロトコル'; containerPortRange = 'コンテナポートの範囲'
    # 環境変数、シークレット
    value = '値'; valueFrom = '参照先'; type = '種類'
    # 依存関係、ヘルスチェック
    containerName = 'コンテナ名'; condition = '条件'
    'healthCheck.command' = 'コマンド'; interval = '間隔 (秒)'; timeout = 'タイムアウト (秒)'; retries = '再試行回数'; startPeriod = '開始時の猶予期間 (秒)'
    # ログ
    logDriver = 'ログドライバー'; 'firelensConfiguration.type' = 'ログルーター'
    # ボリューム、マウント
    sourceVolume = 'ボリューム'; containerPath = 'コンテナ内のパス'; readOnly = '読み取り専用'; sourceContainer = 'マウント元のコンテナ'
    host = 'ホストのディレクトリ'; sourcePath = 'ホストのパス'; scope = 'スコープ'; autoprovision = '自動作成'; driver = 'ドライバー'
    fileSystemId = 'ファイルシステム ID'; fileSystemArn = 'ファイルシステムの ARN'; rootDirectory = 'ルートディレクトリ'
    transitEncryption = '転送中の暗号化'; transitEncryptionPort = '転送中の暗号化のポート'; accessPointId = 'アクセスポイント ID'
    accessPointArn = 'アクセスポイントの ARN'; iam = 'IAM 認可'; configuredAtLaunch = '起動時に設定'
    credentialsParameter = '認証情報'; domain = 'ドメイン'
    # Linux パラメータなど
    initProcessEnabled = 'init プロセス'; sharedMemorySize = '共有メモリ (MiB)'; maxSwap = 'スワップ上限 (MiB)'; swappiness = 'スワップの積極度'
    'capabilities.add' = '追加する権限'; 'capabilities.drop' = '外す権限'
    hostPath = 'ホストのパス'; permissions = '権限'; size = 'サイズ (MiB)'; mountOptions = 'マウント オプション'
    softLimit = 'ソフト制限'; hardLimit = 'ハード制限'; ipAddress = 'IP アドレス'; namespace = 'カーネルパラメータ'
    expression = '式'; targetType = '対象の種類'; targetId = '対象の ID'; key = 'キー'
    deviceName = 'デバイス名'; deviceType = 'デバイスの種類'; maxComputePercent = '演算の上限 (%)'
}

# ---------------------------------------------------------------- 値の表示
function Get-JaLabel {
    # Path: 'a.b[0].c' の形。日本語名がなければキーをそのまま返す
    param([string]$Path)
    $keys = @(($Path -replace '\[\d+\]', '').Split('.'))
    $last = $keys[-1]
    if ($keys.Count -ge 2) {
        $two = $keys[-2] + '.' + $last
        if ($script:Labels.ContainsKey($two)) { return $script:Labels[$two] }
    }
    # ハッシュテーブルは大文字と小文字を区別しないため、キーそのものと一致するかも確かめる
    if ($script:LabelKeys.Contains($last)) { return $script:Labels[$last] }
    return $last
}
$script:LabelKeys = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
foreach ($k in $script:Labels.Keys) { [void]$script:LabelKeys.Add($k) }

function Test-ScalarNode { param($Node) return $Node.Kind -notin @('object', 'array') }

function Test-ScalarArray {
    param($Node)
    if ($Node.Kind -ne 'array') { return $false }
    foreach ($i in $Node.Items) { if (-not (Test-ScalarNode $i)) { return $false } }
    return $true
}

function Test-EmptyNode {
    # 値が空: null / [] / {}
    param($Node)
    return $Node.Kind -eq 'null' -or ($Node.Kind -eq 'array' -and $Node.Items.Count -eq 0) -or ($Node.Kind -eq 'object' -and $Node.Props.Count -eq 0)
}

function Get-EmptyText { param($Node) switch ($Node.Kind) { 'array' { return '[]' } 'object' { return '{}' } default { return 'null' } } }

function New-ValueCell {
    # 値のセル。配列は 1 要素を 1 行にする
    param($Node, [int]$Span, [string]$Note)
    if ($null -eq $Node) { return (New-Cell '-' 'note' $Span) }
    if (Test-EmptyNode $Node) { return (New-Cell (Get-EmptyText $Node) 'note' $Span) }
    if ($Node.Kind -eq 'array') {
        $t = @(foreach ($i in $Node.Items) { if ($i.Kind -eq 'string' -and $i.Text -eq '') { '""' } else { $i.Text } }) -join "`n"
        return (New-Cell $t 'value' $Span)
    }
    if ($Node.Kind -eq 'string' -and $Node.Text -eq '') { return (New-Cell '(空文字)' 'note' $Span) }
    $t = $Node.Text
    if ($Note) { $t += " ($Note)" }
    return (New-Cell $t 'value' $Span)
}

function Get-TimeNote {
    # 登録日時を、この PC の時刻に直した補足。JSON の値は AWS CLI の版によって ISO 8601 か UNIX 時間
    param([string]$Text)
    $inv = [Globalization.CultureInfo]::InvariantCulture
    $d = [DateTimeOffset]::MinValue
    $n = 0.0
    if ($Text -match '^[0-9]{9,10}(\.[0-9]+)?$' -and [double]::TryParse($Text, [Globalization.NumberStyles]::Float, $inv, [ref]$n)) {
        $d = [DateTimeOffset]::new(1970, 1, 1, 0, 0, 0, [TimeSpan]::Zero).AddSeconds([Math]::Floor($n))
    } elseif ($Text -notmatch '^\d{4}-\d{2}-\d{2}T' -or -not [DateTimeOffset]::TryParse($Text, $inv, [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$d)) { return '' }
    $l = $d.ToLocalTime()
    $sign = if ($l.Offset.Ticks -lt 0) { '-' } else { '+' }
    return ('{0} UTC{1}{2}' -f $l.ToString('yyyy/MM/dd HH:mm:ss', $inv), $sign, $l.Offset.ToString('hh\:mm', $inv))
}

function Get-RootNote {
    # タスク全体の値に付ける補足
    param([string]$Path, [string]$Text)
    $inv = [Globalization.CultureInfo]::InvariantCulture
    if ($Path -in @('cpu', 'memory') -and $Text -match '^[0-9]{1,9}$') {
        $q = ([int]$Text / 1024.0).ToString('0.###', $inv)
        if ($Path -eq 'cpu') { return "$q vCPU" }
        return "$q GB"
    }
    if ($Path -in @('registeredAt', 'deregisteredAt', 'deleteRequestedAt')) { return (Get-TimeNote $Text) }
    return ''
}

# ---------------------------------------------------------------- シートへの書き込み
function Add-Bar { param($Sheet, [string]$Text, [string]$Style, [double]$Height = 21) return (Add-XlsxRow $Sheet @((New-Cell $Text $Style $script:SheetSlots)) -Height $Height) }

function Add-Kv {
    # 1 項目を 1 行にする。オブジェクトとオブジェクトの配列は、中の項目をパス付きで 1 行ずつ出す
    param($Sheet, [string]$Path, $Node, [switch]$Root)
    if ($Node.Kind -eq 'object' -and $Node.Props.Count) {
        foreach ($p in $Node.Props) { Add-Kv $Sheet ($Path + '.' + $p.Name) $p.Node -Root:$Root }
        return
    }
    if ($Node.Kind -eq 'array' -and -not (Test-ScalarArray $Node)) {
        for ($i = 0; $i -lt $Node.Items.Count; $i++) { Add-Kv $Sheet "$Path[$i]" $Node.Items[$i] -Root:$Root }
        return
    }
    $note = if ($Root) { Get-RootNote $Path ([string]$Node.Text) } else { '' }
    [void](Add-XlsxRow $Sheet @((New-Cell (Get-JaLabel $Path) 'label'), (New-Cell $Path 'key'), (New-ValueCell $Node 6 $note)))
}

function Get-TableSpans {
    # 列ごとの結合数。内容の幅が足りない列に、残りの列を順に割り当てる
    param([double[]]$Need, [double[]]$Slots)
    $n = $Need.Length
    if ($n -eq 1) { return , [int[]]@($Slots.Length) }
    if ($n -eq 2) { return , [int[]]@(2, ($Slots.Length - 2)) }   # 名前と値。値の位置をほかの表とそろえる
    $sp = [int[]]::new($n)
    for ($i = 0; $i -lt $n; $i++) { $sp[$i] = 1 }
    for ($left = $Slots.Length - $n; $left -gt 0; $left--) {
        $best = $n - 1; $bestRatio = 1.0; $pos = 0
        for ($i = 0; $i -lt $n; $i++) {
            $w = 0.0
            for ($j = 0; $j -lt $sp[$i]; $j++) { $w += $Slots[$pos + $j] }
            $pos += $sp[$i]
            if ($Need[$i] / $w -gt $bestRatio) { $bestRatio = $Need[$i] / $w; $best = $i }
        }
        $sp[$best]++
    }
    return , $sp
}

function Add-ObjectTable {
    # オブジェクトの配列を表にする。Columns は先に出す列。それ以外のキーも列に足す。表にできない場合は 1 項目 1 行にする
    param($Sheet, [string]$Path, $Node, [string[]]$Columns = @())
    $asTable = $Node.Kind -eq 'array'
    $names = [System.Collections.Generic.List[string]]::new()
    if ($asTable) {
        foreach ($it in $Node.Items) {
            if ($it.Kind -ne 'object' -or $it.Props.Count -eq 0) { $asTable = $false; break }
            $seen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
            foreach ($p in $it.Props) {
                if (-not $seen.Add($p.Name)) { $asTable = $false }
                if (-not (Test-ScalarNode $p.Node) -and -not (Test-ScalarArray $p.Node) -and -not (Test-EmptyNode $p.Node)) { $asTable = $false }
                if (-not $names.Contains($p.Name)) { $names.Add($p.Name) }
            }
        }
    }
    $cols = @(@($Columns | Where-Object { $names.Contains($_) }) + @($names | Where-Object { $Columns -cnotcontains $_ }))
    if (-not $asTable -or $cols.Count -gt $script:SheetSlots) { Add-Kv $Sheet $Path $Node; return }

    $need = [double[]]::new($cols.Count)
    for ($c = 0; $c -lt $cols.Count; $c++) {
        foreach ($it in $Node.Items) {
            $v = Get-JsonProp $it $cols[$c]
            if ($null -ne $v -and $v.Text) { $need[$c] = [Math]::Max($need[$c], [Math]::Min(1000, ([string]$v.Text).Length * 8.5) + 8) }
        }
    }
    $slots = [double[]]@($script:SheetWidths[1..$script:SheetSlots] | ForEach-Object { $_ * $script:DigitPx })
    $spans = Get-TableSpans $need $slots
    $cells = @(for ($c = 0; $c -lt $cols.Count; $c++) {
            $ja = Get-JaLabel ($Path + '.' + $cols[$c])
            New-Cell $(if ($ja -ceq $cols[$c]) { $ja } elseif ($spans[$c] -gt 1 -or $c -le 1) { "$ja  $($cols[$c])" } else { "$ja`n$($cols[$c])" }) 'head' $spans[$c]
        })
    [void](Add-XlsxRow $Sheet $cells)
    foreach ($it in $Node.Items) {
        $cells = @(for ($c = 0; $c -lt $cols.Count; $c++) { New-ValueCell (Get-JsonProp $it $cols[$c]) $spans[$c] })
        [void](Add-XlsxRow $Sheet $cells)
    }
}

function Add-Map {
    # 利用者が決めるキーと値の組 (ログドライバーのオプション、Docker ラベルなど)
    param($Sheet, [string]$Path, $Node, [string]$KeyTitle)
    $flat = $Node.Kind -eq 'object'
    if ($flat) { foreach ($p in $Node.Props) { if (-not (Test-ScalarNode $p.Node)) { $flat = $false } } }
    if (-not $flat) { Add-Kv $Sheet $Path $Node; return }
    [void](Add-XlsxRow $Sheet @((New-Cell $KeyTitle 'head' 2), (New-Cell '値' 'head' 6)))
    foreach ($p in $Node.Props) { [void](Add-XlsxRow $Sheet @((New-Cell $p.Name 'value' 2), (New-ValueCell $p.Node 6))) }
}

# ---------------------------------------------------------------- 項目の取り出し
function New-Bag {
    # まだ表示していない項目の入れ物
    param($Node)
    $l = [System.Collections.Generic.List[object]]::new()
    if ($null -ne $Node -and $Node.Kind -eq 'object') { foreach ($p in $Node.Props) { $l.Add($p) } }
    return [pscustomobject]@{ Rest = $l; Empty = [System.Collections.Generic.List[string]]::new() }
}

function Pop-Prop {
    # 項目を取り出す。ない場合と値が空の場合は $null (空の項目は Empty に記録する)
    param($Bag, [string]$Name)
    for ($i = 0; $i -lt $Bag.Rest.Count; $i++) {
        if ($Bag.Rest[$i].Name -ceq $Name) {
            $n = $Bag.Rest[$i].Node
            $Bag.Rest.RemoveAt($i)
            if (Test-EmptyNode $n) { $Bag.Empty.Add($Name + ' = ' + (Get-EmptyText $n)); return $null }
            return $n
        }
    }
    return $null
}

function Add-KvList {
    param($Sheet, $Bag, [string[]]$Names, [switch]$Root)
    foreach ($n in $Names) {
        $v = Pop-Prop $Bag $n
        if ($null -ne $v) { Add-Kv $Sheet $n $v -Root:$Root }
    }
}

function Add-RestItems {
    # 取り出されずに残った項目と、値が空の項目
    param($Sheet, $Bag, [scriptblock]$Heading)
    foreach ($p in @($Bag.Rest)) { if (Test-EmptyNode $p.Node) { [void](Pop-Prop $Bag $p.Name) } }
    if ($Bag.Rest.Count) {
        & $Heading 'その他の項目'
        foreach ($p in $Bag.Rest) { Add-Kv $Sheet $p.Name $p.Node }
    }
    if ($Bag.Empty.Count) {
        & $Heading '値が空の項目'
        [void](Add-XlsxRow $Sheet @((New-Cell ($Bag.Empty -join '、') 'note' $script:SheetSlots)))
    }
}

# ---------------------------------------------------------------- コンテナ
function Get-PortSummary {
    param($Container)
    $a = Get-JsonProp $Container 'portMappings'
    if ($null -eq $a -or $a.Kind -ne 'array') { return '' }
    return (@(foreach ($p in $a.Items) {
                $port = Get-JsonText $p 'containerPort'
                if (-not $port) { $port = Get-JsonText $p 'containerPortRange' }
                $proto = Get-JsonText $p 'protocol'
                if ($proto) { "$port/$proto" } else { $port }
            }) -join "`n")
}

function Get-DependSummary {
    param($Container)
    $a = Get-JsonProp $Container 'dependsOn'
    if ($null -eq $a -or $a.Kind -ne 'array') { return '' }
    return (@(foreach ($d in $a.Items) { '{0} ({1})' -f (Get-JsonText $d 'containerName'), (Get-JsonText $d 'condition') }) -join "`n")
}

function New-TextCell {
    param([string]$Text, [int]$Span = 1)
    if ($Text) { return (New-Cell $Text 'value' $Span) }
    return (New-Cell '-' 'note' $Span)
}

function Add-Container {
    param($Sheet, $Node, [string]$Title, $Link)
    $Link[1] = 'B' + (Add-Bar $Sheet $Title 'block' 22)
    $bag = New-Bag $Node
    $group = { param($t) [void](Add-Bar $Sheet $t 'group' 19) }

    & $group '基本'
    Add-KvList $Sheet $bag @('name', 'image', 'essential', 'cpu', 'memory', 'memoryReservation', 'user', 'workingDirectory', 'entryPoint', 'command',
        'readonlyRootFilesystem', 'privileged', 'startTimeout', 'stopTimeout', 'restartPolicy', 'versionConsistency', 'repositoryCredentials',
        'hostname', 'interactive', 'pseudoTerminal', 'disableNetworking', 'links', 'dnsServers', 'dnsSearchDomains', 'dockerSecurityOptions', 'credentialSpecs')

    $table = {
        param($key, $title, $columns)
        $v = Pop-Prop $bag $key
        if ($null -eq $v) { return }
        $count = if ($v.Kind -eq 'array') { " ($($v.Items.Count) 件)" } else { '' }
        & $group "$title  $key$count"
        Add-ObjectTable $Sheet $key $v $columns
    }
    & $table 'portMappings' 'ポート' @('containerPort', 'hostPort', 'protocol', 'name', 'appProtocol', 'containerPortRange')
    & $table 'environment' '環境変数' @('name', 'value')
    & $table 'environmentFiles' '環境変数ファイル' @('type', 'value')
    & $table 'secrets' 'シークレット' @('name', 'valueFrom')
    & $table 'dependsOn' '依存関係' @('containerName', 'condition')

    $v = Pop-Prop $bag 'healthCheck'
    if ($null -ne $v) { & $group 'ヘルスチェック  healthCheck'; Add-Kv $Sheet 'healthCheck' $v }

    foreach ($def in @(@('logConfiguration', 'ログ設定', 'logDriver'), @('firelensConfiguration', 'FireLens のログルーター', 'type'))) {
        $v = Pop-Prop $bag $def[0]
        if ($null -eq $v) { continue }
        & $group "$($def[1])  $($def[0])"
        if ($v.Kind -ne 'object') { Add-Kv $Sheet $def[0] $v; continue }
        $sub = New-Bag $v
        $d = Pop-Prop $sub $def[2]
        if ($null -ne $d) { Add-Kv $Sheet "$($def[0]).$($def[2])" $d }
        $o = Pop-Prop $sub 'options'
        if ($null -ne $o) { Add-Map $Sheet "$($def[0]).options" $o 'オプション  options' }
        $s = Pop-Prop $sub 'secretOptions'
        if ($null -ne $s) {
            & $group 'ログ設定のシークレット  logConfiguration.secretOptions'
            Add-ObjectTable $Sheet 'secretOptions' $s @('name', 'valueFrom')
        }
        foreach ($p in $sub.Rest) { Add-Kv $Sheet "$($def[0]).$($p.Name)" $p.Node }
        foreach ($e in $sub.Empty) { $bag.Empty.Add("$($def[0]).$e") }
    }

    & $table 'mountPoints' 'マウントポイント' @('sourceVolume', 'containerPath', 'readOnly')
    & $table 'volumesFrom' 'ほかのコンテナのボリューム' @('sourceContainer', 'readOnly')
    $v = Pop-Prop $bag 'linuxParameters'
    if ($null -ne $v) { & $group 'Linux パラメータ  linuxParameters'; Add-Kv $Sheet 'linuxParameters' $v }
    & $table 'ulimits' 'リソース制限' @('name', 'softLimit', 'hardLimit')
    & $table 'resourceRequirements' '追加リソース' @('type', 'value')
    & $table 'systemControls' 'カーネルパラメータ' @('namespace', 'value')
    & $table 'extraHosts' 'hosts への追加' @('hostname', 'ipAddress')
    $v = Pop-Prop $bag 'dockerLabels'
    if ($null -ne $v) { & $group 'Docker ラベル  dockerLabels'; Add-Map $Sheet 'dockerLabels' $v 'ラベル' }
    Add-RestItems $Sheet $bag $group
}

# ---------------------------------------------------------------- 整形シート
function New-FormattedSheet {
    param($Item, [string]$SheetName, [string]$RawName, [string]$OverviewName, [string]$CreatedAt)
    $sheet = New-XlsxSheet $SheetName $script:SheetWidths -FreezeRows 2
    [void](Add-XlsxRow $sheet @((New-Cell (Get-EcsDisplayName $Item) 'title' 8)) -Height 30)
    $head = @((New-Cell "ECS タスク定義    取得元: $($Item.Source)    作成: $CreatedAt" 'sub' 6))
    $head += if ($OverviewName) { New-Cell '一覧へ' 'sublink' 1 @($OverviewName, 'A1') } else { New-Cell '' 'sub' }
    $head += New-Cell '生データへ' 'sublink' 1 @($RawName, 'A1')
    [void](Add-XlsxRow $sheet $head -Height 18)

    $section = { param($t) Add-XlsxGap $sheet; [void](Add-Bar $sheet $t 'section') }
    $bag = New-Bag $Item.Def

    & $section '基本情報'
    Add-KvList $sheet $bag @('family', 'revision', 'taskDefinitionArn', 'status', 'requiresCompatibilities', 'compatibilities', 'networkMode', 'cpu', 'memory',
        'runtimePlatform', 'taskRoleArn', 'executionRoleArn', 'ephemeralStorage', 'pidMode', 'ipcMode', 'enableFaultInjection', 'trustedExecutionConfiguration',
        'registeredAt', 'registeredBy', 'deregisteredAt', 'deleteRequestedAt') -Root

    $cd = Pop-Prop $bag 'containerDefinitions'
    if ($null -ne $cd) {
        $isList = $cd.Kind -eq 'array' -and -not @($cd.Items | Where-Object { $_.Kind -ne 'object' }).Count
        if (-not $isList) { & $section 'コンテナ  containerDefinitions'; Add-Kv $sheet 'containerDefinitions' $cd }
        else {
            $n = $cd.Items.Count
            & $section "コンテナ一覧  containerDefinitions ($n 件)"
            [void](Add-XlsxRow $sheet @((New-Cell 'コンテナ' 'head'), (New-Cell 'イメージ' 'head' 2), (New-Cell '必須' 'head'), (New-Cell "CPU / メモリ`n(ユニット / MiB)" 'head'), (New-Cell 'ポート' 'head'), (New-Cell '依存先 (条件)' 'head' 2)))
            $links = @()
            foreach ($c in $cd.Items) {
                $link = @($SheetName, 'A1')
                $links += , $link
                $mem = Get-JsonText $c 'memory'
                $res = Get-JsonText $c 'memoryReservation'
                if ($res) { $mem = $(if ($mem) { "$mem`n" }) + "予約 $res" }
                $cpu = Get-JsonText $c 'cpu'
                $cm = if ($cpu -or $mem) { $(if ($cpu) { $cpu } else { '-' }) + ' / ' + $(if ($mem) { $mem } else { '-' }) } else { '' }
                $name = Get-JsonText $c 'name'
                if (-not $name) { $name = '(名前なし)' }
                [void](Add-XlsxRow $sheet @((New-Cell $name 'link' 1 $link), (New-TextCell (Get-JsonText $c 'image') 2), (New-TextCell (Get-JsonText $c 'essential')),
                        (New-TextCell $cm), (New-TextCell (Get-PortSummary $c)), (New-TextCell (Get-DependSummary $c) 2)))
            }
            for ($i = 0; $i -lt $n; $i++) {
                Add-XlsxGap $sheet
                Add-Container $sheet $cd.Items[$i] ('コンテナ {0}/{1}   {2}' -f ($i + 1), $n, (Get-JsonText $cd.Items[$i] 'name')) $links[$i]
            }
        }
    }

    $v = Pop-Prop $bag 'volumes'
    if ($null -ne $v) {
        & $section "ボリューム  volumes$(if ($v.Kind -eq 'array') { " ($($v.Items.Count) 件)" })"
        if ($v.Kind -ne 'array') { Add-Kv $sheet 'volumes' $v }
        else {
            for ($i = 0; $i -lt $v.Items.Count; $i++) {
                $vol = $v.Items[$i]
                if ($vol.Kind -ne 'object') { Add-Kv $sheet "volumes[$i]" $vol; continue }
                [void](Add-Bar $sheet (Get-JsonText $vol 'name') 'group' 19)
                foreach ($p in $vol.Props) { Add-Kv $sheet $p.Name $p.Node }
            }
        }
    }
    foreach ($def in @(@('placementConstraints', '配置の制約', @('type', 'expression')), @('inferenceAccelerators', '推論アクセラレーター', @('deviceName', 'deviceType')))) {
        $v = Pop-Prop $bag $def[0]
        if ($null -ne $v) { & $section "$($def[1])  $($def[0])"; Add-ObjectTable $sheet $def[0] $v $def[2] }
    }
    $v = Pop-Prop $bag 'proxyConfiguration'
    if ($null -ne $v) { & $section 'プロキシ設定  proxyConfiguration'; Add-Kv $sheet 'proxyConfiguration' $v }

    # タグは、AWS CLI の結果では taskDefinition の外側、コンソールの JSON では内側にある
    $outer = New-Bag $Item.Envelope
    for ($i = 0; $i -lt $outer.Rest.Count; $i++) { if ([object]::ReferenceEquals($outer.Rest[$i].Node, $Item.Def)) { $outer.Rest.RemoveAt($i); break } }
    foreach ($b in @($bag, $outer)) {
        $v = Pop-Prop $b 'tags'
        if ($null -ne $v) { & $section 'タグ  tags'; Add-ObjectTable $sheet 'tags' $v @('key', 'value') }
    }
    $attr = Pop-Prop $bag 'requiresAttributes'
    foreach ($p in $outer.Rest) { $bag.Rest.Add($p) }
    foreach ($e in $outer.Empty) { $bag.Empty.Add($e) }
    Add-RestItems $sheet $bag $section
    if ($null -ne $attr) {
        & $section "必要な機能  requiresAttributes$(if ($attr.Kind -eq 'array') { " ($($attr.Items.Count) 件、ECS が自動で付ける項目)" })"
        Add-ObjectTable $sheet 'requiresAttributes' $attr @('name', 'value')
    }
    return $sheet
}

# ---------------------------------------------------------------- 生データシート
function New-RawSheet {
    # JSON を受け取ったままの行で出す。A 列 = 行番号、B 列 = 内容
    param($Item, [string]$SheetName, [string]$FormattedName)
    $lines = [System.Collections.Generic.List[string]]::new([string[]]($Item.RawText.TrimStart([char]0xFEFF) -split "`r`n|`n|`r"))
    while ($lines.Count -gt 1 -and [string]::IsNullOrWhiteSpace($lines[$lines.Count - 1])) { $lines.RemoveAt($lines.Count - 1) }
    $sheet = New-XlsxSheet $SheetName ([double[]]@(8, 140)) -FreezeRows 1
    $px = Get-SpanPx $sheet 2 1
    $split = @($lines | Where-Object { $_.Length -gt $script:MaxCellChars }).Count
    $title = "$(Get-EcsDisplayName $Item)   生データ (JSON)   取得元: $($Item.Source)"
    if ($split) { $title += "   ※ Excel の 1 セルの上限 (32,767 文字) を超える行は、行番号の下に「続き」として分けています" }
    [void](Add-XlsxRow $sheet @((New-Cell '整形へ' 'codelink' 1 @($FormattedName, 'A1')), (New-Cell $title 'codehead')) -StartCol 1 -Height 20)
    # 行数が多いので、1 セルずつの関数を通さずに直接書く
    $sl = $script:XlsxStyleIndex['codeline']; $sc = $script:XlsxStyleIndex['code']; $sw = $script:XlsxStyleIndex['codewrap']
    $no = 0
    foreach ($line in $lines) {
        $no++
        $label = [string]$no
        foreach ($part in (Split-LongText (ConvertTo-CellText $line))) {
            $sheet.Row++
            $r = $sheet.Row
            # 長い行は折り返して見せる。1 行の高さの上限に収まらないほど長い行は、折り返さずに 1 行で出す
            $n = if ($part.Length -gt 90) { (Get-WrapStarts $part $px 10 -Mono).Count } else { 1 }
            $style = $sc; $ht = 15
            if ($n -gt 1 -and $n -le $script:MaxRowLines) { $style = $sw; $ht = $n * 14 + 2 }
            [void]$sheet.Xml.Append("<row r=""$r"" ht=""$ht"" customHeight=""1""><c r=""A$r"" s=""$sl"" t=""inlineStr""><is><t>$label</t></is></c><c r=""B$r"" s=""$style"" t=""inlineStr""><is><t xml:space=""preserve"">").Append((ConvertTo-XmlText $part)).Append('</t></is></c></row>')
            $label = '続き'
        }
    }
    return $sheet
}

# ---------------------------------------------------------------- 一覧シート
function New-OverviewSheet {
    param([object[]]$Items, [object[]]$Names, [string]$SheetName, [string]$CreatedAt)
    $sheet = New-XlsxSheet $SheetName ([double[]]@(2, 6, 38, 11, 12, 15, 18, 14, 17, 15, 11, 34, 32, 12)) -FreezeRows 2
    [void](Add-XlsxRow $sheet @((New-Cell 'ECS タスク定義 一覧' 'title' 13)) -Height 30)
    [void](Add-XlsxRow $sheet @((New-Cell "$($Items.Count) 件    作成: $CreatedAt" 'sub' 13)) -Height 18)
    Add-XlsxGap $sheet
    [void](Add-XlsxRow $sheet @((New-Cell 'タスク定義' 'section' 13)) -Height 21)
    [void](Add-XlsxRow $sheet @('No.', 'ファミリー', 'リビジョン', '状態', '起動タイプ', 'OS / CPU', 'ネットワーク', 'CPU', 'メモリ', 'コンテナ数', '登録日時', '取得元', '生データ' | ForEach-Object { New-Cell $_ 'head' }))
    for ($i = 0; $i -lt $Items.Count; $i++) {
        $d = $Items[$i].Def
        $noted = { param($k) $t = Get-JsonText $d $k; $m = Get-RootNote $k $t; if ($m) { "$t`n($m)" } else { $t } }
        $compat = Get-JsonProp $d 'requiresCompatibilities'
        $compatText = if ($null -ne $compat -and (Test-ScalarArray $compat)) { @($compat.Items | ForEach-Object { $_.Text }) -join "`n" } else { '' }
        $os = @((Get-JsonText $d 'runtimePlatform.operatingSystemFamily'), (Get-JsonText $d 'runtimePlatform.cpuArchitecture') | Where-Object { $_ }) -join "`n"
        $cd = Get-JsonProp $d 'containerDefinitions'
        $registered = Get-JsonText $d 'registeredAt'
        $time = Get-TimeNote $registered
        if ($time) { $registered = $time }
        $family = if ($Items[$i].Family) { $Items[$i].Family } else { '(family なし)' }
        [void](Add-XlsxRow $sheet @((New-Cell ([string]($i + 1))), (New-Cell $family 'link' 1 @($Names[$i].Sheet, 'A1')), (New-TextCell $Items[$i].Revision),
                (New-TextCell (Get-JsonText $d 'status')), (New-TextCell $compatText), (New-TextCell $os), (New-TextCell (Get-JsonText $d 'networkMode')),
                (New-TextCell (& $noted 'cpu')), (New-TextCell (& $noted 'memory')), (New-TextCell $(if ($cd.Kind -eq 'array') { [string]$cd.Items.Count })),
                (New-TextCell $registered), (New-TextCell $Items[$i].Source), (New-Cell 'JSON' 'link' 1 @($Names[$i].Raw, 'A1'))))
    }
    Add-XlsxGap $sheet
    [void](Add-XlsxRow $sheet @((New-Cell 'コンテナ' 'section' 13)) -Height 21)
    [void](Add-XlsxRow $sheet @((New-Cell 'No.' 'head'), (New-Cell 'タスク定義' 'head'), (New-Cell 'コンテナ' 'head' 2), (New-Cell 'イメージ' 'head' 5), (New-Cell '必須' 'head'), (New-Cell '依存先 (条件)' 'head'), (New-Cell 'ログドライバー' 'head'), (New-Cell 'ポート' 'head')))
    for ($i = 0; $i -lt $Items.Count; $i++) {
        $cd = Get-JsonProp $Items[$i].Def 'containerDefinitions'
        if ($cd.Kind -ne 'array') { continue }
        foreach ($c in $cd.Items) {
            [void](Add-XlsxRow $sheet @((New-Cell ([string]($i + 1))), (New-Cell (Get-EcsDisplayName $Items[$i])), (New-TextCell (Get-JsonText $c 'name') 2), (New-TextCell (Get-JsonText $c 'image') 5),
                    (New-TextCell (Get-JsonText $c 'essential')), (New-TextCell (Get-DependSummary $c)), (New-TextCell (Get-JsonText $c 'logConfiguration.logDriver')), (New-TextCell (Get-PortSummary $c))))
        }
    }
    return $sheet
}

# ---------------------------------------------------------------- ブック全体
function Export-EcsWorkbook {
    # Items: Get-EcsTaskDefinition の結果。2 件以上のときは先頭に一覧シートを付ける
    param([object[]]$Items, [string]$Path)
    $used = [System.Collections.Generic.HashSet[string]]::new()
    $overview = if ($Items.Count -gt 1) { New-SheetName '一覧' '' $used } else { '' }
    $names = @(foreach ($it in $Items) {
            $base = if ($it.Family) { $it.Family } else { 'taskdef' }
            $rev = if ($it.Revision) { '_' + $it.Revision } else { '' }
            [pscustomobject]@{ Sheet = (New-SheetName $base $rev $used); Raw = (New-SheetName $base ($rev + '_JSON') $used) }
        })
    $now = (Get-Date).ToString('yyyy/MM/dd HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture)
    $sheets = [System.Collections.Generic.List[object]]::new()
    if ($overview) { $sheets.Add((New-OverviewSheet $Items $names $overview $now)) }
    for ($i = 0; $i -lt $Items.Count; $i++) {
        $sheets.Add((New-FormattedSheet $Items[$i] $names[$i].Sheet $names[$i].Raw $overview $now))
        $sheets.Add((New-RawSheet $Items[$i] $names[$i].Raw $names[$i].Sheet))
    }
    Save-Xlsx $sheets.ToArray() $Path
}
