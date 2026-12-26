# タスク定義を「整形シート」「生データシート」「一覧シート」にする
#
# JSON の項目を黙って落とさないための作り:
#   キーを 1 つずつ「取り出して」表示し (Pop-Prop)、最後に残ったものを「その他の項目」に、値が空のものを「値が空の項目」に出す。
#   ツールが知らないキー、想定と違う型の値、重複したキーもどちらかに必ず出る。

# 整形シートの列: A = 余白、B = 項目名、C = JSON のキー、D から I = 値
$script:SheetWidths = [double[]]@(2, 29, 40, 16, 16, 16, 16, 16, 16)
$script:SheetSlots = 8

# JSON のキーの日本語名。できるだけ AWS の日本語ドキュメントの用語に合わせ、分かりにくいものは意味を書く。
# 親のキーによって意味が変わるものは「親.キー」で書く。(task) はタスク全体の項目
$script:Labels = @{
    # タスク
    family = 'ファミリー'; revision = 'リビジョン'; taskDefinitionArn = 'タスク定義の ARN'; status = 'ステータス'
    requiresCompatibilities = '起動タイプ (指定)'; compatibilities = '起動タイプ (対応可能)'; networkMode = 'ネットワークモード'
    cpu = 'CPU (ユニット)'; '(task).memory' = 'メモリ (MiB)'
    operatingSystemFamily = 'OS'; cpuArchitecture = 'CPU アーキテクチャ'
    taskRoleArn = 'タスクロール'; executionRoleArn = 'タスク実行ロール'; sizeInGiB = 'エフェメラルストレージ (GiB)'
    pidMode = 'PID モード'; ipcMode = 'IPC モード'; enableFaultInjection = 'フォールトインジェクション'
    isolationMode = '分離モード'; attestationPolicy = '構成証明ポリシー'
    registeredAt = '登録日時'; registeredBy = '登録者'; deregisteredAt = '登録解除日時'; deleteRequestedAt = '削除リクエスト日時'
    # コンテナ
    name = '名前'; image = 'イメージ'; essential = '必須コンテナ'; user = '実行ユーザー'; workingDirectory = '作業ディレクトリ'
    memory = 'メモリの上限 (MiB)'; memoryReservation = 'メモリの予約 (MiB)'
    entryPoint = 'エントリポイント'; command = 'コマンド'; readonlyRootFilesystem = '読み取り専用ルートファイルシステム'
    privileged = '特権モード'; startTimeout = '開始タイムアウト (秒)'; stopTimeout = '停止タイムアウト (秒)'
    versionConsistency = 'イメージのバージョン固定'; hostname = 'ホスト名'; interactive = '標準入力 (stdin) を開く'; pseudoTerminal = '擬似ターミナル (TTY)'
    disableNetworking = 'ネットワークを無効にする'; links = 'コンテナのリンク'; dnsServers = 'DNS サーバー'; dnsSearchDomains = 'DNS 検索ドメイン'
    dockerSecurityOptions = 'Docker セキュリティオプション'; credentialSpecs = '認証情報仕様 (CredSpec)'
    'repositoryCredentials.credentialsParameter' = 'プライベートリポジトリの認証情報'
    'restartPolicy.enabled' = '再起動ポリシーを有効にする'; ignoredExitCodes = '再起動しない終了コード'; restartAttemptPeriod = '再起動に必要な稼働時間 (秒)'
    # ポート
    containerPort = 'コンテナポート'; hostPort = 'ホストポート'; protocol = 'プロトコル'; appProtocol = 'アプリのプロトコル'; containerPortRange = 'コンテナポートの範囲'
    # 環境変数、シークレット
    value = '値'; valueFrom = '参照先'; type = '種類'; 'environmentFiles.value' = 'ファイルの ARN'
    # 依存関係、ヘルスチェック
    containerName = 'コンテナ名'; condition = '条件'
    'healthCheck.command' = 'コマンド'; interval = '実行間隔 (秒)'; timeout = 'タイムアウト (秒)'; retries = '再試行回数'; startPeriod = '起動直後の猶予期間 (秒)'
    # ログ
    logDriver = 'ログドライバー'; 'firelensConfiguration.type' = 'ログルーター'
    # ボリューム、マウント
    sourceVolume = 'ボリューム名'; containerPath = 'コンテナ内のパス'; readOnly = '読み取り専用'; sourceContainer = 'マウント元のコンテナ'
    host = 'バインドマウント (ホスト)'; sourcePath = 'ホストのパス'; scope = 'スコープ'; autoprovision = '自動作成'; driver = 'ボリュームドライバー'
    fileSystemId = 'ファイルシステム ID'; fileSystemArn = 'ファイルシステムの ARN'; rootDirectory = 'ルートディレクトリ'
    transitEncryption = '転送中の暗号化'; transitEncryptionPort = '転送中の暗号化に使うポート'; accessPointId = 'アクセスポイント ID'
    accessPointArn = 'アクセスポイントの ARN'; iam = 'IAM 認可'; configuredAtLaunch = '起動時に設定する'
    credentialsParameter = '認証情報'; domain = 'ドメイン'
    # Linux パラメータなど
    initProcessEnabled = 'init プロセスを有効にする'; sharedMemorySize = '共有メモリ (MiB)'; maxSwap = 'スワップの上限 (MiB)'; swappiness = 'スワップの積極度 (0～100)'
    'capabilities.add' = '追加するケーパビリティ'; 'capabilities.drop' = '削除するケーパビリティ'
    hostPath = 'ホストのパス'; permissions = 'アクセス権限'; size = 'サイズ (MiB)'; mountOptions = 'マウントオプション'
    softLimit = 'ソフト制限'; hardLimit = 'ハード制限'; ipAddress = 'IP アドレス'; namespace = 'パラメータ名'
    'nvidiaMps.memory' = 'GPU メモリの上限 (MiB)'; maxComputePercent = 'GPU 演算の上限 (%)'
    expression = '式'; targetType = '対象の種類'; targetId = '対象の ID'; key = 'キー'
    deviceName = 'デバイス名'; deviceType = 'デバイスの種類'
}
# 利用者がキーを決める項目 (Docker ラベル、ドライバーのオプションなど)。中のキーには日本語名を付けない
$script:MapPathRx = [regex]::new('^(?:.*?\.)?(?:options|driverOpts|labels|dockerLabels)\.(.+)$')

# ---------------------------------------------------------------- 値の表示
# @{} は大文字と小文字を区別しない。区別が要るところでは HashSet と Dictionary を使う
$script:LabelKeys = [System.Collections.Generic.HashSet[string]]::new([string[]]@($script:Labels.Keys))
$script:LabelCache = [System.Collections.Generic.Dictionary[string, string]]::new()

function Get-JaLabel {
    # Path: 'a.b[0].c' の形。日本語名がなければキーをそのまま返す
    param([string]$Path)
    $m = $script:MapPathRx.Match($Path)
    if ($m.Success) { return $m.Groups[1].Value }
    $keys = @(($Path -replace '\[\d+\]', '') -split '\.')
    $last = $keys[-1]
    $two = if ($keys.Count -ge 2) { $keys[-2] + '.' + $last } else { '' }
    $label = if ($script:LabelKeys.Contains($two)) { $script:Labels[$two] } elseif ($script:LabelKeys.Contains($last)) { $script:Labels[$last] } else { $last }
    $script:LabelCache[$Path] = $label
    return $label
}

function Test-ScalarArray {
    param($Node)
    if ($Node.Kind -cne 'array') { return $false }
    foreach ($i in $Node.Items) { if ($null -ne $i.Items -or $null -ne $i.Props) { return $false } }
    return $true
}

function Get-EmptyText {
    # 値が空の項目 (null / [] / {}) の表示。空でなければ空文字
    param($Node)
    if ($Node.Kind -ceq 'null') { return 'null' }
    if ($null -ne $Node.Items -and $Node.Items.Count -eq 0) { return '[]' }
    if ($null -ne $Node.Props -and $Node.Props.Count -eq 0) { return '{}' }
    return ''
}

function New-ValueCell {
    # 値のセル。配列は 1 要素を 1 行にする
    param($Node, [int]$Span, [string]$Note)
    if ($null -eq $Node) { return , @('-', 'note', $Span) }
    $t = $Node.Text
    if (-not [string]::IsNullOrWhiteSpace($t)) {
        if ($Note) { $t = "$t ($Note)" }
        return , @($t, 'value', $Span)
    }
    # 見た目では分からない値は、言葉で示す
    if ($t) { return , @("(空白のみ、$($t.Length) 文字)", 'note', $Span) }
    if ($Node.Kind -ceq 'string') { return , @('(空文字)', 'note', $Span) }
    $empty = Get-EmptyText $Node
    if ($empty) { return , @($empty, 'note', $Span) }
    $t = @(foreach ($i in $Node.Items) {
            if (-not [string]::IsNullOrWhiteSpace($i.Text)) { $i.Text } elseif ($i.Kind -ceq 'null') { 'null' } else { '"' + $i.Text + '"' }
        }) -join "`n"
    return , @($t, 'value', $Span)
}

function Get-TimeNote {
    # 登録日時を、この PC の時刻に直した補足。JSON の値は AWS CLI の版によって ISO 8601 か UNIX 時間
    param([string]$Text)
    $inv = $script:Invariant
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
    if ($Path -in 'cpu', 'memory' -and $Text -match '^[0-9]{1,9}$') {
        $q = ([int]$Text / 1024.0).ToString('0.###', $script:Invariant)
        if ($Path -eq 'cpu') { return "$q vCPU" }
        return "$q GB"
    }
    if ($Path -in 'registeredAt', 'deregisteredAt', 'deleteRequestedAt') { return (Get-TimeNote $Text) }
    return ''
}

# ---------------------------------------------------------------- シートへの書き込み
function Add-Bar { param($Sheet, [string]$Text, [string]$Style, [double]$Height = 21, [int]$Span = $script:SheetSlots) return (Add-XlsxRow $Sheet (, @($Text, $Style, $Span)) -Height $Height) }

function Add-Heading {
    # 見出し。Style: section = シートの区切り (前に余白を入れる)、group = その中の区切り
    param($Sheet, [string]$Style, [string]$Text)
    if ($Style -ceq 'section') { Add-XlsxGap $Sheet; [void](Add-Bar $Sheet $Text 'section') } else { [void](Add-Bar $Sheet $Text 'group' 19) }
}

function Add-Kv {
    # 1 項目を 1 行にする。オブジェクトとオブジェクトの配列は、中の項目をパス付きで 1 行ずつ出す
    # Root: タスク全体の項目 (値に補足を付ける)
    param($Sheet, [string]$Path, $Node, [bool]$Root)
    if ($null -ne $Node.Props -and $Node.Props.Count) {
        foreach ($p in $Node.Props) { Add-Kv $Sheet ($Path + '.' + $p.Name) $p $Root }
        return
    }
    if ($null -ne $Node.Items -and -not (Test-ScalarArray $Node)) {
        for ($i = 0; $i -lt $Node.Items.Count; $i++) { Add-Kv $Sheet "$Path[$i]" $Node.Items[$i] $Root }
        return
    }
    if ($Root) {
        $note = Get-RootNote $Path $Node.Text
        $label = Get-JaLabel "(task).$Path"
        # CPU とメモリは「1 vCPU」「2 GB」のように単位付きの文字列でも書ける。そのときは項目名の単位を省く
        if (-not $note -and $Path -in 'cpu', 'memory') { $label = $label -replace ' \(.+\)$', '' }
        $value = New-ValueCell $Node 6 $note
    } else {
        $label = $script:LabelCache[$Path]
        if (-not $label) { $label = Get-JaLabel $Path }
        if ([string]::IsNullOrWhiteSpace($Node.Text)) { $value = New-ValueCell $Node 6 } else { $value = @($Node.Text, 'value', 6) }
    }
    [void](Add-XlsxRow $Sheet @(@($label, 'label'), @($Path, 'key'), $value))
}

function Get-TextWidth {
    # 値を折り返さずに出すのに要る幅の目安 (ピクセル)。いちばん長い行で決める
    param($Node)
    if ($null -eq $Node) { return 0 }
    $texts = @($Node.Text)
    if ($null -ne $Node.Items) { $texts = @(foreach ($i in $Node.Items) { $i.Text }) }
    $max = 0
    foreach ($t in $texts) { foreach ($line in ($t -split "`n")) { if ($line.Length -gt $max) { $max = $line.Length } } }
    if (-not $max) { return 0 }
    return ([Math]::Min(1000, $max * 8.5) + 8)
}

function Get-TableSpans {
    # 列ごとの結合数。内容の幅 (Need、ピクセル) が足りない列に、残りの列を順に割り当てる
    param([double[]]$Need)
    $slots = $script:SheetSlots
    $n = $Need.Length
    if ($n -eq 1) { return , [int[]]@($slots) }
    if ($n -eq 2) { return , [int[]]@(2, ($slots - 2)) }   # 名前と値。値の位置をほかの表とそろえる
    $sp = [int[]]@(1) * $n
    for ($left = $slots - $n; $left -gt 0; $left--) {
        $best = $n - 1; $bestRatio = 1.0; $pos = 1         # $pos = 0 は A 列 (余白)
        for ($i = 0; $i -lt $n; $i++) {
            $w = 0.0
            for ($j = 0; $j -lt $sp[$i]; $j++) { $w += $script:SheetWidths[$pos] * $script:DigitPx; $pos++ }
            if ($Need[$i] / $w -gt $bestRatio) { $bestRatio = $Need[$i] / $w; $best = $i }
        }
        $sp[$best]++
    }
    return , $sp
}

function Add-ObjectTable {
    # オブジェクトの配列を表にする。Columns は先に出す列。それ以外のキーも列に足す。表にできない場合は 1 項目 1 行にする
    param($Sheet, [string]$Path, $Node, [string[]]$Columns)
    $asTable = $null -ne $Node.Items
    $names = [System.Collections.Generic.List[string]]::new()
    $rows = [System.Collections.Generic.List[object]]::new()     # 行ごとの、キー → 値
    if ($asTable) {
        foreach ($it in $Node.Items) {
            if ($null -eq $it.Props -or $it.Props.Count -eq 0) { $asTable = $false; break }
            $row = [System.Collections.Generic.Dictionary[string, object]]::new()
            foreach ($p in $it.Props) {
                if ($row.ContainsKey($p.Name)) { $asTable = $false }
                if ($null -ne $p.Props -and $p.Props.Count) { $asTable = $false }
                elseif ($null -ne $p.Items -and -not (Test-ScalarArray $p)) { $asTable = $false }
                $row[$p.Name] = $p
                if (-not $names.Contains($p.Name)) { $names.Add($p.Name) }
            }
            $rows.Add($row)
        }
    }
    $cols = [System.Collections.Generic.List[string]]::new()
    foreach ($c in $Columns) { if ($names.Contains($c)) { $cols.Add($c) } }
    foreach ($c in $names) { if (-not $cols.Contains($c)) { $cols.Add($c) } }
    $n = $cols.Count
    if (-not $asTable -or $n -gt $script:SheetSlots) { Add-Kv $Sheet $Path $Node; return }

    $need = [double[]]::new($n)
    if ($n -gt 2) {
        foreach ($row in $rows) {
            for ($c = 0; $c -lt $n; $c++) {
                $w = Get-TextWidth $row[$cols[$c]]
                if ($w -gt $need[$c]) { $need[$c] = $w }
            }
        }
    }
    $spans = Get-TableSpans $need
    $cells = [object[]]::new($n)
    for ($c = 0; $c -lt $n; $c++) {
        $key = $cols[$c]
        $title = Get-JaLabel "$Path.$key"
        if ($title -cne $key) {
            # 狭い列では 2 行にする
            if ($spans[$c] -gt 1 -or $c -le 1) { $title += "  $key" } else { $title += "`n$key" }
        }
        $cells[$c] = @($title, 'head', $spans[$c])
    }
    [void](Add-XlsxRow $Sheet $cells)
    foreach ($row in $rows) {
        for ($c = 0; $c -lt $n; $c++) {
            $v = $row[$cols[$c]]
            if ($null -eq $v -or [string]::IsNullOrWhiteSpace($v.Text)) { $cells[$c] = New-ValueCell $v $spans[$c] } else { $cells[$c] = @($v.Text, 'value', $spans[$c]) }
        }
        [void](Add-XlsxRow $Sheet $cells)
    }
}

function Add-Map {
    # 利用者が決めるキーと値の組 (ログドライバーのオプション、Docker ラベルなど)
    param($Sheet, [string]$Path, $Node, [string]$KeyTitle)
    $flat = $null -ne $Node.Props
    if ($flat) { foreach ($p in $Node.Props) { if ($null -ne $p.Props -or $null -ne $p.Items) { $flat = $false } } }
    if (-not $flat) { Add-Kv $Sheet $Path $Node; return }
    [void](Add-XlsxRow $Sheet @(@($KeyTitle, 'head', 2), @('値', 'head', 6)))
    foreach ($p in $Node.Props) {
        if ([string]::IsNullOrWhiteSpace($p.Text)) { $value = New-ValueCell $p 6 } else { $value = @($p.Text, 'value', 6) }
        [void](Add-XlsxRow $Sheet @(@($p.Name, 'value', 2), $value))
    }
}

# ---------------------------------------------------------------- 項目の取り出し
function New-Bag {
    # オブジェクトの項目のうち、まだ表示していないものを管理する入れ物
    # All = すべての項目、First = キー → 最初の項目、Done = 取り出した項目、Empty = 値が空だった項目の表示
    param($Node)
    $first = [System.Collections.Generic.Dictionary[string, object]]::new()
    $all = [System.Collections.Generic.List[object]]::new()
    if ($null -ne $Node -and $null -ne $Node.Props) { $all = $Node.Props }
    foreach ($p in $all) { if (-not $first.ContainsKey($p.Name)) { $first[$p.Name] = $p } }
    return [pscustomobject]@{ All = $all; First = $first; Done = [System.Collections.Generic.HashSet[object]]::new(); Empty = [System.Collections.Generic.List[string]]::new() }
}

function Pop-Prop {
    # 項目を取り出す。ない場合と値が空の場合は $null (空の項目は Empty に記録する)
    param($Bag, [string]$Name)
    $n = $Bag.First[$Name]
    if ($null -eq $n -or -not $Bag.Done.Add($n)) { return $null }
    if ($n.Text) { return $n }
    $empty = Get-EmptyText $n
    if ($empty) { $Bag.Empty.Add("$Name = $empty"); return $null }
    return $n
}

function Add-KvList {
    param($Sheet, $Bag, [string[]]$Names, [bool]$Root)
    foreach ($n in $Names) {
        if (-not $Bag.First.ContainsKey($n)) { continue }
        $v = Pop-Prop $Bag $n
        if ($null -ne $v) { Add-Kv $Sheet $n $v $Root }
    }
}

function Add-RestItems {
    # 取り出されずに残った項目と、値が空の項目
    param($Sheet, [object[]]$Bags, [string]$Style)
    $rest = [System.Collections.Generic.List[object]]::new()
    $empty = [System.Collections.Generic.List[string]]::new()
    foreach ($b in $Bags) {
        $empty.AddRange($b.Empty)
        foreach ($p in $b.All) {
            if ($b.Done.Contains($p)) { continue }
            $e = Get-EmptyText $p
            if ($e) { $empty.Add("$($p.Name) = $e") } else { $rest.Add($p) }
        }
    }
    if ($rest.Count) {
        Add-Heading $Sheet $Style 'その他の項目'
        foreach ($p in $rest) { Add-Kv $Sheet $p.Name $p }
    }
    if ($empty.Count) {
        Add-Heading $Sheet $Style '値が空の項目'
        [void](Add-Bar $Sheet ($empty -join '、') 'note' 0)
    }
}

# ---------------------------------------------------------------- コンテナ
function Get-PortSummary {
    param($Container)
    $a = Get-JsonProp $Container 'portMappings'
    if ($null -eq $a -or $null -eq $a.Items) { return '' }
    return (@(foreach ($p in $a.Items) {
                $port = Get-JsonText $p 'containerPort'
                if (-not $port) { $port = Get-JsonText $p 'containerPortRange' }
                $proto = Get-JsonText $p 'protocol'
                if ($port -and $proto) { "$port/$proto" } elseif ($port) { $port }
            }) -join "`n")
}

function Get-DependSummary {
    param($Container)
    $a = Get-JsonProp $Container 'dependsOn'
    if ($null -eq $a -or $null -eq $a.Items) { return '' }
    return (@(foreach ($d in $a.Items) {
                $name = Get-JsonText $d 'containerName'
                $condition = Get-JsonText $d 'condition'
                if ($condition) { "$name ($condition)" } elseif ($name) { $name }
            }) -join "`n")
}

function New-TextCell {
    param([string]$Text, [int]$Span = 1)
    if ($Text) { return , @($Text, 'value', $Span) }
    return , @('-', 'note', $Span)
}

function Add-TableGroup {
    # コンテナの項目のうち、オブジェクトの配列を、見出しと表にする
    param($Sheet, $Bag, [string]$Key, [string]$Title, [string[]]$Columns)
    $v = Pop-Prop $Bag $Key
    if ($null -eq $v) { return }
    $Title += "  $Key"
    if ($null -ne $v.Items) { $Title += " ($($v.Items.Count) 件)" }
    Add-Heading $Sheet 'group' $Title
    Add-ObjectTable $Sheet $Key $v $Columns
}

function Add-LogGroup {
    # ログ設定と FireLens。TypeKey: 種類を表すキー
    param($Sheet, $Bag, [string]$Key, [string]$Title, [string]$TypeKey)
    $v = Pop-Prop $Bag $Key
    if ($null -eq $v) { return }
    Add-Heading $Sheet 'group' "$Title  $Key"
    if ($null -eq $v.Props) { Add-Kv $Sheet $Key $v; return }
    $sub = New-Bag $v
    $d = Pop-Prop $sub $TypeKey
    if ($null -ne $d) { Add-Kv $Sheet "$Key.$TypeKey" $d }
    $o = Pop-Prop $sub 'options'
    $s = Pop-Prop $sub 'secretOptions'
    # ツールが知らない項目は、別の見出しになるシークレットより前に出す
    foreach ($p in $sub.All) { if (-not $sub.Done.Contains($p)) { Add-Kv $Sheet "$Key.$($p.Name)" $p } }
    if ($null -ne $o) { Add-Map $Sheet "$Key.options" $o 'オプション  options' }
    if ($null -ne $s) {
        Add-Heading $Sheet 'group' "${Title}のシークレット  $Key.secretOptions"
        Add-ObjectTable $Sheet "$Key.secretOptions" $s @('name', 'valueFrom')
    }
    foreach ($e in $sub.Empty) { $Bag.Empty.Add("$Key.$e") }
}

function Add-Container {
    # Link: 一覧からのリンク先 (シート名, セル番地) の配列。セル番地をここで決める
    param($Sheet, $Node, [string]$Title, $Link)
    $Link[1] = 'B' + (Add-Bar $Sheet $Title 'block' 22)
    $bag = New-Bag $Node

    Add-Heading $Sheet 'group' '基本設定'
    if (-not $bag.All.Count) { [void](Add-Bar $Sheet '{}' 'note' 0) }
    Add-KvList $Sheet $bag @('name', 'image', 'essential', 'cpu', 'memory', 'memoryReservation', 'user', 'workingDirectory', 'entryPoint', 'command',
        'readonlyRootFilesystem', 'privileged', 'startTimeout', 'stopTimeout', 'restartPolicy', 'versionConsistency', 'repositoryCredentials',
        'hostname', 'interactive', 'pseudoTerminal', 'disableNetworking', 'links', 'dnsServers', 'dnsSearchDomains', 'dockerSecurityOptions', 'credentialSpecs')
    Add-TableGroup $Sheet $bag 'portMappings' 'ポートマッピング' @('containerPort', 'hostPort', 'protocol', 'name', 'appProtocol', 'containerPortRange')
    Add-TableGroup $Sheet $bag 'environment' '環境変数' @('name', 'value')
    Add-TableGroup $Sheet $bag 'environmentFiles' '環境変数ファイル' @('type', 'value')
    Add-TableGroup $Sheet $bag 'secrets' 'シークレット' @('name', 'valueFrom')
    Add-TableGroup $Sheet $bag 'dependsOn' 'コンテナの依存関係' @('containerName', 'condition')
    $v = Pop-Prop $bag 'healthCheck'
    if ($null -ne $v) { Add-Heading $Sheet 'group' 'ヘルスチェック  healthCheck'; Add-Kv $Sheet 'healthCheck' $v }
    Add-LogGroup $Sheet $bag 'logConfiguration' 'ログ設定' 'logDriver'
    Add-LogGroup $Sheet $bag 'firelensConfiguration' 'FireLens 設定' 'type'
    Add-TableGroup $Sheet $bag 'mountPoints' 'マウントポイント' @('sourceVolume', 'containerPath', 'readOnly')
    Add-TableGroup $Sheet $bag 'volumesFrom' 'ほかのコンテナからマウントするボリューム' @('sourceContainer', 'readOnly')
    $v = Pop-Prop $bag 'linuxParameters'
    if ($null -ne $v) { Add-Heading $Sheet 'group' 'Linux パラメータ  linuxParameters'; Add-Kv $Sheet 'linuxParameters' $v }
    Add-TableGroup $Sheet $bag 'ulimits' 'リソース制限 (ulimit)' @('name', 'softLimit', 'hardLimit')
    Add-TableGroup $Sheet $bag 'resourceRequirements' 'リソース要件 (GPU など)' @('type', 'value')
    Add-TableGroup $Sheet $bag 'systemControls' 'カーネルパラメータ' @('namespace', 'value')
    Add-TableGroup $Sheet $bag 'extraHosts' 'hosts ファイルへの追加' @('hostname', 'ipAddress')
    $v = Pop-Prop $bag 'dockerLabels'
    if ($null -ne $v) { Add-Heading $Sheet 'group' 'Docker ラベル  dockerLabels'; Add-Map $Sheet 'dockerLabels' $v 'ラベル' }
    Add-RestItems $Sheet @(, $bag) 'group'
}

# ---------------------------------------------------------------- 整形シート
function New-FormattedSheet {
    param($Item, [string]$SheetName, [string]$RawName, [string]$OverviewName, [string]$CreatedAt)
    $sheet = New-XlsxSheet $SheetName $script:SheetWidths -FreezeRows 2
    [void](Add-Bar $sheet (Get-EcsDisplayName $Item) 'title' 30)
    $back = if ($OverviewName) { @('一覧へ', 'sublink', 1, @($OverviewName, 'A1')) } else { @('', 'sub') }
    [void](Add-XlsxRow $sheet @(@("ECS タスク定義    取得元: $($Item.Source)    出力日時: $CreatedAt", 'sub', 6), $back, @('生データへ', 'sublink', 1, @($RawName, 'A1'))) -Height 18)

    $bag = New-Bag $Item.Def

    Add-Heading $sheet 'section' '基本情報'
    Add-KvList $sheet $bag @('family', 'revision', 'taskDefinitionArn', 'status', 'requiresCompatibilities', 'compatibilities', 'networkMode', 'cpu', 'memory',
        'runtimePlatform', 'taskRoleArn', 'executionRoleArn', 'ephemeralStorage', 'pidMode', 'ipcMode', 'enableFaultInjection', 'trustedExecutionConfiguration',
        'registeredAt', 'registeredBy', 'deregisteredAt', 'deleteRequestedAt') $true

    $cd = Pop-Prop $bag 'containerDefinitions'
    if ($null -ne $cd) {
        $isList = $null -ne $cd.Items
        if ($isList) { foreach ($c in $cd.Items) { if ($null -eq $c.Props) { $isList = $false } } }
        if (-not $isList) { Add-Heading $sheet 'section' 'コンテナ  containerDefinitions'; Add-Kv $sheet 'containerDefinitions' $cd }
        else {
            $n = $cd.Items.Count
            Add-Heading $sheet 'section' "コンテナ一覧  containerDefinitions ($n 件)"
            [void](Add-XlsxRow $sheet @(@('コンテナ', 'head'), @('イメージ', 'head', 2), @('必須', 'head'), @("CPU / メモリ`n(ユニット / MiB)", 'head'), @('ポート', 'head'), @('依存先 (条件)', 'head', 2)))
            # リンク先の行は、コンテナの詳細を書くとき (Add-Container) に決まる
            $links = @(foreach ($c in $cd.Items) { , @($SheetName, 'A1') })
            for ($i = 0; $i -lt $n; $i++) {
                $c = $cd.Items[$i]
                $mem = Get-JsonText $c 'memory'
                $res = Get-JsonText $c 'memoryReservation'
                if ($res) { $mem = $(if ($mem) { "$mem`n" }) + "予約 $res" }
                $cpu = Get-JsonText $c 'cpu'
                $cm = if ($cpu -or $mem) { $(if ($cpu) { $cpu } else { '-' }) + ' / ' + $(if ($mem) { $mem } else { '-' }) } else { '' }
                $name = Get-JsonText $c 'name'
                if (-not $name) { $name = '(名前なし)' }
                [void](Add-XlsxRow $sheet @(@($name, 'link', 1, $links[$i]), (New-TextCell (Get-JsonText $c 'image') 2), (New-TextCell (Get-JsonText $c 'essential')),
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
        Add-Heading $sheet 'section' "ボリューム  volumes$(if ($null -ne $v.Items) { " ($($v.Items.Count) 件)" })"
        if ($null -eq $v.Items) { Add-Kv $sheet 'volumes' $v }
        else {
            for ($i = 0; $i -lt $v.Items.Count; $i++) {
                $vol = $v.Items[$i]
                if ($null -eq $vol.Props -or -not $vol.Props.Count) { Add-Kv $sheet "volumes[$i]" $vol; continue }
                $name = Get-JsonText $vol 'name'
                if (-not $name) { $name = '(名前なし)' }
                Add-Heading $sheet 'group' $name
                foreach ($p in $vol.Props) { Add-Kv $sheet $p.Name $p }
            }
        }
    }
    foreach ($def in @(@('placementConstraints', 'タスク配置の制約', @('type', 'expression')), @('inferenceAccelerators', 'Elastic Inference アクセラレーター', @('deviceName', 'deviceType')))) {
        $v = Pop-Prop $bag $def[0]
        if ($null -ne $v) { Add-Heading $sheet 'section' "$($def[1])  $($def[0])"; Add-ObjectTable $sheet $def[0] $v $def[2] }
    }
    $v = Pop-Prop $bag 'proxyConfiguration'
    if ($null -ne $v) { Add-Heading $sheet 'section' 'プロキシ設定  proxyConfiguration'; Add-Kv $sheet 'proxyConfiguration' $v }

    # タグは、AWS CLI の結果では taskDefinition の外側、コンソールの JSON では内側にある
    $outer = New-Bag $Item.Envelope
    [void]$outer.Done.Add($Item.Def)
    foreach ($b in @($bag, $outer)) {
        $v = Pop-Prop $b 'tags'
        if ($null -ne $v) { Add-Heading $sheet 'section' 'タグ  tags'; Add-ObjectTable $sheet 'tags' $v @('key', 'value') }
    }
    $attr = Pop-Prop $bag 'requiresAttributes'
    Add-RestItems $sheet @($bag, $outer) 'section'
    if ($null -ne $attr) {
        Add-Heading $sheet 'section' "必要な機能  requiresAttributes$(if ($null -ne $attr.Items) { " ($($attr.Items.Count) 件。ECS が自動で設定した項目)" })"
        Add-ObjectTable $sheet 'requiresAttributes' $attr @('name', 'value')
    }
    return $sheet
}

# ---------------------------------------------------------------- 生データシート
function New-RawSheet {
    # JSON を受け取ったままの行で出す。A 列 = 行番号、B 列 = 内容
    param($Item, [string]$SheetName, [string]$FormattedName)
    $text = ConvertTo-CellText ($Item.RawText.TrimStart([char]0xFEFF))
    # 末尾の空行は出さない
    $end = $text.IndexOf([char]10, $text.TrimEnd().Length)
    if ($end -ge 0) { $text = $text.Substring(0, $end) }
    $plain = $text -split "`n"
    $xmlLines = (ConvertTo-XmlText $text) -split "`n"
    $sheet = New-XlsxSheet $SheetName ([double[]]@(11, 140)) -FreezeRows 1
    $px = Get-SpanPx $sheet 2 1
    $title = "$(Get-EcsDisplayName $Item)   生データ (JSON)   取得元: $($Item.Source)"
    foreach ($line in $plain) { if ($line.Length -gt $script:MaxCellChars) { $title += "   ※ 1 つのセルに入る文字数の上限 (32,767 文字) を超える行は、「続き」の行に分けています"; break } }
    [void](Add-XlsxRow $sheet @(@('整形シートへ', 'codelink', 1, @($FormattedName, 'A1')), @($title, 'codehead')) -StartCol 1 -Height 20)
    # 行数が多いので、Add-XlsxRow を通さずに直接書く
    $limit = $px * 750.0 / 10; $em = $script:MonoEm
    $sl = $script:XlsxStyleIndex['codeline']; $sc = $script:XlsxStyleIndex['code']; $sw = $script:XlsxStyleIndex['codewrap']
    $xml = $sheet.Xml
    $r = $sheet.Row
    for ($i = 0; $i -lt $plain.Length; $i++) {
        $line = $plain[$i]
        $label = [string]($i + 1)
        $oneLine = $line.Length -le 90
        if (-not $oneLine -and $line.Length -lt 1000) {
            $sum = 0
            foreach ($c in $line.ToCharArray()) { $sum += $em[$c] }
            $oneLine = $sum -le $limit
        }
        if ($oneLine) {
            $r++
            [void]$xml.Append("<row r=""$r"" ht=""15"" customHeight=""1""><c r=""A$r"" s=""$sl"" t=""inlineStr""><is><t>$label</t></is></c><c r=""B$r"" s=""$sc"" t=""inlineStr""><is><t xml:space=""preserve"">$($xmlLines[$i])</t></is></c></row>")
            continue
        }
        foreach ($part in (Split-LongText $line)) {
            $r++
            # 長い行は折り返して見せる。1 行の高さの上限に収まらないほど長い行は、折り返さずに 1 行で出す
            # (幅は 1 文字あたり平均 500 以上なので、明らかに収まらない長さなら折り返しを調べない)
            $n = 0
            if ($part.Length * 500 -le $limit * $script:MaxRowLines) { $n = (Get-WrapStarts $part $limit $em).Count }
            $style = $sc; $ht = 15
            if ($n -gt 1 -and $n -le $script:MaxRowLines) { $style = $sw; $ht = $n * 14 + 2 }
            [void]$xml.Append("<row r=""$r"" ht=""$ht"" customHeight=""1""><c r=""A$r"" s=""$sl"" t=""inlineStr""><is><t>$label</t></is></c><c r=""B$r"" s=""$style"" t=""inlineStr""><is><t xml:space=""preserve"">").Append((ConvertTo-XmlText $part)).Append('</t></is></c></row>')
            $label = '続き'
        }
    }
    $sheet.Row = $r
    return $sheet
}

# ---------------------------------------------------------------- 一覧シート
function Add-HeadRow {
    # 見出しの行。Titles の要素は文字列か (文字列, 結合する列数)
    param($Sheet, [object[]]$Titles)
    $cells = [object[]]::new($Titles.Count)
    for ($i = 0; $i -lt $Titles.Count; $i++) { $t = @($Titles[$i]); $cells[$i] = @($t[0], 'head', $t[1]) }
    [void](Add-XlsxRow $Sheet $cells)
}

function Get-ListText {
    # 一覧に出す値。配列は 1 要素を 1 行にする。Note: タスクの CPU とメモリには、vCPU と GB に直した値を次の行に添える
    param($Node, [string]$Key, [switch]$Note)
    $v = Get-JsonProp $Node $Key
    if ($null -eq $v) { return '' }
    if ($null -ne $v.Items) {
        if (-not (Test-ScalarArray $v)) { return '' }
        return (@(foreach ($i in $v.Items) { $i.Text }) -join "`n")
    }
    $t = [string]$v.Text
    if ($Note) { $m = Get-RootNote $Key $t; if ($m) { $t += "`n($m)" } }
    return $t
}

function New-OverviewSheet {
    param([object[]]$Items, [object[]]$Names, [string]$SheetName, [string]$CreatedAt)
    $sheet = New-XlsxSheet $SheetName ([double[]]@(2, 8, 38, 11, 12, 15, 18, 14, 17, 15, 11, 34, 32, 12)) -FreezeRows 2
    [void](Add-Bar $sheet 'ECS タスク定義 一覧' 'title' 30 13)
    [void](Add-Bar $sheet "$($Items.Count) 件    出力日時: $CreatedAt" 'sub' 18 13)
    Add-XlsxGap $sheet
    [void](Add-Bar $sheet 'タスク定義' 'section' 21 13)
    Add-HeadRow $sheet @('No.', 'ファミリー', 'リビジョン', 'ステータス', '起動タイプ', 'OS / CPU', 'ネットワーク', 'CPU', 'メモリ', 'コンテナ数', '登録日時', '取得元', '生データ')
    for ($i = 0; $i -lt $Items.Count; $i++) {
        $d = $Items[$i].Def
        $platform = Get-JsonProp $d 'runtimePlatform'
        $os = ("$(Get-JsonText $platform 'operatingSystemFamily')`n$(Get-JsonText $platform 'cpuArchitecture')").Trim([char]10)
        $cd = Get-JsonProp $d 'containerDefinitions'
        $count = if ($null -ne $cd.Items) { [string]$cd.Items.Count } else { '' }
        $registered = Get-JsonText $d 'registeredAt'
        $time = Get-TimeNote $registered
        if ($time) { $registered = $time }
        $family = if ($Items[$i].Family) { $Items[$i].Family } else { '(family なし)' }
        [void](Add-XlsxRow $sheet @(@([string]($i + 1), 'value'), @($family, 'link', 1, @($Names[$i].Sheet, 'A1')), (New-TextCell $Items[$i].Revision),
                (New-TextCell (Get-JsonText $d 'status')), (New-TextCell (Get-ListText $d 'requiresCompatibilities')), (New-TextCell $os), (New-TextCell (Get-JsonText $d 'networkMode')),
                (New-TextCell (Get-ListText $d 'cpu' -Note)), (New-TextCell (Get-ListText $d 'memory' -Note)), (New-TextCell $count),
                (New-TextCell $registered), (New-TextCell $Items[$i].Source), @('JSON', 'link', 1, @($Names[$i].Raw, 'A1'))))
    }
    Add-XlsxGap $sheet
    [void](Add-Bar $sheet 'コンテナ' 'section' 21 13)
    Add-HeadRow $sheet @('No.', 'タスク定義', @('コンテナ', 2), @('イメージ', 5), '必須', '依存先 (条件)', 'ログドライバー', 'ポート')
    for ($i = 0; $i -lt $Items.Count; $i++) {
        $cd = Get-JsonProp $Items[$i].Def 'containerDefinitions'
        if ($null -eq $cd.Items) { continue }
        foreach ($c in $cd.Items) {
            [void](Add-XlsxRow $sheet @(@([string]($i + 1), 'value'), @((Get-EcsDisplayName $Items[$i]), 'value'), (New-TextCell (Get-JsonText $c 'name') 2), (New-TextCell (Get-JsonText $c 'image') 5),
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
    $now = [datetime]::Now.ToString('yyyy/MM/dd HH:mm:ss', $script:Invariant)
    $sheets = [System.Collections.Generic.List[object]]::new()
    if ($overview) { $sheets.Add((New-OverviewSheet $Items $names $overview $now)) }
    for ($i = 0; $i -lt $Items.Count; $i++) {
        $sheets.Add((New-FormattedSheet $Items[$i] $names[$i].Sheet $names[$i].Raw $overview $now))
        $sheets.Add((New-RawSheet $Items[$i] $names[$i].Raw $names[$i].Sheet))
    }
    Save-Xlsx $sheets.ToArray() $Path
}
