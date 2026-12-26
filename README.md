# ECS_Tasks_formatter

AWS ECS のタスク定義の JSON を、モノトーンの見やすい Excel ブックにするツールです。
Windows 11 に最初から入っている Windows PowerShell 5.1 だけで動きます。モジュールの追加は不要で、ブックの作成に Excel も使いません (開くときだけ使います)。

## 使い方

ZIP をダウンロードして展開するか、`git clone` して、目的の bat をダブルクリックします。

| bat | 使う場面 | 操作 |
| --- | --- | --- |
| `1_ClipboardToExcel.bat` | 1 件をすぐ Excel にする | JSON をコピーしてから起動する |
| `2_ClipboardToExcel_Multi.bat` | 複数サービスを 1 つのブックにまとめる | 先に起動し、「準備ができました」が出てから JSON を 1 件ずつコピーして、最後に Enter |
| `3_JsonFilesToExcel.bat` | 保存済みの JSON ファイルを使う | ファイルやフォルダを bat にドラッグ＆ドロップする。または `input` フォルダに置いて起動する |
| `4_DownloadFromAWS.bat` | AWS CLI で取得する (任意) | 起動して、クラスターとサービスを番号で選ぶ |

できたブックは `output` フォルダに保存され、自動で開きます。

### JSON をコピーする場所

AWS マネジメントコンソールの **ECS → タスク定義 → リビジョン → JSON** タブでコピーします。
複数サービスの場合は `2_ClipboardToExcel_Multi.bat` を起動しておき、サービスごとにこの操作を繰り返します。同じ内容を 2 回コピーしても、取り込むのは 1 回です。

`2_` の bat は、起動したときにクリップボードを空にします。起動前にコピーした内容は取り込まないので、必要な場合は起動後にコピーし直してください。
`1_` の bat は反対に、起動した時点でクリップボードにある JSON を変換します。`3_` と `4_` の bat はクリップボードを使いません。

AWS CLI の結果もそのまま使えます。

```
aws ecs describe-task-definition --task-definition my-task --include TAGS > my-task.json
```

### 読み込める JSON

- コンソールの「JSON」タブの内容と、そこからダウンロードしたファイル
- `aws ecs describe-task-definition` の結果 (`taskDefinition` で包まれた形。外側の `tags` も表示)
- `aws ecs register-task-definition` に渡す JSON
- 上のものを配列にしたもの、続けて並べたもの (1 ファイルに複数件)

文字コードは UTF-8、UTF-16、Shift_JIS を自動で判定します。CloudFormation のテンプレートには対応していません。

## できるブック

```
一覧                      タスク定義とコンテナの一覧 (2 件以上のときだけ)
├─ <family>_<revision>        整形シート
├─ <family>_<revision>_JSON   生データシート
├─ <family>_<revision>        整形シート
└─ <family>_<revision>_JSON   生データシート
```

**整形シート**: 基本情報、コンテナ一覧、コンテナごとの詳細、ボリューム、タグ、必要な機能の順に並びます。

- 日本語の項目名と JSON のキーを並べて表示します。項目名は、できるだけ AWS の日本語ドキュメントの用語に合わせています。
- コンテナごとに、ポートマッピング、環境変数、シークレット、依存関係、ヘルスチェック、ログ設定、FireLens、マウントポイントなどを表にします。
- ツールが知らない項目は「その他の項目」に、`[]` や `null` の項目は「値が空の項目」に出します。JSON にある項目は省きません。
- 値は書かれているとおりに出します。タスクの CPU とメモリ、登録日時には、vCPU、GB、PC の時刻に直した値をかっこ書きで添えます。
- 見ただけでは分からない値は、`(空文字)`、`(空白のみ、2 文字)` のように言葉で示します。表の `-` は、その項目が JSON にないことを表します。

**生データシート**: 受け取った JSON を、改行と字下げも含めてそのまま、行番号を付けて出します。

シート名は Excel の上限 (31 文字) に合わせます。長い family は途中を `~` で省き、末尾を残します。

## 注意

- **環境変数の値は隠しません。** パスワードなどを `environment` に直接書いている場合は、整形シートと生データシートの両方にそのまま出ます。ブックを渡す相手に注意してください。
- `input` と `output` は `.gitignore` に入れてあります。
- 1 つのセルに入る長さと行の高さには Excel の上限があります。超える値は、整形シートでは「(続き)」、生データシートでは「続き」の行に分けます。

## AWS CLI での取得 (任意)

`4_DownloadFromAWS.bat` は、AWS CLI がインストール済みで、認証が済んでいる PC で使えます。選んだサービスが今使っているタスク定義を取得し、JSON を `input` に保存して Excel にします。
使うのは参照だけのコマンドです (`list-clusters`、`list-services`、`describe-services`、`describe-task-definition`)。

プロファイルとリージョンは `config.psd1` で指定します。コマンドラインからは次のように指定できます。

```
4_DownloadFromAWS.bat -Cluster my-cluster -Service svc-a,svc-b -AwsProfile stg -Region ap-northeast-1
4_DownloadFromAWS.bat -TaskDefinition my-task:12,other-task
```

`-Service` を省くと、クラスターの全サービスが対象です。
複数のタスク定義は同時に取得します (最大 6 件ずつ)。取得できないものがあっても、`[NG]` と表示して残りでブックを作ります。タグを読む権限がない場合は、タグなしで取得します。

## 設定 (config.psd1)

| 項目 | 内容 | 初期値 |
| --- | --- | --- |
| `OpenOutput` | できたブックを自動で開く | `$true` |
| `AwsProfile` | AWS CLI のプロファイル名 | 空 (既定のプロファイル) |
| `AwsRegion` | リージョン | 空 (プロファイルの設定) |

どの bat にも、`-OutputPath <ファイル名.xlsx>` (出力先) と `-NoOpen` (開かない) を指定できます。相対パスは、コマンドを実行したフォルダが基準です。

```
3_JsonFilesToExcel.bat -NoOpen -OutputPath result.xlsx my-task.json
```

終了コードは、0 = ブックを作った、1 = 変換するものがなかった (または作成をやめた)、2 = 失敗した、です。

## 困ったとき

| 表示 | 対処 |
| --- | --- |
| JSON が途中で切れています / 先頭の { がありません | 先頭の `{` から末尾の `}` まで全体をコピーし直す |
| 文字列の途中に改行が入っています | ターミナルの折り返しごとコピーしている。コンソールの JSON タブからコピーするか、ファイルに保存して使う |
| 余分な , があります / 「…」という書き方は使えません | JSON を手で直したときの書き間違い。表示された行と文字の位置を確認する |
| ECS のタスク定義ではありません | `containerDefinitions` を含む JSON か確認する |
| ファイルまたはフォルダが見つかりません | パスに `&` があると、ドラッグ＆ドロップでは途中までしか渡らない。`input` フォルダに置いて起動する |
| config.psd1 に使えない値があります | 値を `$true`、`$false`、`'文字列'` のどれかで書く |

## ファイル構成

```
*.bat                                 起動用
config.psd1                           設定
scripts/Convert-EcsTaskDefinition.ps1 変換 (クリップボード、ファイル)
scripts/Get-EcsTaskDefinition.ps1     AWS CLI での取得
scripts/EcsCommon.ps1                 JSON の解析、タスク定義の取り出し
scripts/EcsWorkbook.ps1               シートの組み立て
scripts/EcsXlsx.ps1                   .xlsx の書き出し
samples/                              架空のタスク定義 3 件
tests/Run-Tests.ps1                   自動テスト
```

動きを試すには、`samples` フォルダを `3_JsonFilesToExcel.bat` にドラッグ＆ドロップしてください。

自動テストは次のように実行します。AWS には接続しません。クリップボードを使うテストがあるため、終わるまでコピーの操作は控えてください (内容は終了後に元へ戻します)。

```
powershell -NoProfile -ExecutionPolicy Bypass -File tests\Run-Tests.ps1
```
