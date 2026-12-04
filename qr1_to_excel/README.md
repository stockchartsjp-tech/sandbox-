# Qr1 → Excel 取得スクリプト(初版)

Edge で Qr1 にログインし、Excel に並べた銘柄・項目の値を画面から読み取って、別の xlsx に書き出します。

**Qr1 の画面部品は実画面を見ずに仮置きしています【推測】。** 最初に「調査モード」を1回動かし、その結果を見て `qr1_config.json` を直す前提です。

## 準備

```powershell
pip install playwright openpyxl
```

Edge はインストール済みのものを使うので、`playwright install` は不要です。

## 入力 Excel の作り方

1行目が見出しで、「コード」列に銘柄コード、それ以外の列名が取得したい項目です。項目を変えたいときは列を足すか消すだけで済みます。

| コード | 現在値 | 前日比 | 出来高 |
|---|---|---|---|
| 7203 | | | |
| 6758 | | | |

`銘柄リスト_サンプル.xlsx` がひな形です。テキストファイル(1行1銘柄)も読めますが、その場合は `--items 現在値,前日比` で項目を指定します。

出力は入力ファイルを複製し、空欄に値を書き込み、「取得時刻」列を足したものです。入力ファイルは書き換えません。

## 項目の読み取り方

Qr1 は値の部品に `comet-v-<任意>-7203-DPP||…` のような id を付けています(2026-12-04 に確認)。`qr1_config.json` の `items` に、Excel の見出しと項目コードの対応を書いてあり、銘柄コードを入れた id で値を直接読みます。

| 見出し | コード | 見出し | コード |
|---|---|---|---|
| 銘柄名 | NAME | 時価総額(億円) | MKCP |
| 現在値 / 現在値時刻 | DPP / DPP:T | PER / PBR / ROE | RPER / RPBR / ROEL |
| 前日比 / 騰落率(%) | DYWP / DYRP | 配当利回り / EPS | SYIE / EPSF |
| 始値・高値・安値(と各時刻) | DOP / DHP / DLP | 年初来高値 / 年初来安値 | YHPR / YLPR |
| 出来高(千株) | DV | 売気配 / 買気配(と数量) | Q1AP / Q1BP(AV / BV) |
| 売買代金(百万円) | DJ | VWAP / 基準値 / 上限 / 下限 | VWAP / DSP / DSPH / DSPL |
| 前日終値 / Tick回数 | PRP / NOTI | | |

id で見つからない場合や、表に無い見出しは、画面上の同じ文字のラベルを探し、そのすぐ後ろの値を読みます。新しい項目を足したいときは、`--inspect` で出る `ids_masked.json` から項目コードを探して `items` に1行足します。

## ログイン

次の3通りから選べます。

1. 環境変数 `QR1_USER` と `QR1_PASS` に入れておく。
2. 何も設定せずに起動し、実行時に入力する(パスワードは画面に出ません)。
3. `--manual-login` を付け、開いた Edge で自分でログインしてから Enter を押す。二段階認証がある場合や、ログイン欄を自動で見つけられない場合はこれを使います。

ログイン状態は `.qr1_profile/` に保存されます。次回からログインを省ける場合があります【推測】。このフォルダは git に入れません。

## 使い方

```powershell
# 1) 調査モード(最初に1回): 画面構造を inspect_out/ に保存
python qr1_fetch.py --manual-login --inspect 7203

# 2) 本番
python qr1_fetch.py --input 銘柄リスト.xlsx
python qr1_fetch.py --input 銘柄リスト.xlsx --output 今日の株価.xlsx
```

## 調査モードで分かること

`inspect_out/` に次のファイルができます。

- `screen.png`: 画面のスクリーンショット
- `frames.json`: フレームの URL と、その中の入力欄の一覧(銘柄コード欄を見つけるのに使う)
- `frame*.html`: 各フレームの HTML
- `responses.json` / `websocket.json`: 画面が裏で受け取ったデータ。値が JSON などで届いているなら、画面を読むより通信を読むほうが安定します。

ここには相場データが含まれます。社外に出さず、リポジトリにも入れないでください(`.gitignore` で除外済み)。構造だけ共有する場合は、数値を消してから渡してください。

## 推測している箇所の一覧

| 箇所 | 仮の値 | 確かめ方 |
|---|---|---|
| ログイン URL | `start_sa.html` から入る | 実際にブラウザで開いて確認 |
| ログイン欄 | 見えている text / password 欄 | `--inspect` 前のログイン画面で確認 |
| 銘柄コード欄 | 最初に見えている text 欄、Enter で確定 | `frames.json` の inputs |
| 値の位置 | ラベルの右隣 | `frame*.html` |
| 画面の種類 | HTML で描かれている | 値が canvas 描画なら画面からは読めず、通信を読む方式に切り替える |

## 普段の Edge につなぐ(--attach、おすすめ)

スクリプトが自分で Edge を起動すると、Qr1 の画面が真っ白や灰色のまま進まないことがあります。その場合は、Edge を自分で起動してログインしておき、スクリプトはそこにつなぐだけにします。

1. PowerShell で、Qr1 用の Edge を起動します。普段の Edge とは別の窓・別のログイン状態になります。
   ```powershell
   Start-Process msedge -ArgumentList '--remote-debugging-port=9222', "--user-data-dir=$env:LOCALAPPDATA\qr1_edge"
   ```
2. 開いた Edge で、普段どおり Qr1 にログインし、メイン画面を出します。ログイン状態はこのフォルダに残るので、次回からは省けることがあります。
3. 別の PowerShell で実行します。
   ```powershell
   python qr1_fetch.py --attach --inspect 7203
   python qr1_fetch.py --attach --input 銘柄リスト.xlsx
   ```

終わっても Edge は閉じません。`--user-data-dir` を付けずに普段の Edge そのものにつなぐ方法は、最近の Edge ではセキュリティ上の理由で動かないことがあります【推測】。

## Edge が起動しないとき

Edge の窓が空白(about:blank)のまま進まず、コマンドプロンプトに「ブラウザを起動しました。」が出ない場合は、スクリプトが Edge を操作できていません。会社のPCでは、グループポリシーで Edge のリモート操作(RemoteDebuggingAllowed)が禁止されていることがあります【推測】。

確かめ方:Edge のアドレス欄に `edge://policy` と入れ、`RemoteDebuggingAllowed` が「false」になっていればこれが原因です。その場合は情報システム担当に相談するか、Playwright 付属の Chromium を使います。

```powershell
python -m playwright install chromium
python qr1_fetch.py --channel chromium --manual-login --inspect 7203
```

## 既知の制約

- 画面を1銘柄ずつ切り替えるので、銘柄が多いと時間がかかります(1銘柄あたり数秒)。
- Qr1 の画面改修で部品が変わると、設定の直しが必要になります。
- Qr1 に Excel 連携(RTD/DDE)の機能があれば、そちらのほうが速く安定します。利用可否は契約内容によります【要確認】。
- 自動取得や社内での再配布が Qr1 の利用規約上問題ないかは確認が必要です【要確認】。
