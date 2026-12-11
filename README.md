# スケジュール演算（Web 版）

PC 版のスケジュール演算アプリを，iPhone と PC のブラウザで使えるようにしたものです．

- 画面と計算は PC 版と同じです．PC 版の Python のコードを，ブラウザの中の Python（[Pyodide](https://pyodide.org/)）で動かしています．
- データは自分の Google Drive に保存し，iPhone と PC で同期します．
- オフラインでも開けて，入力もできます．ネットにつながったときに同期します．
- このリポジトリにはアプリのコードだけを置きます．予定の中身は入りません．

## 最初の設定

### 1. Google Cloud

1. https://console.cloud.google.com でプロジェクトを作る．
2. 「API とサービス」→「ライブラリ」で Google Drive API を有効にする．
3. OAuth 同意画面（Google Auth Platform）を設定する．対象は「外部」，テストユーザーに自分の Gmail アドレスを追加する．
4. 「認証情報」→「OAuth クライアント ID を作成」．種類は「ウェブ アプリケーション」．
   - 承認済みの JavaScript 生成元：`https://（ユーザー名）.github.io`
   - 承認済みのリダイレクト URI：`https://（ユーザー名）.github.io/（リポジトリ名）/`（末尾の / も入れる）
5. 表示されたクライアント ID（`….apps.googleusercontent.com`）を控える．公開されても問題ない値です．

### 2. config.js

`config.js` の `clientId: ""` の "" の中にクライアント ID を貼り付けて保存する．GitHub の画面でファイルを開き，鉛筆のボタンで直せます．

### 3. GitHub Pages

Settings → Pages → Build and deployment で，Source を「Deploy from a branch」，Branch を `main` と `/ (root)` にして Save．数分で `https://（ユーザー名）.github.io/（リポジトリ名）/` が開けるようになります．

### 4. はじめて使うとき

1. PC でサイトを開き，左の欄（右上の「設定」）の「Google にログイン」を押す．
2. Drive の利用を許可する．このアプリが作ったファイルだけを読み書きする許可です．
3. 「プロジェクト・タスク・イベント」タブの「PC 版のデータ（CSV）を読み込む」で，PC 版のデータフォルダにある `projects.csv`・`tasks.csv`・`events.csv`・`daily_reviews.csv`・`work_log.csv`（あれば `settings.json` も）をまとめて選ぶ．管理シートの xlsx を読み込むこともできます．
4. 自動で同期され，Drive に「スケジュール演算（Web版）」フォルダと `schedule-data.json` ができます．

### 5. iPhone

Safari でサイトを開き，共有ボタン →「ホーム画面に追加」．ホーム画面から開いて，一度 Google にログインします（Safari とホーム画面のアプリはログインが別です）．

## 同期のしかた

- 入力はまず端末に保存し，つながっていれば数秒後に Drive と同期します．右上のボタンで同期の状態（同期済み・未同期の件数・オフライン）がわかり，押すとすぐ同期します．
- 同じ行（同じ ID のイベント・タスクなど）を2台で変えたときは，入力した時刻が新しいほうを残します．削除も削除した時刻で比べます．
- オフライン中に2台で新しい行を作って ID が重なったときは，あとから同期した端末の行の ID を付け直します（例 E51 → E52）．付け直したことは左の欄に出ます．
- Google のログインは1時間ほどで切れます．アプリを開き直すと自動でログインし直します．開いたまま期限が切れたら，右上のボタンを押すとログインし直して同期します．
- Drive の `schedule-data.json` には前の版が残るので，Drive の「版を管理」から戻せます．

## 更新のしかた

新しいファイル一式をリポジトリにアップロードして上書きします．`config.js` は上書きしないでください（クライアント ID が消えます）．開いている端末は，次に開いたときに新しい版になります．

## 安全のために

- GitHub と Google のアカウントには2段階認証を設定してください．
- Drive への許可は，このアプリが作ったファイルだけに限っています（`drive.file`）．

## ファイル

| ファイル | 中身 |
| --- | --- |
| `index.html` | 画面（PC 版の画面から作ったもの） |
| `web.js` | Python の起動，端末内の保存，Google ログイン，Drive との同期 |
| `sync.js` | 同期の合わせ方（行ごとに新しい入力を残す） |
| `sw.js` | オフラインで開くための仕組み |
| `config.js` | クライアント ID などの設定 |
| `py/` | PC 版と同じ Python のコード |
| `pyodide/` | ブラウザで Python を動かす Pyodide（Mozilla Public License 2.0） |
