# Changelog

本ファイルの形式は [Keep a Changelog](https://keepachangelog.com/ja/1.1.0/) に準拠し、
バージョン番号は [Semantic Versioning](https://semver.org/lang/ja/) に従います。

## [0.0.2] - 2026-12-31

セキュリティ点検（外部アクセス想定）で検出した P0（重大）／P1（高）の問題に対する修正版。

### Security（P0）

- 添付ファイル配信 `/attachments/<设备编号>/<ファイル名>` に**ログイン必須**を追加。未認証アクセスを遮断。
- 添付ファイル名をサーバー側で正規化（`sanitize_filename`）し、保存先ディレクトリ外への書き込み（パストラバーサル）を防止。
- 添付ファイルの拡張子を PDF / JPG / PNG / DOCX / XLSX に限定（サーバー側判定）。拒否したファイルは画面に明示。
- 添付配信を常にダウンロード形式（`Content-Disposition: attachment`）とし、`X-Content-Type-Options: nosniff` と CSP `sandbox` を付与（保存型 XSS の防止）。
- Secret Key 未設定時の固定既定キーを廃止。`Data_Storage/.flask_secret_key` に 256bit ランダム鍵を自動生成して保存（`chmod 600`）。

### Security（P1）

- CSRF 対策を全 POST に実装（`session` トークン + `hmac.compare_digest`、テンプレートへ自動注入）。
- ログイン試行回数の制限（既定 5 回／600 秒ロック、ユーザー名＋IP 単位）と、ログイン成功時のセッション再生成。
- ログイン画面からユーザー名の一覧表示を廃止（テキスト入力へ変更、ユーザー列挙の防止）。
- 初期パスワード（`88888888`）のままのログインを検出し、変更画面へ強制誘導。新パスワードは 8 文字以上かつ初期パスワード不可。
- 承認（`/approve/<row>`）、ユーザー削除（`/delete_user/<user>`）、ログアウト（`/logout`）を POST のみに変更（GET は 405）。
- 添付アップロードの合計サイズ上限（既定 20MB）を設定し、超過時は 413 ハンドラで案内。
- Cookie 属性を明示（`HttpOnly`、`SameSite=Lax`、HTTPS 時は `Secure`）。全レスポンスに `nosniff` を付与。
- 既定の待ち受けを `127.0.0.1`、デバッグを無効に変更。`0.0.0.0` 待受／デバッグ有効時は起動ログに警告。証明書指定による HTTPS 待受に対応。

### Added

- 環境変数：`DMP_SECRET_KEY_REQUIRED` / `DMP_MAX_UPLOAD_MB` / `DMP_LOGIN_MAX_ATTEMPTS` / `DMP_LOGIN_LOCK_SECONDS` / `DMP_HTTPS` / `DMP_SSL_CERT` / `DMP_SSL_KEY`
- `templates/`（9 画面）をリポジトリに同梱。

### Changed

- ログイン画面のユーザー名入力がプルダウンからテキスト入力へ変更。
- 添付ファイルのリンクがブラウザ内表示からダウンロードに変更。
- 初回ログイン時にパスワード変更画面へ遷移するようになった。

### Notes

- 既存環境を更新する場合、`Data_Storage/.flask_secret_key` が新規作成されます（Git 管理外）。
- 既存の添付ファイル名に許可外拡張子が含まれる場合、ダウンロードは可能ですが新規アップロードは拒否されます。

## [0.0.1] - 2026-12-22

### Added

- 設備状態の開始・終了を記録する Web 画面（Flask）
- 設備番号の入力補助（サジェスト表示）
- 未完了設備リスト（一覧表示、選択による入力画面への引き継ぎ）
- 状態記録の承認機能（一覧の状態・設備番号による絞り込み、詳細確認画面、承認実行）
- 状態開始時・終了時の添付ファイル登録と、画面からの内容確認
- ユーザー管理（追加・削除・ロール割り当て）とパスワード変更
- 4 ロールの権限制御（系统管理员 / 设备管理员 / 设备担当者 / 设备使用者）
- 設備使用者の操作制限（未完了が `发生异常` の場合は `故障中` へ固定、それ以外は入力拒否）
- Excel 保存時の書式保持（フォント・罫線・列幅）
- 設置フォルダ非依存の動作（`app.py` の位置を基準に `templates` / `Data_Storage` を解決）
- 環境変数による設定（`DMP_SECRET_KEY` / `DMP_HOST` / `DMP_PORT` / `DMP_DEBUG`）

### Notes

- データストアは Excel（`Data_Storage/*.xlsx`）。同時書き込みの排他制御は未実装。
- 起動は Flask 開発サーバーを想定（`python app.py`）。
