# 検算・照合ツール 公開状況（2026-12-08 時点）

## Vercel（完了）

- 本番URL: https://kensan-shogo-tool.vercel.app/
- プロジェクト: kensan-shogo-tool（ID: prj_pWpu7VrddboOfHSctEBDoKnQI7U2、チーム: yuruyuru0134-cmyks-projects）
- デプロイID: dpl_GyjwHekNJ5BrEQ4V48dSZTTBKoZi（READY / production）

### 検証結果

- 画面: 本番URLにアクセスし、入力フォーム（ファイルA/B、キー列、検算列、許容誤差）が表示されることを確認。
- API（CSV）: samples/sample_a.csv と sample_b.csv（キー=コード、検算=数量,金額、許容誤差0）を POST し、CLI と完全一致する結果を確認。
  - 合計: 数量 A28 / B30（ずれ）、金額 A27,700 / B28,600（ずれ）
  - ずれ一覧 4件: A005=Aのみ、A006=Bのみ、A002 金額 3,000→3,200（差200）、A003 数量 3→6（差3）
  - 判定: 「ずれがあります」
- API（Excel）: sample_a.xlsx / sample_b.xlsx でも同じ結果（判定「ずれがあります」、ずれ4件）。openpyxl がサーバーレス環境で動作することも確認。
- ローカル検証: CLI は従来どおり動作（終了コード2、ずれ4件）。API の処理関数 run_check の結果が CLI と一致すること、存在しない列名では理由付きエラーを返すことも確認。

## GitHub（未完了 ― リポジトリ作成だけが残っています）

- 予定URL: https://github.com/yuruyuru0134-cmyk/kensan-shogo-tool
- 詰まった箇所: GitHubコネクタ（公式MCP）の create_repository が
  `POST https://api.github.com/user/repos: 403 Resource not accessible by integration`
  で失敗。引数を最小（name のみ）にしても同じ結果で、インテグレーション（GitHub App）トークンではユーザーアカウントへの新規リポジトリ作成が許可されていないことが原因です。認証アカウント自体は yuruyuru0134-cmyk で接続済み・読み取りや既存リポジトリの操作は可能な状態です。gh CLI はこのマシンでは未ログインです。
- 済んでいる準備: ローカルで git init（main）＋初回コミット済み。含まれるファイルは kensan.py、README.md、samples/（csv・xlsx・レポート例）、thumb.png、index.html、api/check.py、requirements.txt、vercel.json、.gitignore、本ファイル。
- 残り作業（リポジトリが用意でき次第すぐ実施可能）:
  1. 空の公開リポジトリ `kensan-shogo-tool` を yuruyuru0134-cmyk アカウントで作成する（西田さんに https://github.com/new で作ってもらうのが最短。README等の初期ファイルは付けない）。
  2. コネクタの push_files で main ブランチへ一括 push する（push_files は UTF-8 テキスト前提のため、thumb.png と samples/*.xlsx のバイナリ2種は push できない場合があります。その場合はテキストファイルのみ先に push し、バイナリは別途手段を検討します）。
  3. ポートフォリオ work「kensan-shogo-tool」の links に GitHub 行を追加する。

## 改修（2026-12-08）: 縦持ちファイル対応と吹き出し説明

### 改修内容

1. **縦持ち（行列が入れ替わった）ファイルへの対応**
   - kensan.py: `--transpose-a` / `--transpose-b` オプションを追加。指定した側は、読み込んだ表を行列入れ替え（元の1列目＝項目名が見出しになり、2列目以降の各列が1レコードになる）してから通常の表として扱う。入れ替え後に空白だけになった行（＝元の空列）は、通常読み込みの空白行と同じ扱いで除く。
   - api/check.py: リクエストの `transpose_a` / `transpose_b`（真偽）を受け取り、同様に処理。
   - index.html: ファイルA・Bそれぞれに「縦持ち（行列が入れ替わった）ファイル」のチェックボックスを追加。
2. **Web画面の吹き出し説明**
   - index.html の各入力項目（ファイル選択、キー列、検算列、許容誤差、縦持ちチェック）に、常時表示の吹き出し風の説明文を追加。

### 検証結果

- ローカルCLI: 通常照合は従来どおり（ずれ4件・判定「ずれがあります」・終了コード2、変化なし）。sample_b.csv を転置したファイルとの `--transpose-b` 照合、および sample_a 側を転置した `--transpose-a` 照合の結果が、通常照合と完全一致。転置した .xlsx でも同じ結果。
- ローカルAPI（run_check）: 通常・transpose_a・transpose_b の結果がすべて完全一致。フラグ無しで転置ファイルを渡した場合は、列が無い旨の理由付きエラーになることも確認。
- 本番（https://kensan-shogo-tool.vercel.app/）: 再デプロイ（dpl_DuCifuWrMbhLDSDg5hRpbszNaYZc、READY / production）。画面にチェックボックスと吹き出し説明が表示されることを確認。APIへ通常ファイルと転置ファイルをPOSTし、両方とも合計（数量 A28/B30、金額 A27,700/B28,600）・ずれ4件・判定「ずれがあります」で完全一致。

### GitHub

- リポジトリは作成済み（https://github.com/yuruyuru0134-cmyk/kensan-shogo-tool）。今回の改修分（kensan.py、api/check.py、index.html、README.md、DEPLOY.md）を push 済み。

## ポートフォリオ（microCMS）

- work「kensan-shogo-tool」の links に Vercel の行を設定済み（読み戻し確認済み）:
  `Webアプリ（Vercel） | https://kensan-shogo-tool.vercel.app/`
- GitHub の行はリポジトリ作成後に追加します。他のフィールドは変更していません。
