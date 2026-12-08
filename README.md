# 住所 → 郵便番号 付与API

ブラウザで開いて CSV / Excel をアップロードすると、郵便番号列を追加した Excel が返ってきます。

## 公開（Render）
1. https://render.com にGitHubアカウントでログイン
2. New → Blueprint → このリポジトリを選ぶ（render.yaml を自動で読み込みます）
3. 数分でビルド完了。表示される https://postal-api-xxxx.onrender.com が公開URLです
   - ビルド時に日本郵便のデータを自動ダウンロードします
   - 無料プランは15分アクセスがないと停止し、次のアクセスで起動に30秒〜1分ほどかかります
   - 郵便番号データの更新は Render の「Manual Deploy」で再ビルドすれば反映されます

## セットアップ
1. `pip install -r requirements.txt`
2. 日本郵便の「住所の郵便番号（1レコード1行、UTF-8形式）」をダウンロード
   https://www.post.japanpost.jp/zipcode/dl/utf-zip.html → utf_ken_all.zip を展開し、
   `utf_ken_all.csv` を app.py と同じフォルダに置く
3. `python app.py`（ポート8000。変更は `PORT=9000 python app.py`）

※ 動作確認だけなら `KEN_ALL_PATH=sample_ken_all.csv python app.py`（数件だけのサンプル）

## 使い方
```bash
# ファイルごと（CSV / Excel）。「住所」を含む列を自動検出
curl -F "file=@住所リスト.csv" http://localhost:8000/fill -o 結果.csv
# 列名を指定・Excelで受け取る
curl -F "file=@list.xlsx" -F "column=所在地" -F "format=xlsx" http://localhost:8000/fill -o out.xlsx
# 1件だけ（format=csv でCSVでも受け取れます）
curl -G --data-urlencode "address=東京都千代田区千代田1-1" http://localhost:8000/lookup
```

## 返ってくる列
- 郵便番号（123-4567 形式、住所列の左に挿入）
- 判定：一致 / 一致(丁目判定) / 要確認(候補…) / 市区町村のみ一致 / 見つからず / 空欄

## 注意
- 大口事業所の個別番号（jigyosyo.csv）には未対応
- 京都の通り名表記など特殊な住所は「市区町村のみ一致」「要確認」になることがあります
