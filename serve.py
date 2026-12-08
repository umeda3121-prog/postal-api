"""本番用の起動スクリプト（Render の startCommand から呼ばれる）

- プロセスは1つだけ（データを複製しないので、無料プランのメモリ 512MB に収まる）
- 郵便番号データを読み込み終えてからポートを開く（起動途中の 502 を防ぐ）
- waitress があれば waitress で、なければ Flask 標準サーバー（マルチスレッド）で動かす
"""
import os

from app import create_app

app = create_app()
port = int(os.environ.get("PORT", 8000))

try:
    from waitress import serve
except ImportError:
    print("waitress が見つからないため Flask 標準サーバーで起動します", flush=True)
    app.run(host="0.0.0.0", port=port, threaded=True)
else:
    print(f"waitress で起動します (port {port})", flush=True)
    serve(app, host="0.0.0.0", port=port, threads=4, channel_timeout=300)
