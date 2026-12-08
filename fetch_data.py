"""日本郵便の郵便番号データ（UTF-8版）をダウンロードして utf_ken_all.csv に展開する。
デプロイ時のビルドで実行される。"""
import io
import os
import urllib.request
import zipfile

URLS = [
    "https://www.post.japanpost.jp/service/search/zipcode/download/utf/zip/utf_ken_all.zip",  # 現行
    "https://www.post.japanpost.jp/zipcode/dl/utf/zip/utf_ken_all.zip",  # 旧URL（予備）
]
DEST = os.path.join(os.path.dirname(os.path.abspath(__file__)), "utf_ken_all.csv")

data, errors = None, []
for url in URLS:
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 postal-api"})
        with urllib.request.urlopen(req, timeout=120) as r:
            data = r.read()
        print("downloaded", url)
        break
    except Exception as e:  # noqa: BLE001
        errors.append(f"{url}: {e}")
if data is None:
    raise SystemExit("郵便番号データを取得できませんでした:\n" + "\n".join(errors))
with zipfile.ZipFile(io.BytesIO(data)) as z:
    name = next(n for n in z.namelist() if n.lower().endswith(".csv"))
    with open(DEST, "wb") as f:
        f.write(z.read(name))
print("saved", DEST, os.path.getsize(DEST), "bytes")
