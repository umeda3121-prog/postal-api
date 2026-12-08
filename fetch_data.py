"""日本郵便の郵便番号データ（UTF-8版）をダウンロードして utf_ken_all.csv に展開する。
デプロイ時のビルドで実行される。"""
import io
import os
import urllib.request
import zipfile

URL = "https://www.post.japanpost.jp/zipcode/dl/utf/zip/utf_ken_all.zip"
DEST = os.path.join(os.path.dirname(os.path.abspath(__file__)), "utf_ken_all.csv")

with urllib.request.urlopen(URL, timeout=120) as r:
    data = r.read()
with zipfile.ZipFile(io.BytesIO(data)) as z:
    name = next(n for n in z.namelist() if n.lower().endswith(".csv"))
    with open(DEST, "wb") as f:
        f.write(z.read(name))
print("saved", DEST, os.path.getsize(DEST), "bytes")
