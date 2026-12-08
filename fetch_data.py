"""日本郵便の郵便番号データをダウンロードして展開する（デプロイ時のビルドで実行）。

- utf_ken_all.csv : 住所の郵便番号（必須。取れなければビルド失敗）
- jigyosyo.csv    : 大口事業所の個別郵便番号（任意。取れなくても住所検索だけで動く）
  ※ 元データは Shift_JIS なので UTF-8 に変換して保存する
"""
import io
import os
import sys
import urllib.request
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
BASE = "https://www.post.japanpost.jp"

DATASETS = [
    {
        "dest": "utf_ken_all.csv",
        "required": True,
        "urls": [
            BASE + "/service/search/zipcode/download/utf/zip/utf_ken_all.zip",  # 現行
            BASE + "/zipcode/dl/utf/zip/utf_ken_all.zip",  # 旧URL（予備）
        ],
    },
    {
        "dest": "jigyosyo.csv",
        "required": False,
        "urls": [
            BASE + "/service/search/zipcode/download/office/zip/jigyosyo.zip",  # 現行
            BASE + "/zipcode/dl/jigyosyo/zip/jigyosyo.zip",  # 旧URL（予備）
        ],
    },
]


def download(urls):
    errors = []
    for url in urls:
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 postal-api"})
            with urllib.request.urlopen(req, timeout=120) as r:
                data = r.read()
            print("downloaded", url)
            return data, errors
        except Exception as e:  # noqa: BLE001
            errors.append(f"{url}: {e}")
    return None, errors


def to_utf8(raw: bytes) -> bytes:
    for enc in ("utf-8-sig", "cp932"):
        try:
            return raw.decode(enc).encode("utf-8")
        except UnicodeDecodeError:
            continue
    return raw


for ds in DATASETS:
    data, errors = download(ds["urls"])
    if data is None:
        msg = f"{ds['dest']} を取得できませんでした:\n" + "\n".join(errors)
        if ds["required"]:
            raise SystemExit(msg)
        print("WARNING:", msg, file=sys.stderr)
        continue
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        name = next(n for n in z.namelist() if n.lower().endswith(".csv"))
        raw = z.read(name)
    dest = os.path.join(HERE, ds["dest"])
    with open(dest, "wb") as f:
        f.write(to_utf8(raw))
    print("saved", dest, os.path.getsize(dest), "bytes")
